import csv
import hashlib
import json
import logging
import math
import re
import sqlite3
import sys
from contextlib import closing
from datetime import date, datetime, timezone
from hmac import compare_digest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Lock
from urllib.parse import urlsplit
from uuid import uuid4

import gspread
import pandas as pd
from google.auth.exceptions import GoogleAuthError
from requests.exceptions import RequestException
import streamlit as st
import streamlit.components.v1 as components

DATABASE = Path(__file__).resolve().with_name("atlas_residuos.sqlite3")
ADDRESS_PICKER = components.declare_component("endereco_atlas", path=str(Path(__file__).with_name("mapa_endereco")))
COORDINATES = ("Latitude", "Longitude")
MONTHS = ("Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez")
UNITS = ("t", "kg", "m³", "L")
SEASONS = ("Regular ao longo do ano", "Varia ao longo do ano", "Não sabe informar")
FREQUENCIES = ("Contínua", "Diária", "Semanal", "Quinzenal", "Mensal", "Bimestral",
               "Trimestral", "Anual", "Por lote/campanha", "Irregular", "Não sabe informar")
TREATMENTS = ("Sem tratamento", "Tratamento interno", "Tratamento externo",
              "Interno e externo", "Não sabe informar")
DESTINATIONS = ("Uso interno", "Venda", "Doação", "Reciclagem", "Compostagem",
                "Biodigestão", "Coprocessamento", "Aterro", "Incineração",
                "Armazenamento sem destinação definida", "Outra", "Não sabe informar")
COST_UNITS = ("R$/ano", "R$/t", "R$/kg", "R$/m³", "R$/L")
OPTIONS = {
    "Unidade": UNITS, "Sazonalidade": SEASONS, "Frequência": FREQUENCIES,
    "Tratamento": TREATMENTS, "Destinação principal": DESTINATIONS,
    "Unidade do custo de geração": COST_UNITS, "Unidade do custo de gestão": COST_UNITS,
}
REQUIRED_TEXT = ("Resíduo", "Município", "Unidade geradora")
OPTIONAL_TEXT = ("Endereço", "Processo gerador", "Detalhes da destinação")
COST_FIELDS = ("Custo de geração", "Custo de gestão")
COLUMNS = (
    "Resíduo", "Unidade geradora", "Município", "Endereço", *COORDINATES, "Processo gerador",
    "Ano", "Quantidade anual", "Unidade", "Sazonalidade", *MONTHS, "Frequência",
    "Tratamento", "Destinação principal", "Detalhes da destinação",
    "Custo de geração", "Unidade do custo de geração", "Custo de gestão", "Unidade do custo de gestão",
)
COMPANY_FIELDS = ("Razão social", "CNPJ", "Setor", "Responsável", "E-mail")


EXPORT_FIELDS = ("Protocolo", "Recebido UTC", *COMPANY_FIELDS, *COLUMNS)
SHEETS_ERRORS = (gspread.exceptions.GSpreadException, GoogleAuthError, RequestException, PermissionError, ValueError)
LOG = logging.getLogger(__name__)


class SheetsConfigError(ValueError):
    pass


def sheets_error_label(error):
    if isinstance(error, SheetsConfigError):
        return str(error)
    if isinstance(error, gspread.exceptions.WorksheetNotFound):
        return "aba Respostas ausente"
    if isinstance(error, (gspread.exceptions.SpreadsheetNotFound, PermissionError)):
        return "arquivo inacessível: confira o ID e o acesso de Editor"
    if isinstance(error, GoogleAuthError):
        return "credencial recusada: confira a chave da conta de serviço"
    if isinstance(error, gspread.exceptions.APIError):
        return f"API do Google respondeu HTTP {error.response.status_code}"
    if isinstance(error, RequestException):
        return "falha de conexão com o Google"
    return "configuração, cabeçalho ou confirmação inválida"



@st.cache_resource
def sheets_lock():
    return Lock()


def sheets_enabled():
    try:
        backend = st.secrets.get("STORAGE_BACKEND", "sqlite")
    except FileNotFoundError:
        return False
    if backend not in ("sqlite", "google_sheets"):
        raise ValueError("Destino de armazenamento inválido.")
    return backend == "google_sheets"


def required_secret(section, name, key):
    try:
        value = section[key]
    except (KeyError, TypeError):
        value = None
    if not isinstance(value, str) or not value.strip():
        raise SheetsConfigError(f"campo ausente ou vazio: [{name}] {key}")
    return value.strip()


def spreadsheet_id(config, key):
    value = required_secret(config, "google_sheets", key)
    if value.startswith(("https://", "http://")):
        url = urlsplit(value)
        match = re.fullmatch(r"/spreadsheets/d/([A-Za-z0-9_-]+)(?:/.*)?", url.path)
        value = match.group(1) if url.netloc == "docs.google.com" and match else ""
    if not re.fullmatch(r"[A-Za-z0-9_-]{20,}", value):
        raise SheetsConfigError(f"{key}: use o ID do arquivo ou o link do Google Sheets")
    return value


def sheet_targets():
    try:
        config = st.secrets["google_sheets"]
    except KeyError as error:
        raise SheetsConfigError("seção [google_sheets] ausente nos Secrets") from error
    primary = spreadsheet_id(config, "primary_id")
    recovery = spreadsheet_id(config, "recovery_id")
    if primary == recovery:
        raise SheetsConfigError("primary_id e recovery_id apontam para o mesmo arquivo")
    try:
        service = st.secrets["google_service_account"]
    except KeyError as error:
        raise SheetsConfigError("seção [google_service_account] ausente nos Secrets") from error
    credentials = {
        key: required_secret(service, "google_service_account", key)
        for key in ("type", "project_id", "private_key_id", "private_key", "client_email", "token_uri")
    }
    if credentials["type"] != "service_account":
        raise SheetsConfigError("type deve ser service_account")
    if not credentials["client_email"].endswith(".gserviceaccount.com"):
        raise SheetsConfigError("client_email deve ser o e-mail da conta de serviço")
    if credentials["token_uri"] != "https://oauth2.googleapis.com/token":
        raise SheetsConfigError("token_uri deve ser https://oauth2.googleapis.com/token")
    key = credentials["private_key"].replace("\\n", "\n").strip()
    if not (key.startswith("-----BEGIN PRIVATE KEY-----\n")
            and key.endswith("\n-----END PRIVATE KEY-----")):
        raise SheetsConfigError("private_key incompleta ou com quebras de linha inválidas")
    credentials["private_key"] = key + "\n"
    try:
        client = gspread.service_account_from_dict(
            credentials, scopes=["https://www.googleapis.com/auth/spreadsheets"],
        )
    except (ValueError, GoogleAuthError) as error:
        raise SheetsConfigError("private_key não pôde ser lida; copie o valor inteiro do JSON original") from error
    client.set_timeout((5, 15))
    return client, primary, recovery


def append_submission(client, spreadsheet_id, receipt, values):
    sheet = client.open_by_key(spreadsheet_id).worksheet("Respostas")
    first_column = sheet.col_values(1)
    header = sheet.row_values(1)
    if not header:
        missing_columns = len(EXPORT_FIELDS) - sheet.col_count
        if missing_columns > 0:
            sheet.add_cols(missing_columns)
        sheet.update([list(EXPORT_FIELDS)], "A1", raw=True)
    elif header != list(EXPORT_FIELDS):
        raise ValueError("Cabeçalho da aba Respostas incompatível.")

    existing_count = first_column[1:].count(receipt)
    if existing_count == len(values):
        return
    if existing_count:
        raise ValueError("Protocolo existente com contagem diferente.")
    result = sheet.append_rows(values, value_input_option="RAW", insert_data_option="INSERT_ROWS", table_range="A1")
    if result.get("updates", {}).get("updatedRows") != len(values):
        raise ValueError("O Google não confirmou todas as linhas.")


def save_to_sheets(receipt, company, rows):
    received = datetime.now(timezone.utc).isoformat()
    values = [
        ["" if record.get(field) is None else record[field] for field in EXPORT_FIELDS]
        for record in ({"Protocolo": receipt, "Recebido UTC": received, **company, **row} for row in rows)
    ]
    client, primary, recovery = sheet_targets()
    saved = []
    with sheets_lock():
        for name, spreadsheet_id in (("recovery", recovery), ("primary", primary)):
            try:
                append_submission(client, spreadsheet_id, receipt, values)
            except SHEETS_ERRORS as error:
                LOG.warning("Google Sheets (%s): %s", name, sheets_error_label(error))
                continue
            saved.append(name)
    return tuple(saved)


def online_records():
    client, primary, recovery = sheet_targets()
    sources = []
    for spreadsheet_id in (primary, recovery):
        sheet = client.open_by_key(spreadsheet_id).worksheet("Respostas")
        matrix = sheet.get_all_values(value_render_option="UNFORMATTED_VALUE")
        by_receipt = {}
        if matrix:
            if matrix[0] != list(EXPORT_FIELDS):
                raise ValueError("Cabeçalho da aba Respostas incompatível.")
            for values in matrix[1:]:
                if values and values[0]:
                    by_receipt.setdefault(values[0], []).append(dict(zip(EXPORT_FIELDS, values)))
        sources.append(by_receipt)
    records = {}
    for source in sources:
        for receipt, rows in source.items():
            if len(rows) > len(records.get(receipt, [])):
                records[receipt] = rows
    return [row for rows in records.values() for row in rows]


def text_value(value):
    return "" if value is None else str(value).strip()


def numeric(value):
    if not text_value(value):
        return None
    candidate = text_value(value)
    if "," in candidate:
        candidate = candidate.replace(".", "").replace(",", ".")
    number = float(candidate)
    if not math.isfinite(number) or number < 0:
        raise ValueError
    return number


def validate(company, rows):
    errors, warnings, cleaned = [], [], []
    for field in COMPANY_FIELDS:
        if not company[field]:
            errors.append(f"Empresa — preencha {field}.")
    if company["CNPJ"] and not re.fullmatch(r"[A-Z0-9]{12}[0-9]{2}", company["CNPJ"]):
        errors.append("Empresa — informe um CNPJ com 14 caracteres.")
    if company["E-mail"] and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", company["E-mail"]):
        errors.append("Empresa — confira o e-mail de contato.")
    if not rows:
        errors.append("Inclua pelo menos um resíduo.")

    for index, raw in enumerate(rows, start=1):
        label = f"Registro {index}"
        row = {field: text_value(raw.get(field)) for field in COLUMNS}
        for field in REQUIRED_TEXT:
            if not row[field]:
                errors.append(f"{label} — preencha {field.lower()}.")
        for field, choices in OPTIONS.items():
            optional = field.startswith("Unidade do custo")
            if optional and not row[field]:
                continue
            lookup = {choice.casefold(): choice for choice in choices}
            value = lookup.get(row[field].casefold())
            if value is None:
                errors.append(f"{label} — escolha um valor válido para {field.lower()}.")
            else:
                row[field] = value

        for field in ("Ano", "Quantidade anual", *MONTHS, *COST_FIELDS):
            try:
                row[field] = numeric(raw.get(field))
            except ValueError:
                row[field] = None
                errors.append(f"{label} — {field} deve ser um número não negativo.")

        year = row["Ano"]
        if year is None or not (1900 <= year <= date.today().year and year.is_integer()):
            errors.append(f"{label} — informe um ano de referência válido.")
        else:
            row["Ano"] = int(year)

        for field, limit in zip(COORDINATES, (90, 180)):
            raw_coordinate = row[field]
            row[field] = None
            if raw_coordinate:
                try:
                    coordinate = float(raw_coordinate.replace(",", "."))
                    if not -limit <= coordinate <= limit:
                        raise ValueError
                    row[field] = coordinate
                except ValueError:
                    errors.append(f"{label} — {field.lower()} fora do intervalo válido.")
        if (row["Latitude"] is None) != (row["Longitude"] is None):
            errors.append(f"{label} — informe latitude e longitude juntas.")

        annual = row["Quantidade anual"]
        if annual is None:
            errors.append(f"{label} — informe a quantidade anual.")
        values = [row[month] for month in MONTHS if row[month] is not None]
        if row["Sazonalidade"] == SEASONS[1]:
            if len(values) < len(MONTHS):
                warnings.append(f"{label} — série mensal incompleta ({len(values)}/12 meses).")
            if annual is not None and values:
                monthly_total = sum(values)
                above_total = monthly_total > annual and not math.isclose(monthly_total, annual, abs_tol=0.01)
                full_mismatch = len(values) == len(MONTHS) and not math.isclose(monthly_total, annual, abs_tol=0.01)
                if above_total or full_mismatch:
                    warnings.append(f"{label} — soma mensal {monthly_total:g}, total anual {annual:g}. Confira a unidade e os valores.")
        elif values:
            errors.append(f"{label} — selecione geração variável para informar valores mensais.")

        for field in COST_FIELDS:
            unit_key = f"Unidade do {field.lower()}"
            if (row[field] is not None) != bool(row[unit_key]):
                errors.append(f"{label} — informe o valor e a unidade de {field.lower()} juntos.")
        cleaned.append(row)
    return cleaned, errors, warnings


def workbook_bytes():
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(columns=COLUMNS).to_excel(writer, sheet_name="Resíduos", index=False)
        notes = [{"Campo": field, "Opções": " | ".join(values)} for field, values in OPTIONS.items()]
        notes.append({"Campo": "Latitude e Longitude", "Opções": "Opcionais. Se disponíveis, preencha ambas em graus decimais (WGS 84). Use sinal negativo para sul e oeste."})
        notes.append({"Campo": "Meses", "Opções": "Use a unidade do total anual. Zero = sem geração. Vazio = desconhecido."})
        notes.append({"Campo": "Preenchimento", "Opções": "Uma linha por resíduo, unidade geradora e ano. Informe os dados da empresa no aplicativo."})
        notes.append({"Campo": "Destinação", "Opções": "Informe a principal e descreva as demais no campo de detalhes, quando houver."})
        pd.DataFrame(notes).to_excel(writer, sheet_name="Instruções", index=False)
        sheet = writer.sheets["Resíduos"]
        sheet.freeze_panes = "F2"
        sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns:
            sheet.column_dimensions[column[0].column_letter].width = max(12, len(column[0].value) + 3)
        writer.sheets["Instruções"].column_dimensions["A"].width = 34
        writer.sheets["Instruções"].column_dimensions["B"].width = 110
    return output.getvalue()


def read_workbook(file):
    data = pd.read_excel(file, sheet_name="Resíduos", dtype=object, keep_default_na=False, nrows=1001)
    if len(data) > 1000:
        raise ValueError("O protótipo aceita até 1.000 linhas por planilha.")
    missing = set(COLUMNS) - set(data.columns) - set(COORDINATES)
    if missing:
        raise ValueError("Colunas ausentes: " + ", ".join(sorted(missing)))
    return [
        row for row in data.reindex(columns=COLUMNS, fill_value="").to_dict("records")
        if any(text_value(value) for value in row.values())
    ]


def save_submission(receipt, company, rows):
    with closing(sqlite3.connect(DATABASE, timeout=15)) as connection, connection:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS envios (
                protocolo TEXT PRIMARY KEY, recebido_utc TEXT NOT NULL,
                empresa TEXT NOT NULL, residuos TEXT NOT NULL
            )
        """)
        connection.execute(
            "INSERT INTO envios VALUES (?, ?, ?, ?) ON CONFLICT(protocolo) DO NOTHING",
            (receipt, datetime.now(timezone.utc).isoformat(),
             json.dumps(company, ensure_ascii=False), json.dumps(rows, ensure_ascii=False)),
        )


def local_records():
    if not DATABASE.is_file():
        return []
    with closing(sqlite3.connect(DATABASE)) as connection:
        for receipt, received, company, rows in connection.execute(
            "SELECT protocolo, recebido_utc, empresa, residuos FROM envios ORDER BY recebido_utc"
        ):
            for row in json.loads(rows):
                yield {"Protocolo": receipt, "Recebido UTC": received, **json.loads(company), **row}


def export_csv(output):
    records = online_records() if sheets_enabled() else list(local_records())
    if not records:
        raise SystemExit("Ainda não há envios gravados.")
    with open(output, "w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=EXPORT_FIELDS, delimiter=";")
        writer.writeheader()
        for record in records:
            # Impede que texto digitado seja interpretado como fórmula no Excel.
            writer.writerow({
                key: "'" + value if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")) else value
                for key, value in record.items()
            })


def manual_row(item_id, number, previous_rows):
    saved_addresses = st.session_state.setdefault("saved_addresses", {})
    location_fields = ("Município", "Endereço", *COORDINATES)
    with st.expander(f"Resíduo {number}", expanded=True):
        row = {}
        for field in ("Resíduo", "Unidade geradora", "Processo gerador"):
            row[field] = st.text_input(field, key=f"{item_id}-{field}")

        reusable = {
            f"Mesmo endereço do resíduo {index} — {previous['Unidade geradora'] or previous['Município']}": previous
            for index, previous in enumerate(previous_rows, start=1)
            if previous.get("Endereço") or previous.get("Latitude") is not None
        }
        reuse = None
        if reusable:
            reuse = st.selectbox("Localização neste envio", ["Informar endereço", *reusable],
                                 key=f"{item_id}-reuso")
        if reuse in reusable:
            row.update({field: reusable[reuse][field] for field in location_fields})
            st.caption(row["Endereço"] or "Ponto marcado no mapa")
        else:
            previous_point = saved_addresses.get(item_id, {})
            point = ADDRESS_PICKER(initial=previous_point, key=f"{item_id}-mapa")
            municipality_key = f"{item_id}-Município"
            if isinstance(point, dict):
                suggested_city = point.get("municipality")
                if suggested_city and suggested_city != previous_point.get("municipality"):
                    st.session_state[municipality_key] = suggested_city
                saved_addresses[item_id] = point
            point = saved_addresses.get(item_id, {})
            st.session_state.setdefault(municipality_key, point.get("municipality") or "")
            row["Município"] = st.text_input("Município", key=municipality_key)
            row.update({"Endereço": point.get("address", ""), "Latitude": point.get("latitude"),
                        "Longitude": point.get("longitude")})
        year, quantity, unit = st.columns(3)
        row["Ano"] = year.number_input("Ano de referência", 1900, date.today().year, date.today().year - 1, key=f"{item_id}-ano")
        row["Quantidade anual"] = quantity.number_input("Quantidade anual", min_value=0.0, value=None, key=f"{item_id}-total")
        row["Unidade"] = unit.selectbox("Unidade", UNITS, index=None, key=f"{item_id}-unidade")
        row["Frequência"] = st.selectbox("Frequência de geração", FREQUENCIES, index=None, key=f"{item_id}-freq")
        row["Sazonalidade"] = st.radio("Sazonalidade", SEASONS, index=None, key=f"{item_id}-saz")
        if row["Sazonalidade"] == SEASONS[1]:
            st.caption("Use a unidade do total anual. Digite 0 se não houve geração. Deixe vazio se o valor é desconhecido.")
            for month, column in zip(MONTHS, st.columns(3) * 4):
                row[month] = column.number_input(month, min_value=0.0, value=None, key=f"{item_id}-{month}")
        treatment, destination = st.columns(2)
        row["Tratamento"] = treatment.selectbox("Tratamento", TREATMENTS, index=None, key=f"{item_id}-tratamento")
        row["Destinação principal"] = destination.selectbox("Destinação principal", DESTINATIONS, index=None, key=f"{item_id}-destino")
        row["Detalhes da destinação"] = st.text_input("Outras destinações ou detalhes", key=f"{item_id}-detalhes")
        st.caption("Custos opcionais. Geração se refere ao processo que gera o resíduo. Gestão inclui coleta, armazenamento, transporte, tratamento ou destinação.")
        for field in COST_FIELDS:
            amount, basis = st.columns(2)
            unit_key = f"Unidade do {field.lower()}"
            row[field] = amount.number_input(field, min_value=0.0, value=None, key=f"{item_id}-{field}")
            row[unit_key] = basis.selectbox(unit_key, COST_UNITS, index=None, key=f"{item_id}-{unit_key}")
        if len(st.session_state.residue_ids) > 1 and st.button("Remover este resíduo", key=f"remove-{item_id}"):
            st.session_state.residue_ids.remove(item_id)
            saved_addresses.pop(item_id, None)
            st.rerun()
        return row


def show_test_export():
    try:
        password = st.secrets.get("TEST_EXPORT_PASSWORD", "")
    except FileNotFoundError:
        return

    if not isinstance(password, str) or not password:
        return

    with st.sidebar.expander("Resultados do formulário"):
        with st.form("test_export_form"):
            entered = st.text_input("Senha", type="password")
            st.form_submit_button("Liberar download")
        if not entered:
            return
        if not compare_digest(entered.encode("utf-8"), password.encode("utf-8")):
            st.error("Senha incorreta.")
            return
        try:
            with TemporaryDirectory() as directory:
                path = Path(directory) / "respostas_atlas.csv"
                export_csv(path)
                data = path.read_bytes()
        except SystemExit:
            st.info("Ainda não há respostas no destino configurado.")
            return
        except (OSError, sqlite3.Error, *SHEETS_ERRORS):
            st.error("Não foi possível exportar as respostas desta instância.")
            return

        st.download_button(
            "Baixar todas as respostas",
            data=data,
            file_name="respostas_atlas_online.csv",
            mime="text/csv",
        )


def main():
    st.set_page_config(page_title="Cadastro de resíduos | Atlas SC", page_icon="🌿")
    show_test_export()
    st.title("Cadastro de resíduos industriais")
    st.caption("Atlas de Bioenergia de Santa Catarina · Protótipo de coleta")
    st.info("Use dados fictícios neste protótipo.")
    if "residue_ids" not in st.session_state:
        st.session_state.residue_ids = [uuid4().hex]
        st.session_state.submission_seed = uuid4().hex

    st.header("Dados da empresa")
    company = {field: st.text_input(field).strip() for field in COMPANY_FIELDS}
    company["CNPJ"] = re.sub(r"[. /-]", "", company["CNPJ"]).upper()

    st.header("Dados dos resíduos")
    mode = st.radio("Como você quer informar os resíduos?",
                    ("Cadastrar manualmente", "Importar planilha"), horizontal=True)
    if mode == "Cadastrar manualmente":
        if st.button("＋ Adicionar resíduo"):
            st.session_state.residue_ids.append(uuid4().hex)
        rows = []
        for number, item_id in enumerate(st.session_state.residue_ids, start=1):
            rows.append(manual_row(item_id, number, rows))
    else:
        st.download_button("Baixar modelo Excel", workbook_bytes(), "modelo_residuos_atlas.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        file = st.file_uploader("Enviar planilha preenchida", type=["xlsx"])
        if file is None:
            return
        if file.size > 3_000_000:
            st.error("O tamanho máximo da planilha neste protótipo é 3 MB.")
            return
        try:
            rows = read_workbook(file)
        except Exception as error:
            st.error(f"Não foi possível importar a planilha. Confira o arquivo e a aba Resíduos. {error}")
            return

    cleaned, errors, warnings = validate(company, rows)
    data = st.session_state.setdefault("review", {})
    payload = json.dumps([company, cleaned], ensure_ascii=False, sort_keys=True)
    digest = hashlib.sha256((st.session_state.submission_seed + payload).encode()).hexdigest()[:24]
    st.header("Revisão e envio")
    if st.button("Validar e revisar", type="primary"):
        data.clear()
        if errors:
            for error in errors:
                st.error(error)
        else:
            data["digest"] = digest

    if data.get("digest") != digest or errors:
        return
    st.dataframe(pd.DataFrame(cleaned, columns=COLUMNS), hide_index=True)
    for warning in warnings:
        st.warning(warning)
    outcomes = st.session_state.setdefault("submission_outcomes", {})
    saved = outcomes.get(digest, ())
    complete = saved in (("local",), ("recovery", "primary"))
    label = "Repetir gravação da cópia pendente" if saved else "Confirmar envio"
    if not complete and st.button(label):
        try:
            if sheets_enabled():
                confirmed = save_to_sheets(digest, company, cleaned)
                saved = tuple(name for name in ("recovery", "primary") if name in (*saved, *confirmed))
            else:
                save_submission(digest, company, cleaned)
                saved = ("local",)
        except SHEETS_ERRORS as error:
            LOG.warning("Google Sheets (configuração): %s", sheets_error_label(error))
        except sqlite3.Error:
            LOG.warning("SQLite: falha na gravação do envio.")
        outcomes[digest] = saved
        if not saved:
            st.error("Não foi possível confirmar a gravação. Mantenha esta página aberta e tente novamente.")

    if "primary" in saved or "local" in saved:
        st.success(f"Envio recebido. Protocolo {digest}.")
        if saved == ("primary",):
            st.warning("O envio está na planilha principal. A cópia de recuperação ainda está pendente.")
    elif "recovery" in saved:
        st.warning(f"Envio registrado na planilha de recuperação. Protocolo {digest}. A planilha principal ainda está pendente.")


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--export":
        export_csv(Path(sys.argv[2]))
    else:
        main()
