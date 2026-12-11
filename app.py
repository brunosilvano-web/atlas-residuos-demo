import base64
import csv
import hashlib
import json
import logging
import math
import re
import sqlite3
import sys
import unicodedata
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
import requests
from openpyxl import Workbook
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
TREATMENTS = ("Reutilizado internamente", "Tratado externamente",
              "Nenhum tipo de tratamento", "Não sabe informar")
STORAGE_FORMS = ("Sem armazenamento", "A granel em área aberta", "A granel em área coberta",
                 "Caçamba ou contêiner", "Big bag ou sacaria", "Tambor, bombona ou IBC",
                 "Tanque ou reservatório", "Silo", "Câmara fria", "Outra forma", "Não sabe informar")
LEVEL_WEIGHTS = {
    "Muito menor que o típico": 0.25,
    "Menor que o típico": 0.5,
    "Típico": 1.0,
    "Maior que o típico": 1.5,
    "Muito maior que o típico": 2.0,
}
RESIDUE = "Identificação/nome do resíduo"
MUNICIPALITY = "Município onde é gerado o resíduo"
TREATMENT = "O que é feito com esse resíduo?"
DESTINATION = "Destinação principal do resíduo"
STORAGE = "Forma de armazenamento"
STORAGE_TIME = "Tempo de armazenamento (dias)"
INTEREST = "Tem interesse em encontrar uma alternativa para a valorização desse resíduo?"
TRADE_NAME = "Nome fantasia"
SECTOR = "Setor de atuação da empresa"
MONTHLY_SOURCE = "Origem dos valores mensais"
MONTHLY_PROFILE = "Perfil mensal informado"
MONTHLY_METHODS = ("Selecionar meses e níveis", "Informar quantidades mensais")
# Fonte: API de Localidades do IBGE, UF 42.
MUNICIPALITIES = """Abdon Batista
Abelardo Luz
Agrolândia
Agronômica
Alfredo Wagner
Alto Bela Vista
Anchieta
Angelina
Anita Garibaldi
Anitápolis
Antônio Carlos
Apiúna
Arabutã
Araquari
Araranguá
Armazém
Arroio Trinta
Arvoredo
Ascurra
Atalanta
Aurora
Balneário Arroio do Silva
Balneário Barra do Sul
Balneário Camboriú
Balneário Gaivota
Balneário Piçarras
Balneário Rincão
Bandeirante
Barra Bonita
Barra Velha
Bela Vista do Toldo
Belmonte
Benedito Novo
Biguaçu
Blumenau
Bocaina do Sul
Bom Jardim da Serra
Bom Jesus
Bom Jesus do Oeste
Bom Retiro
Bombinhas
Botuverá
Braço do Norte
Braço do Trombudo
Brunópolis
Brusque
Caibi
Calmon
Camboriú
Campo Alegre
Campo Belo do Sul
Campo Erê
Campos Novos
Canelinha
Canoinhas
Capinzal
Capivari de Baixo
Capão Alto
Catanduvas
Caxambu do Sul
Caçador
Celso Ramos
Cerro Negro
Chapadão do Lageado
Chapecó
Cocal do Sul
Concórdia
Cordilheira Alta
Coronel Freitas
Coronel Martins
Correia Pinto
Corupá
Criciúma
Cunha Porã
Cunhataí
Curitibanos
Descanso
Dionísio Cerqueira
Dona Emma
Doutor Pedrinho
Entre Rios
Ermo
Erval Velho
Faxinal dos Guedes
Flor do Sertão
Florianópolis
Formosa do Sul
Forquilhinha
Fraiburgo
Frei Rogério
Galvão
Garopaba
Garuva
Gaspar
Governador Celso Ramos
Gravatal
Grão-Pará
Guabiruba
Guaraciaba
Guaramirim
Guarujá do Sul
Guatambú
Herval d'Oeste
Ibiam
Ibicaré
Ibirama
Ilhota
Imaruí
Imbituba
Imbuia
Indaial
Iomerê
Ipira
Iporã do Oeste
Ipuaçu
Ipumirim
Iraceminha
Irani
Irati
Irineópolis
Itaiópolis
Itajaí
Itapema
Itapiranga
Itapoá
Ituporanga
Itá
Içara
Jaborá
Jacinto Machado
Jaguaruna
Jaraguá do Sul
Jardinópolis
Joaçaba
Joinville
José Boiteux
Jupiá
Lacerdópolis
Lages
Laguna
Lajeado Grande
Laurentino
Lauro Müller
Lebon Régis
Leoberto Leal
Lindóia do Sul
Lontras
Luiz Alves
Luzerna
Macieira
Mafra
Major Gercino
Major Vieira
Maracajá
Maravilha
Marema
Massaranduba
Matos Costa
Meleiro
Mirim Doce
Modelo
Mondaí
Monte Carlo
Monte Castelo
Morro Grande
Morro da Fumaça
Navegantes
Nova Erechim
Nova Itaberaba
Nova Trento
Nova Veneza
Novo Horizonte
Orleans
Otacílio Costa
Ouro
Ouro Verde
Paial
Painel
Palhoça
Palma Sola
Palmeira
Palmitos
Papanduva
Paraíso
Passo de Torres
Passos Maia
Paulo Lopes
Pedras Grandes
Penha
Peritiba
Pescaria Brava
Petrolândia
Pinhalzinho
Pinheiro Preto
Piratuba
Planalto Alegre
Pomerode
Ponte Alta
Ponte Alta do Norte
Ponte Serrada
Porto Belo
Porto União
Pouso Redondo
Praia Grande
Presidente Castello Branco
Presidente Getúlio
Presidente Nereu
Princesa
Quilombo
Rancho Queimado
Rio Fortuna
Rio Negrinho
Rio Rufino
Rio das Antas
Rio do Campo
Rio do Oeste
Rio do Sul
Rio dos Cedros
Riqueza
Rodeio
Romelândia
Salete
Saltinho
Salto Veloso
Sangão
Santa Cecília
Santa Helena
Santa Rosa de Lima
Santa Rosa do Sul
Santa Terezinha
Santa Terezinha do Progresso
Santiago do Sul
Santo Amaro da Imperatriz
Saudades
Schroeder
Seara
Serra Alta
Siderópolis
Sombrio
Sul Brasil
São Bento do Sul
São Bernardino
São Bonifácio
São Carlos
São Cristóvão do Sul
São Domingos
São Francisco do Sul
São Joaquim
São José
São José do Cedro
São José do Cerrito
São João Batista
São João do Itaperiú
São João do Oeste
São João do Sul
São Lourenço do Oeste
São Ludgero
São Martinho
São Miguel da Boa Vista
São Miguel do Oeste
São Pedro de Alcântara
Taió
Tangará
Tigrinhos
Tijucas
Timbé do Sul
Timbó
Timbó Grande
Treviso
Treze Tílias
Treze de Maio
Trombudo Central
Três Barras
Tubarão
Tunápolis
Turvo
União do Oeste
Urubici
Urupema
Urussanga
Vargem
Vargem Bonita
Vargeão
Vidal Ramos
Videira
Vitor Meireles
Witmarsum
Xanxerê
Xavantina
Xaxim
Zortéa
Água Doce
Águas Frias
Águas Mornas
Águas de Chapecó""".splitlines()

DESTINATIONS = ("Uso interno", "Venda", "Doação", "Reciclagem", "Compostagem",
                "Biodigestão", "Coprocessamento", "Aterro", "Incineração",
                "Armazenamento sem destinação definida", "Outra", "Não sabe informar")
COST_UNITS = ("R$/ano", "R$/t", "R$/kg", "R$/m³", "R$/L")
COST_FIELDS = ("Custo para manusear o resíduo", "Custo para despachar o resíduo")
COST_UNIT_FIELDS = {
    COST_FIELDS[0]: "Unidade do custo de manuseio",
    COST_FIELDS[1]: "Unidade do custo de despacho",
}
OPTIONS = {
    "Unidade": UNITS, "Sazonalidade": SEASONS, "Frequência": FREQUENCIES,
    TREATMENT: TREATMENTS, DESTINATION: DESTINATIONS, STORAGE: STORAGE_FORMS,
    INTEREST: ("Sim", "Não"), **dict.fromkeys(COST_UNIT_FIELDS.values(), COST_UNITS),
}
REQUIRED_TEXT = (RESIDUE, MUNICIPALITY, "Unidade geradora")
COLUMNS = (
    RESIDUE, "Unidade geradora", MUNICIPALITY, "Endereço", *COORDINATES, "Processo gerador",
    "Ano", "Quantidade anual", "Unidade", "Sazonalidade", *MONTHS, MONTHLY_SOURCE, MONTHLY_PROFILE,
    "Frequência", TREATMENT, DESTINATION, "Detalhes da destinação", STORAGE, STORAGE_TIME,
    COST_FIELDS[0], COST_UNIT_FIELDS[COST_FIELDS[0]], COST_FIELDS[1], COST_UNIT_FIELDS[COST_FIELDS[1]],
    INTEREST,
)
COMPANY_FIELDS = ("Razão social", TRADE_NAME, "CNPJ", SECTOR, "Responsável", "E-mail")
WORKBOOK_FIELDS = tuple(field for field in COLUMNS if field != MONTHLY_SOURCE)
LEGACY_FIELDS = {
    "Resíduo": RESIDUE, "Município": MUNICIPALITY, "Tratamento": TREATMENT,
    "Destinação principal": DESTINATION, "Custo de geração": COST_FIELDS[0],
    "Custo de gestão": COST_FIELDS[1], "Unidade do custo de geração": COST_UNIT_FIELDS[COST_FIELDS[0]],
    "Unidade do custo de gestão": COST_UNIT_FIELDS[COST_FIELDS[1]],
}
LEGACY_TREATMENTS = {
    "Sem tratamento": TREATMENTS[2], "Tratamento externo": TREATMENTS[1],
    "Tratamento interno": "Não sabe informar", "Interno e externo": "Não sabe informar",
}



EXPORT_FIELDS = ("Protocolo", "Recebido UTC", *COMPANY_FIELDS, *COLUMNS)
LEGACY_COLUMN_NAMES = {current: old for old, current in LEGACY_FIELDS.items()}
LEGACY_EXPORT_FIELDS = (
    "Protocolo", "Recebido UTC", "Razão social", "CNPJ", "Setor", "Responsável", "E-mail",
    *(LEGACY_COLUMN_NAMES.get(field, field) for field in COLUMNS
      if field not in (MONTHLY_SOURCE, MONTHLY_PROFILE, STORAGE, STORAGE_TIME, INTEREST)),
)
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
    if header != list(EXPORT_FIELDS):
        if header and (header != list(LEGACY_EXPORT_FIELDS) or sheet.get_all_values()[1:]):
            raise ValueError("Cabeçalho da aba Respostas incompatível.")
        # O protocolo sempre ocupa a primeira coluna dos registros do app.
        missing_columns = len(EXPORT_FIELDS) - sheet.col_count
        if missing_columns > 0:
            sheet.add_cols(missing_columns)
        sheet.update([list(EXPORT_FIELDS)], "A1", raw=True)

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
            if tuple(matrix[0]) not in (EXPORT_FIELDS, LEGACY_EXPORT_FIELDS):
                raise ValueError("Cabeçalho da aba Respostas incompatível.")
            for values in matrix[1:]:
                if values and values[0]:
                    by_receipt.setdefault(values[0], []).append(dict(zip(matrix[0], values)))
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


def normalized_name(value):
    decomposed = unicodedata.normalize("NFKD", text_value(value))
    return "".join(letter for letter in decomposed if not unicodedata.combining(letter)).casefold()


MUNICIPALITY_LOOKUP = {normalized_name(name): name for name in MUNICIPALITIES}


def parse_monthly_profile(profile):
    levels = {}
    for entry in profile.split("|"):
        month, separator, level = entry.partition("=")
        month, level = month.strip(), level.strip()
        if not separator or month not in MONTHS or month in levels or level not in LEVEL_WEIGHTS:
            raise ValueError
        levels[month] = level
    return levels


def distribute_annual(row, weights):
    total_weight = sum(weights.values())
    for month in MONTHS:
        row[month] = row["Quantidade anual"] * (weights.get(month, 0) / total_weight)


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
        municipality = MUNICIPALITY_LOOKUP.get(normalized_name(row[MUNICIPALITY]))
        if municipality:
            row[MUNICIPALITY] = municipality
        elif row[MUNICIPALITY]:
            errors.append(f"{label} — selecione um município de Santa Catarina.")

        for field, choices in OPTIONS.items():
            optional = field in COST_UNIT_FIELDS.values() or (
                raw.get("_legacy") and field == INTEREST
            )
            if optional and not row[field]:
                continue
            lookup = {choice.casefold(): choice for choice in choices}
            value = lookup.get(row[field].casefold())
            if value is None:
                errors.append(f"{label} — escolha um valor válido para {field.lower()}.")
            else:
                row[field] = value

        for field in ("Ano", "Quantidade anual", *MONTHS, *COST_FIELDS, STORAGE_TIME):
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
        profile = row[MONTHLY_PROFILE]
        row[MONTHLY_SOURCE] = ""
        if row["Sazonalidade"] == SEASONS[0] and annual is not None:
            if profile or values:
                errors.append(f"{label} — deixe os meses e o perfil em branco quando a geração for regular.")
            distribute_annual(row, dict.fromkeys(MONTHS, 1))
            row[MONTHLY_SOURCE] = "Estimado por distribuição regular"
        elif row["Sazonalidade"] == SEASONS[1]:
            if raw.get("_monthly_method") == MONTHLY_METHODS[0] and not profile:
                errors.append(f"{label} — selecione pelo menos um mês de geração.")
            elif profile:
                if values:
                    errors.append(f"{label} — escolha o perfil ou as quantidades mensais.")
                try:
                    levels = parse_monthly_profile(profile)
                except ValueError:
                    errors.append(f"{label} — perfil mensal inválido. Use o modelo Excel ou selecione os meses no formulário.")
                else:
                    row[MONTHLY_PROFILE] = " | ".join(f"{month}={levels[month]}" for month in MONTHS if month in levels)
                    if annual is not None:
                        distribute_annual(row, {month: LEVEL_WEIGHTS[level] for month, level in levels.items()})
                    row[MONTHLY_SOURCE] = "Estimado por sazonalidade"
            else:
                row[MONTHLY_SOURCE] = "Quantidades informadas pela empresa" if values else ""
                if len(values) < len(MONTHS):
                    warnings.append(f"{label} — série mensal incompleta ({len(values)}/12 meses).")
                if annual is not None and values:
                    monthly_total = sum(values)
                    if (len(values) == len(MONTHS) or monthly_total > annual) and not math.isclose(monthly_total, annual, abs_tol=0.01):
                        warnings.append(f"{label} — soma mensal {monthly_total:g}, total anual {annual:g}. Confira a unidade e os valores.")
        elif values or profile:
            errors.append(f"{label} — selecione geração variável para informar valores ou níveis mensais.")

        for field, unit_key in COST_UNIT_FIELDS.items():
            if (row[field] is not None) != bool(row[unit_key]):
                errors.append(f"{label} — informe o valor e a unidade de {field.lower()} juntos.")
        cleaned.append(row)
    return cleaned, errors, warnings


def workbook_bytes():
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(columns=WORKBOOK_FIELDS).to_excel(writer, sheet_name="Resíduos", index=False)
        notes = [{"Campo": field, "Opções": " | ".join(values)} for field, values in OPTIONS.items()]
        notes.append({"Campo": "Latitude e Longitude", "Opções": "Opcionais. Se disponíveis, preencha ambas em graus decimais (WGS 84). Use sinal negativo para sul e oeste."})
        notes.append({"Campo": "Meses", "Opções": "Preencha quantidades mensais apenas quando a geração for variável. Use a unidade do total anual. Zero = sem geração. Vazio = desconhecido."})
        notes.append({"Campo": MONTHLY_PROFILE, "Opções": "Use apenas para geração variável sem quantidades mensais. Exemplo: Jan=Típico | Fev=Maior que o típico. Meses não listados ficam com zero."})
        notes.append({"Campo": "Níveis do perfil", "Opções": " | ".join(LEVEL_WEIGHTS)})
        notes.append({"Campo": STORAGE_TIME, "Opções": "Tempo usual em dias. Use 0 para despacho imediato ou deixe em branco se desconhecido."})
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
    legacy = {field for field in LEGACY_FIELDS if field in data.columns}
    if legacy:
        mapping = {field: LEGACY_FIELDS[field] for field in legacy if LEGACY_FIELDS[field] not in data.columns}
        data = data.rename(columns=mapping)
        if "Tratamento" in mapping:
            data[TREATMENT] = data[TREATMENT].map(lambda value: LEGACY_TREATMENTS.get(value, value))
        # As definições antigas de custo são diferentes das novas. Solicita-se revisão.
        for former in ("Custo de geração", "Custo de gestão"):
            if former in mapping and data[mapping[former]].map(text_value).any():
                raise ValueError("Use o modelo atualizado para revisar os custos do arquivo antigo.")
    optional = {*COORDINATES, MONTHLY_PROFILE, STORAGE_TIME}
    if legacy:
        optional.update((STORAGE, INTEREST))
    missing = set(WORKBOOK_FIELDS) - set(data.columns) - optional
    if missing:
        raise ValueError("Colunas ausentes: " + ", ".join(sorted(missing)))
    records = []
    for row in data.reindex(columns=WORKBOOK_FIELDS, fill_value="").to_dict("records"):
        if not any(text_value(value) for value in row.values()):
            continue
        if legacy:
            row["_legacy"] = True
            row[STORAGE] = row[STORAGE] or "Não sabe informar"
        records.append(row)
    return records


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
    present_fields = {key for record in records for key in record}
    legacy_fields = tuple(field for field in LEGACY_EXPORT_FIELDS if field in present_fields and field not in EXPORT_FIELDS)
    with open(output, "w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=(*EXPORT_FIELDS, *legacy_fields), delimiter=";", extrasaction="ignore")
        writer.writeheader()
        for record in records:
            # Impede que texto digitado seja interpretado como fórmula no Excel.
            writer.writerow({
                key: "'" + value if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")) else value
                for key, value in record.items()
            })


def manual_row(item_id, number, previous_rows):
    saved_addresses = st.session_state.setdefault("saved_addresses", {})
    location_fields = (MUNICIPALITY, "Endereço", *COORDINATES)
    with st.expander(f"Resíduo {number}", expanded=True):
        row = {}
        for field in (RESIDUE, "Unidade geradora"):
            row[field] = st.text_input(field, key=f"{item_id}-{field}")
        row["Processo gerador"] = st.text_input(
            "Processo gerador", key=f"{item_id}-processo",
            help="Exemplos: corte e serragem de madeira, lavagem de matéria-prima, tratamento de efluentes ou moagem de grãos.",
        )

        reusable = {
            f"Mesmo endereço do resíduo {index} — {previous['Unidade geradora'] or previous[MUNICIPALITY]}": previous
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
                suggestion = point.get("municipality")
                suggested_city = MUNICIPALITY_LOOKUP.get(normalized_name(suggestion))
                if suggested_city and suggestion != previous_point.get("municipality"):
                    st.session_state[municipality_key] = suggested_city
                saved_addresses[item_id] = point
            point = saved_addresses.get(item_id, {})
            if municipality_key not in st.session_state and point.get("municipality"):
                suggestion = MUNICIPALITY_LOOKUP.get(normalized_name(point["municipality"]))
                if suggestion:
                    st.session_state[municipality_key] = suggestion
            row[MUNICIPALITY] = st.selectbox(
                MUNICIPALITY, MUNICIPALITIES, index=None, key=municipality_key,
                placeholder="Digite para buscar, por exemplo: cric",
            )
            row.update({"Endereço": point.get("address", ""), "Latitude": point.get("latitude"),
                        "Longitude": point.get("longitude")})
        year, quantity, unit = st.columns(3)
        row["Ano"] = year.number_input("Ano de referência", 1900, date.today().year, date.today().year - 1, key=f"{item_id}-ano")
        row["Quantidade anual"] = quantity.number_input("Quantidade anual", min_value=0.0, value=None, key=f"{item_id}-total")
        row["Unidade"] = unit.selectbox("Unidade", UNITS, index=None, key=f"{item_id}-unidade")
        row["Frequência"] = st.selectbox("Frequência de geração", FREQUENCIES, index=None, key=f"{item_id}-freq")
        row["Sazonalidade"] = st.radio(
            "Sazonalidade (como é a geração desse resíduo durante o ano?)",
            SEASONS, index=None, key=f"{item_id}-saz",
        )
        if row["Sazonalidade"] == SEASONS[0]:
            st.caption("O total anual será dividido igualmente pelos 12 meses.")
        elif row["Sazonalidade"] == SEASONS[1]:
            method = st.radio("Como prefere informar a variação?", MONTHLY_METHODS, key=f"{item_id}-metodo")
            row["_monthly_method"] = method
            if method == MONTHLY_METHODS[0]:
                months = st.multiselect("Meses em que o resíduo é gerado", MONTHS, key=f"{item_id}-meses")
                if months:
                    st.caption("Típico é um mês normal de geração, usado como referência para comparar os demais. Meses não selecionados recebem zero.")
                profile = []
                for month in MONTHS:
                    if month not in months:
                        continue
                    level = st.selectbox(
                        f"{month} — nível de geração", list(LEVEL_WEIGHTS),
                        index=2, key=f"{item_id}-{month}-nivel",
                    )
                    profile.append(f"{month}={level}")
                row[MONTHLY_PROFILE] = " | ".join(profile)
            else:
                st.caption("Use a unidade do total anual. Digite 0 se não houve geração. Deixe vazio se o valor é desconhecido.")
                for month, column in zip(MONTHS, st.columns(3) * 4):
                    row[month] = column.number_input(month, min_value=0.0, value=None, key=f"{item_id}-{month}")
        treatment, destination = st.columns(2)
        row[TREATMENT] = treatment.selectbox(TREATMENT, TREATMENTS, index=None, key=f"{item_id}-tratamento")
        row[DESTINATION] = destination.selectbox(DESTINATION, DESTINATIONS, index=None, key=f"{item_id}-destino")
        row["Detalhes da destinação"] = st.text_input("Outras destinações ou detalhes", key=f"{item_id}-detalhes")
        storage, duration = st.columns(2)
        row[STORAGE] = storage.selectbox(STORAGE, STORAGE_FORMS, index=None, key=f"{item_id}-armazenamento")
        row[STORAGE_TIME] = duration.number_input(
            STORAGE_TIME, min_value=0.0, value=None, key=f"{item_id}-tempo",
            help="Informe o tempo usual em dias. Use 0 para despacho imediato ou deixe em branco se não souber.",
        )
        st.caption("Custos opcionais. Manuseio inclui movimentação e acondicionamento internos. Despacho inclui as despesas de saída, como transporte pago pela empresa.")
        for field, unit_key in COST_UNIT_FIELDS.items():
            amount, basis = st.columns(2)
            row[field] = amount.number_input(field, min_value=0.0, value=None, key=f"{item_id}-{field}")
            row[unit_key] = basis.selectbox(unit_key, COST_UNITS, index=None, key=f"{item_id}-{unit_key}")
        row[INTEREST] = st.radio(INTEREST, ("Sim", "Não"), index=None, horizontal=True, key=f"{item_id}-interesse")
        if len(st.session_state.residue_ids) > 1 and st.button("Remover este resíduo", key=f"remove-{item_id}"):
            st.session_state.residue_ids.remove(item_id)
            saved_addresses.pop(item_id, None)
            st.rerun()
        return row


def submission_attachment(receipt, company, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Resíduos"
    fields = ("Protocolo", *COMPANY_FIELDS, *COLUMNS)
    sheet.append(fields)
    for row in rows:
        record = {"Protocolo": receipt, **company, **row}
        sheet.append([record.get(field) for field in fields])
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def notify_submission(receipt, company, rows):
    try:
        config = st.secrets.get("email", {})
        if not config.get("enabled", False):
            return
        api_key, sender, recipient = (config[field].strip() for field in ("api_key", "sender", "recipient"))
        if not all((api_key, sender, recipient)):
            raise ValueError
        name = " ".join(company[TRADE_NAME].split())
        attachment = submission_attachment(receipt, company, rows)
        response = requests.post(
            "https://api.resend.com/emails",
            headers={"Authorization": f"Bearer {api_key}", "Idempotency-Key": f"atlas/{receipt}"},
            json={
                "from": sender,
                "to": [recipient],
                "subject": f"Atlas SC — {name} respondeu ao formulário",
                "text": f"{name} confirmou o envio do formulário do Atlas.\nProtocolo: {receipt}\nResíduos informados: {len(rows)}",
                "attachments": [{
                    "filename": f"atlas-{receipt}.xlsx",
                    "content": base64.b64encode(attachment).decode("ascii"),
                }],
            },
            timeout=(4, 12),
        )
        if not response.ok:
            LOG.warning("E-mail do Atlas: HTTP %s para o protocolo %s", response.status_code, receipt)
    except FileNotFoundError:
        return
    except Exception as error:
        LOG.warning("E-mail do Atlas: falha %s para o protocolo %s", type(error).__name__, receipt)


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
    company_labels = {TRADE_NAME: "Nome fantasia ou nome pelo qual a empresa é conhecida"}
    company = {field: st.text_input(company_labels.get(field, field)).strip() for field in COMPANY_FIELDS}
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
        had_saved_copy = bool(saved)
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
        if saved and not had_saved_copy:
            notify_submission(digest, company, cleaned)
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
