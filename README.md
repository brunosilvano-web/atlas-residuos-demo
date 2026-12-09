# Atlas de Bioenergia SC — coleta com Google Sheets

## 1. Crie duas planilhas no Drive

Com a conta Google que vai administrar a coleta, crie dois arquivos Google Sheets separados: **Atlas – Respostas** e **Atlas – Recuperação**. Renomeie a primeira aba de cada arquivo para **Respostas** e deixe-a vazia. No primeiro envio, o app cria os cabeçalhos. Guarde o arquivo de recuperação em uma pasta privada, sem permissões herdadas da pasta compartilhada com a equipe.

Em **Compartilhar**, mantenha **Acesso geral → Restrito**. No arquivo principal, adicione nominalmente as pessoas autorizadas, preferencialmente como leitoras. No arquivo de recuperação, mantenha apenas o seu acesso humano. Adicione a conta de serviço como **Editora** nos dois arquivos, depois de criá-la no passo 2.

Para cada planilha, copie o trecho da URL entre /d/ e /edit. Ele é o ID do arquivo. O ID numérico gid identifica a aba e não é usado aqui.

## 2. Crie a identidade usada pelo formulário

1. Abra https://console.cloud.google.com/ e crie ou selecione um projeto.
2. Em **APIs e serviços → Biblioteca**, procure **Google Sheets API** e clique em **Ativar**. O app escreve em planilhas existentes usando a API do Sheets.
3. Em **IAM e administrador → Contas de serviço**, crie uma conta de serviço dedicada. Nenhum papel geral no projeto Google Cloud é necessário para o acesso às duas planilhas. O acesso a elas é concedido via Compartilhar.
4. Abra a conta de serviço e acesse **Chaves → Adicionar chave → Criar nova chave → JSON**. Se a organização bloquear a criação de chaves ou o compartilhamento com a conta de serviço, peça a configuração ao administrador do Google Workspace antes de continuar.
5. Copie o **client_email** do JSON e compartilhe as duas planilhas com esse endereço como **Editor**.

A chave JSON dá acesso em nome do aplicativo. Guarde-a em local restrito. Coloque seu conteúdo somente nos Secrets do Streamlit. Se houver exposição, revogue a chave e gere outra.

## 3. Configure os Secrets do Streamlit Community Cloud

Abra **Settings → Secrets** do app e adicione os blocos abaixo ao conteúdo existente. Coloque as chaves de nível superior antes de qualquer cabeçalho entre colchetes. Mantenha o valor de TEST_EXPORT_PASSWORD se você já usa o painel de download. Se omitir essa senha, a consulta continua disponível pelo Drive.

```toml
STORAGE_BACKEND = "google_sheets"
TEST_EXPORT_PASSWORD = "use-uma-senha-forte-para-o-painel"

[google_sheets]
primary_id = "ID-DA-PLANILHA-PRINCIPAL"
recovery_id = "ID-DA-PLANILHA-DE-RECUPERACAO"

[google_service_account]
type = "service_account"
project_id = "copie-o-valor-do-JSON"
private_key_id = "copie-o-valor-do-JSON"
private_key = "-----BEGIN PRIVATE KEY-----\nSUBSTITUA-PELO-VALOR-COMPLETO-DO-JSON\n-----END PRIVATE KEY-----\n"
client_email = "copie-o-valor-do-JSON"
token_uri = "https://oauth2.googleapis.com/token"
```

Copie o valor integral de private_key do JSON para a linha TOML, preservando os separadores \n e as aspas duplas externas. Os campos acima bastam para a conexão. Salve os Secrets no painel do Streamlit. Dados de autenticação não devem entrar no GitHub.

## 4. Atualize o código e faça um envio fictício

1. Se quiser guardar os testes antigos, exporte antes as respostas do SQLite ou do PostgreSQL. O novo destino não importa os dados anteriores automaticamente.
2. No repositório GitHub ligado ao Streamlit, substitua **app.py** e **requirements.txt** juntos. Confirme que **mapa_endereco/index.html** existe.
3. Quando o app atualizar, confirme um envio fictício com dois resíduos. Verifique nas duas planilhas se aparecem duas linhas com o mesmo protocolo. Latitude e longitude, quando informadas, devem aparecer como números.
4. Se só a planilha de recuperação confirmar, o app mostra esse status e o protocolo. Depois de ajustar o acesso ou a disponibilidade da planilha principal, use **Repetir gravação da cópia pendente** na mesma sessão. A consulta direta aos arquivos no Drive também funciona sem o painel de exportação do app.
5. Se nenhuma gravação for confirmada, mantenha a página aberta e tente novamente depois de verificar a configuração. O app verifica o protocolo antes de acrescentar linhas numa nova tentativa. A proteção contra gravações simultâneas vale dentro de um mesmo processo. O Sheets não impõe unicidade entre instâncias.

O botão de exportação consulta as duas planilhas e mostra erro se alguma estiver inacessível, para não apresentar uma exportação incompleta. Sem STORAGE_BACKEND configurado, a demonstração local continua usando SQLite. Para publicar com a integração, confirme STORAGE_BACKEND nos Secrets e confira um envio real de teste nas duas planilhas antes de compartilhar o formulário.

As duas planilhas dependem do Google e da mesma credencial. A recuperação ajuda quando há problema em um dos arquivos. Uma indisponibilidade comum pode impedir as duas gravações. Para cobrir perda de acesso à conta Google, mantenha uma cópia periódica fora desse Drive.
