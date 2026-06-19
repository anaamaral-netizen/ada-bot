# Ada — Bot de Relatórios de Uso B2G/B2B

Slack bot interno da Jus Soluções para geração automática de relatórios de uso de clientes B2G/B2B.

## Como usar no Slack

```
@ada relatório mensal AGU, PID 12345678
@ada trimestral MPAP, PID 51327089
@ada março a maio 2026, TRT 16, PID 99887766
```

Também funciona via DM direta com o bot (sem precisar do @ada).

## Setup do Slack App (api.slack.com)

### 1. Habilitar Socket Mode
- Settings > Socket Mode → Enable Socket Mode
- Crie um App-Level Token com scope `connections:write`
- Guarde o token (começa com `xapp-`)

### 2. Permissões do Bot
- OAuth & Permissions > Bot Token Scopes:
  - `app_mentions:read`
  - `chat:write`
  - `files:write`
  - `im:history` (para DMs)
  - `im:write`

### 3. Eventos
- Event Subscriptions > Subscribe to bot events:
  - `app_mention`
  - `message.im`

### 4. Instalar no workspace
- OAuth & Permissions > Install to Workspace
- Copie o Bot User OAuth Token (começa com `xoxb-`)

## Deploy no Railway

### 1. Criar projeto
- railway.app > New Project > Deploy from GitHub repo
- Selecione este repositório

### 2. Configurar variáveis de ambiente
Settings > Variables — adicione:

| Variável | Valor |
|---|---|
| `SLACK_BOT_TOKEN` | `xoxb-...` (OAuth & Permissions) |
| `SLACK_APP_TOKEN` | `xapp-...` (Basic Information > App-Level Tokens) |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | JSON da service account (em uma linha) |
| `PID_MPRS` | PID do MPRS (usa agregação diária) |

### 3. Deploy
Railway detecta o `Procfile` automaticamente e sobe o worker.

## Estrutura do projeto

```
ada-bot/
├── app.py           # Bot Slack — parser de mensagens e handlers
├── relatorio.py     # Lógica de query BigQuery + geração de XLSX
├── requirements.txt
├── Procfile         # Comando de start para Railway
└── .env.example     # Template de variáveis de ambiente
```

## Dependência de infra

O bot precisa de uma **service account** no BigQuery com acesso read-only às tabelas:
- `jusbrasil-155317.data_production_box_db.box_account_link`
- `jusbrasil-155317.data_production_network.jusbrasil_perfil`
- `jusbrasil-155317.data_production_network.jusbrasil_usuario`
- `jusbrasil-155317.data_analytics_dataform.ga4_events`
- `jusbrasil-155317.data_production_box_db.box_resource_use`

Solicitar via ticket para tech/security (canal #team-tech-security-requests).
