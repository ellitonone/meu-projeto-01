# Outlook Connector

Conector Python para acesso ao Microsoft Outlook via **Microsoft Graph API**.

## Funcionalidades

- **Autenticação OAuth2** — suporte a fluxo client credentials e authorization code (MSAL)
- **E-mails** — listar, ler, enviar, responder, encaminhar e excluir mensagens
- **Calendário** — listar, criar, atualizar e excluir eventos
- **Contatos** — listar e buscar contatos

## Pré-requisitos

1. **Registro de aplicativo no Azure AD (Microsoft Entra ID)**:
   - Acesse o [Portal do Azure](https://portal.azure.com/) → **Azure Active Directory** → **App registrations** → **New registration**
   - Anote o `Application (client) ID` e `Directory (tenant) ID`
   - Em **Certificates & secrets**, crie um `Client secret`
   - Em **API permissions**, adicione as permissões necessárias do Microsoft Graph:
     - `Mail.Read`, `Mail.Send`, `Mail.ReadWrite`
     - `Calendars.Read`, `Calendars.ReadWrite`
     - `Contacts.Read`
     - `User.Read`

2. **Python 3.10+**

## Instalação

```bash
pip install -e .
```

Para desenvolvimento:

```bash
pip install -e ".[dev]"
```

## Uso Rápido

### Configuração

```python
from outlook_connector import OutlookClient, OutlookConfig

config = OutlookConfig(
    client_id="SEU_CLIENT_ID",
    client_secret="SEU_CLIENT_SECRET",
    tenant_id="SEU_TENANT_ID",
)

client = OutlookClient(config)
```

### Listar E-mails

```python
emails = client.mail.list_messages(top=10)
for email in emails:
    print(f"De: {email.sender}")
    print(f"Assunto: {email.subject}")
    print(f"Data: {email.received_at}")
    print("---")
```

### Enviar E-mail

```python
client.mail.send_message(
    subject="Olá do Outlook Connector!",
    body="Este é um e-mail de teste enviado via Microsoft Graph API.",
    to_recipients=["destinatario@exemplo.com"],
)
```

### Listar Eventos do Calendário

```python
events = client.calendar.list_events(top=5)
for event in events:
    print(f"Evento: {event.subject}")
    print(f"Início: {event.start}")
    print(f"Fim: {event.end}")
    print("---")
```

### Criar Evento no Calendário

```python
from datetime import datetime, timezone

client.calendar.create_event(
    subject="Reunião de equipe",
    start=datetime(2025, 1, 15, 10, 0, tzinfo=timezone.utc),
    end=datetime(2025, 1, 15, 11, 0, tzinfo=timezone.utc),
    body="Reunião semanal da equipe de desenvolvimento.",
    attendees=["colega@exemplo.com"],
)
```

### Listar Contatos

```python
contacts = client.contacts.list_contacts(top=10)
for contact in contacts:
    print(f"Nome: {contact.display_name}")
    print(f"E-mail: {contact.email_addresses}")
    print("---")
```

## Autenticação

O conector suporta dois modos de autenticação:

### Client Credentials (aplicação sem usuário)

Ideal para serviços backend e automações que acessam caixas de e-mail de qualquer usuário do tenant.

```python
config = OutlookConfig(
    client_id="SEU_CLIENT_ID",
    client_secret="SEU_CLIENT_SECRET",
    tenant_id="SEU_TENANT_ID",
    auth_flow="client_credentials",
    user_id="usuario@dominio.com",  # obrigatório neste fluxo
)
```

### Authorization Code (delegado/usuário)

Ideal para aplicações que acessam dados em nome de um usuário específico.

```python
config = OutlookConfig(
    client_id="SEU_CLIENT_ID",
    client_secret="SEU_CLIENT_SECRET",
    tenant_id="SEU_TENANT_ID",
    auth_flow="authorization_code",
    scopes=["Mail.Read", "Mail.Send", "Calendars.ReadWrite"],
)

# Obter URL de autorização
auth_url = client.auth.get_authorization_url(redirect_uri="http://localhost:8000/callback")
print(f"Acesse: {auth_url}")

# Após o usuário autorizar, troque o código pelo token
client.auth.acquire_token_by_authorization_code(
    code="CODIGO_RECEBIDO",
    redirect_uri="http://localhost:8000/callback",
)
```

## Estrutura do Projeto

```
src/
  outlook_connector/
    __init__.py          # Exportações públicas
    auth.py              # Autenticação OAuth2 via MSAL
    client.py            # Cliente principal (OutlookClient)
    config.py            # Configuração (OutlookConfig)
    exceptions.py        # Exceções customizadas
    models.py            # Modelos de dados (Pydantic)
    services/
      __init__.py
      mail.py            # Serviço de e-mails
      calendar.py        # Serviço de calendário
      contacts.py        # Serviço de contatos
tests/
  test_auth.py
  test_mail.py
  test_calendar.py
  test_contacts.py
```

## Testes

```bash
pytest
```

## Linting e Type Checking

```bash
ruff check src/ tests/
mypy src/
```

## Licença

MIT
