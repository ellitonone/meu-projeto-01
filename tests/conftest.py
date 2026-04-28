"""Fixtures compartilhadas para testes."""

from unittest.mock import patch

import pytest

from outlook_connector import OutlookClient, OutlookConfig


@pytest.fixture
def config() -> OutlookConfig:
    """Configuração de teste."""
    return OutlookConfig(
        client_id="test-client-id",
        client_secret="test-client-secret",
        tenant_id="test-tenant-id",
        user_id="user@test.com",
    )


@pytest.fixture
def config_auth_code() -> OutlookConfig:
    """Configuração com fluxo authorization code."""
    return OutlookConfig(
        client_id="test-client-id",
        client_secret="test-client-secret",
        tenant_id="test-tenant-id",
        auth_flow="authorization_code",
        scopes=["Mail.Read", "Mail.Send"],
    )


@pytest.fixture
def mock_token() -> str:
    """Token de acesso simulado."""
    return "mock-access-token-12345"


@pytest.fixture
def client(config: OutlookConfig, mock_token: str) -> OutlookClient:
    """Cliente Outlook com autenticação simulada."""
    client = OutlookClient(config)
    with patch.object(client.auth, "get_access_token", return_value=mock_token):
        yield client  # type: ignore[misc]
