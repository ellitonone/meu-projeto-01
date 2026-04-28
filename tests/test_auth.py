"""Testes para o módulo de autenticação."""

from unittest.mock import MagicMock

import pytest

from outlook_connector.auth import OutlookAuth
from outlook_connector.config import OutlookConfig
from outlook_connector.exceptions import AuthenticationError


def _make_auth_with_mock_app(
    config: OutlookConfig,
) -> tuple[OutlookAuth, MagicMock]:
    """Cria um OutlookAuth com app MSAL mockado."""
    auth = OutlookAuth(config)
    mock_app = MagicMock()
    auth._app = mock_app
    return auth, mock_app


class TestOutlookAuth:
    """Testes para OutlookAuth."""

    def test_authority_url(self, config: OutlookConfig) -> None:
        """Verifica a URL de autoridade."""
        assert config.authority == "https://login.microsoftonline.com/test-tenant-id"

    def test_get_access_token_client_credentials(self, config: OutlookConfig) -> None:
        """Testa aquisição de token via client credentials."""
        auth, mock_app = _make_auth_with_mock_app(config)
        mock_app.get_accounts.return_value = []
        mock_app.acquire_token_for_client.return_value = {
            "access_token": "test-token-123",
        }

        token = auth.get_access_token()

        assert token == "test-token-123"
        mock_app.acquire_token_for_client.assert_called_once()

    def test_get_access_token_from_cache(self, config: OutlookConfig) -> None:
        """Testa obtenção de token do cache."""
        auth, mock_app = _make_auth_with_mock_app(config)
        mock_account = {"username": "user@test.com"}
        mock_app.get_accounts.return_value = [mock_account]
        mock_app.acquire_token_silent.return_value = {
            "access_token": "cached-token",
        }

        token = auth.get_access_token()

        assert token == "cached-token"
        mock_app.acquire_token_silent.assert_called_once()

    def test_get_access_token_failure(self, config: OutlookConfig) -> None:
        """Testa falha na aquisição de token."""
        auth, mock_app = _make_auth_with_mock_app(config)
        mock_app.get_accounts.return_value = []
        mock_app.acquire_token_for_client.return_value = {
            "error": "invalid_client",
            "error_description": "Client secret inválido",
        }

        with pytest.raises(AuthenticationError, match="Client secret inválido"):
            auth.get_access_token()

    def test_get_access_token_auth_code_without_token(
        self, config_auth_code: OutlookConfig
    ) -> None:
        """Testa erro ao tentar obter token sem autorização prévia."""
        auth, mock_app = _make_auth_with_mock_app(config_auth_code)
        mock_app.get_accounts.return_value = []

        with pytest.raises(AuthenticationError, match="Nenhum token disponível"):
            auth.get_access_token()

    def test_get_authorization_url(self, config_auth_code: OutlookConfig) -> None:
        """Testa geração de URL de autorização."""
        auth, mock_app = _make_auth_with_mock_app(config_auth_code)
        mock_app.initiate_auth_code_flow.return_value = {
            "auth_uri": "https://login.microsoftonline.com/authorize?client_id=test",
            "state": "test-state",
        }

        url = auth.get_authorization_url(redirect_uri="http://localhost:8000/callback")

        assert "login.microsoftonline.com" in url
        mock_app.initiate_auth_code_flow.assert_called_once()

    def test_acquire_token_by_authorization_code(
        self, config_auth_code: OutlookConfig
    ) -> None:
        """Testa troca de código de autorização por token."""
        auth, mock_app = _make_auth_with_mock_app(config_auth_code)
        mock_app.initiate_auth_code_flow.return_value = {
            "auth_uri": "https://login.microsoftonline.com/authorize",
            "state": "test-state",
        }
        mock_app.acquire_token_by_auth_code_flow.return_value = {
            "access_token": "auth-code-token",
        }

        auth.get_authorization_url(redirect_uri="http://localhost:8000/callback")
        token = auth.acquire_token_by_authorization_code(
            code="test-code",
            redirect_uri="http://localhost:8000/callback",
        )

        assert token == "auth-code-token"

    def test_token_cache_serialization(self, config: OutlookConfig) -> None:
        """Testa serialização do cache de tokens."""
        auth = OutlookAuth(config)
        cache_data = auth.save_token_cache()
        assert isinstance(cache_data, str)

        auth.load_token_cache(cache_data)
