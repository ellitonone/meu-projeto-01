"""Módulo de autenticação OAuth2 via MSAL para Microsoft Graph."""

import logging

import msal  # type: ignore[import-untyped]

from outlook_connector.config import OutlookConfig
from outlook_connector.exceptions import AuthenticationError

logger = logging.getLogger(__name__)


class OutlookAuth:
    """Gerenciador de autenticação OAuth2 para Microsoft Graph."""

    def __init__(self, config: OutlookConfig) -> None:
        self._config = config
        self._token_cache = msal.SerializableTokenCache()
        self._app: msal.ConfidentialClientApplication | None = None
        self._access_token: str | None = None

    @property
    def app(self) -> msal.ConfidentialClientApplication:
        """Retorna a aplicação MSAL (cria se necessário)."""
        if self._app is None:
            self._app = msal.ConfidentialClientApplication(
                client_id=self._config.client_id,
                client_credential=self._config.client_secret,
                authority=self._config.authority,
                token_cache=self._token_cache,
            )
        return self._app

    def get_access_token(self) -> str:
        """Obtém um token de acesso válido.

        Tenta usar o cache primeiro; se não houver token válido,
        adquire um novo conforme o fluxo configurado.

        Returns:
            Token de acesso válido.

        Raises:
            AuthenticationError: Se não for possível obter o token.
        """
        accounts = self.app.get_accounts()
        if accounts:
            result = self.app.acquire_token_silent(
                scopes=self._config.scopes,
                account=accounts[0],
            )
            if result and "access_token" in result:
                self._access_token = result["access_token"]
                return self._access_token

        if self._config.auth_flow == "client_credentials":
            return self._acquire_token_client_credentials()

        raise AuthenticationError(
            "Nenhum token disponível. Para o fluxo 'authorization_code', "
            "use acquire_token_by_authorization_code() primeiro."
        )

    def _acquire_token_client_credentials(self) -> str:
        """Adquire token via client credentials flow."""
        result = self.app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"],
        )
        if result and "access_token" in result:
            self._access_token = result["access_token"]
            logger.info("Token adquirido via client credentials.")
            return self._access_token

        if result:
            error_description = result.get("error_description", "Erro desconhecido")
            error_code = result.get("error", None)
        else:
            error_description = "Sem resposta"
            error_code = None
        raise AuthenticationError(
            f"Falha ao adquirir token: {error_description}",
            error_code=error_code,
        )

    def get_authorization_url(
        self,
        redirect_uri: str,
        scopes: list[str] | None = None,
        state: str | None = None,
    ) -> str:
        """Gera a URL de autorização para o fluxo authorization code.

        Args:
            redirect_uri: URI de redirecionamento após autorização.
            scopes: Escopos solicitados (usa os da config se não fornecido).
            state: Valor state para proteção CSRF.

        Returns:
            URL de autorização.
        """
        flow = self.app.initiate_auth_code_flow(
            scopes=scopes or self._config.scopes,
            redirect_uri=redirect_uri,
            state=state,
        )
        self._auth_code_flow = flow
        auth_uri: str = flow["auth_uri"]
        return auth_uri

    def acquire_token_by_authorization_code(
        self,
        code: str,
        redirect_uri: str,
        scopes: list[str] | None = None,
    ) -> str:
        """Troca o código de autorização por um token de acesso.

        Args:
            code: Código de autorização recebido.
            redirect_uri: URI de redirecionamento utilizado.
            scopes: Escopos solicitados.

        Returns:
            Token de acesso.

        Raises:
            AuthenticationError: Se a troca falhar.
        """
        if not hasattr(self, "_auth_code_flow"):
            flow = self.app.initiate_auth_code_flow(
                scopes=scopes or self._config.scopes,
                redirect_uri=redirect_uri,
            )
        else:
            flow = self._auth_code_flow

        auth_response = {"code": code, "state": flow.get("state", "")}
        result = self.app.acquire_token_by_auth_code_flow(
            auth_code_flow=flow,
            auth_response=auth_response,
        )

        if "access_token" in result:
            self._access_token = result["access_token"]
            logger.info("Token adquirido via authorization code.")
            return self._access_token

        error_description = result.get("error_description", "Erro desconhecido")
        error_code = result.get("error", None)
        raise AuthenticationError(
            f"Falha ao trocar código por token: {error_description}",
            error_code=error_code,
        )

    @property
    def token_cache(self) -> msal.SerializableTokenCache:
        """Cache de tokens para persistência."""
        return self._token_cache

    def load_token_cache(self, cache_data: str) -> None:
        """Carrega dados do cache de tokens.

        Args:
            cache_data: Dados serializados do cache.
        """
        self._token_cache.deserialize(cache_data)

    def save_token_cache(self) -> str:
        """Serializa o cache de tokens para persistência.

        Returns:
            Dados serializados do cache.
        """
        result: str = self._token_cache.serialize()
        return result
