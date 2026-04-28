"""Exceções customizadas do conector Outlook."""


class OutlookConnectorError(Exception):
    """Exceção base do conector Outlook."""


class AuthenticationError(OutlookConnectorError):
    """Erro de autenticação com o Microsoft Graph."""

    def __init__(self, message: str, error_code: str | None = None) -> None:
        self.error_code = error_code
        super().__init__(message)


class GraphAPIError(OutlookConnectorError):
    """Erro retornado pela Microsoft Graph API."""

    def __init__(
        self,
        message: str,
        status_code: int,
        error_code: str | None = None,
    ) -> None:
        self.status_code = status_code
        self.error_code = error_code
        super().__init__(message)


class ConfigurationError(OutlookConnectorError):
    """Erro de configuração do conector."""
