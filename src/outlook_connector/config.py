"""Configuração do conector Outlook."""

from typing import Literal

from pydantic import BaseModel, Field


class OutlookConfig(BaseModel):
    """Configuração para conexão com o Microsoft Outlook via Graph API."""

    client_id: str = Field(description="Application (client) ID do Azure AD")
    client_secret: str = Field(description="Client secret do Azure AD")
    tenant_id: str = Field(description="Directory (tenant) ID do Azure AD")
    auth_flow: Literal["client_credentials", "authorization_code"] = Field(
        default="client_credentials",
        description="Fluxo de autenticação OAuth2",
    )
    user_id: str | None = Field(
        default=None,
        description="ID ou e-mail do usuário (obrigatório para client_credentials)",
    )
    scopes: list[str] = Field(
        default_factory=lambda: ["https://graph.microsoft.com/.default"],
        description="Escopos de permissão do Microsoft Graph",
    )
    graph_base_url: str = Field(
        default="https://graph.microsoft.com/v1.0",
        description="URL base da Microsoft Graph API",
    )
    authority_base_url: str = Field(
        default="https://login.microsoftonline.com",
        description="URL base da autoridade de autenticação",
    )

    @property
    def authority(self) -> str:
        """URL completa da autoridade de autenticação."""
        return f"{self.authority_base_url}/{self.tenant_id}"
