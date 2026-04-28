"""Serviço de contatos do Outlook."""

from __future__ import annotations

import logging
from typing import TYPE_CHECKING

import requests

from outlook_connector.exceptions import GraphAPIError
from outlook_connector.models import Contact

if TYPE_CHECKING:
    from outlook_connector.auth import OutlookAuth
    from outlook_connector.config import OutlookConfig

logger = logging.getLogger(__name__)


class ContactsService:
    """Serviço para operações de contatos via Microsoft Graph API."""

    def __init__(self, auth: OutlookAuth, config: OutlookConfig) -> None:
        self._auth = auth
        self._config = config

    def _get_headers(self) -> dict[str, str]:
        token = self._auth.get_access_token()
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

    def _get_user_path(self) -> str:
        if self._config.auth_flow == "client_credentials":
            if not self._config.user_id:
                raise GraphAPIError(
                    "user_id é obrigatório para o fluxo client_credentials",
                    status_code=400,
                )
            return f"/users/{self._config.user_id}"
        return "/me"

    def _handle_response(self, response: requests.Response) -> dict:  # type: ignore[type-arg]
        if response.status_code >= 400:
            error_data = response.json().get("error", {})
            raise GraphAPIError(
                message=error_data.get("message", response.text),
                status_code=response.status_code,
                error_code=error_data.get("code"),
            )
        if response.status_code in (202, 204):
            return {}
        return response.json()  # type: ignore[no-any-return]

    def list_contacts(
        self,
        top: int = 25,
        skip: int = 0,
        filter_query: str | None = None,
        search: str | None = None,
        order_by: str = "displayName",
    ) -> list[Contact]:
        """Lista contatos.

        Args:
            top: Número máximo de contatos a retornar.
            skip: Número de contatos a pular.
            filter_query: Filtro OData opcional.
            search: Busca por texto.
            order_by: Ordenação dos resultados.

        Returns:
            Lista de contatos.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/contacts"

        params: dict[str, str | int] = {
            "$top": top,
            "$skip": skip,
            "$orderby": order_by,
        }
        if filter_query:
            params["$filter"] = filter_query
        if search:
            params["$search"] = f'"{search}"'

        response = requests.get(url, headers=self._get_headers(), params=params, timeout=30)
        data = self._handle_response(response)

        return [Contact.model_validate(ct) for ct in data.get("value", [])]

    def get_contact(self, contact_id: str) -> Contact:
        """Obtém um contato específico.

        Args:
            contact_id: ID do contato.

        Returns:
            Contato completo.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/contacts/{contact_id}"

        response = requests.get(url, headers=self._get_headers(), timeout=30)
        data = self._handle_response(response)

        return Contact.model_validate(data)

    def search_contacts(self, query: str, top: int = 10) -> list[Contact]:
        """Busca contatos por nome ou e-mail.

        Args:
            query: Texto de busca.
            top: Número máximo de resultados.

        Returns:
            Lista de contatos encontrados.
        """
        return self.list_contacts(top=top, search=query)
