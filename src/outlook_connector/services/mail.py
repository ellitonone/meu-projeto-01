"""Serviço de e-mails do Outlook."""

from __future__ import annotations

import logging
from typing import TYPE_CHECKING

import requests

from outlook_connector.exceptions import GraphAPIError
from outlook_connector.models import Message

if TYPE_CHECKING:
    from outlook_connector.auth import OutlookAuth
    from outlook_connector.config import OutlookConfig

logger = logging.getLogger(__name__)


class MailService:
    """Serviço para operações de e-mail via Microsoft Graph API."""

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

    def list_messages(
        self,
        folder: str = "inbox",
        top: int = 25,
        skip: int = 0,
        filter_query: str | None = None,
        select: list[str] | None = None,
        order_by: str = "receivedDateTime desc",
    ) -> list[Message]:
        """Lista mensagens de e-mail.

        Args:
            folder: Pasta de e-mail (inbox, sentitems, drafts, etc.).
            top: Número máximo de mensagens a retornar.
            skip: Número de mensagens a pular (paginação).
            filter_query: Filtro OData opcional.
            select: Campos a retornar.
            order_by: Ordenação dos resultados.

        Returns:
            Lista de mensagens.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/mailFolders/{folder}/messages"

        params: dict[str, str | int] = {
            "$top": top,
            "$skip": skip,
            "$orderby": order_by,
        }
        if filter_query:
            params["$filter"] = filter_query
        if select:
            params["$select"] = ",".join(select)

        response = requests.get(url, headers=self._get_headers(), params=params, timeout=30)
        data = self._handle_response(response)

        return [Message.model_validate(msg) for msg in data.get("value", [])]

    def get_message(self, message_id: str) -> Message:
        """Obtém uma mensagem específica.

        Args:
            message_id: ID da mensagem.

        Returns:
            Mensagem completa.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/messages/{message_id}"

        response = requests.get(url, headers=self._get_headers(), timeout=30)
        data = self._handle_response(response)

        return Message.model_validate(data)

    def send_message(
        self,
        subject: str,
        body: str,
        to_recipients: list[str],
        cc_recipients: list[str] | None = None,
        bcc_recipients: list[str] | None = None,
        body_type: str = "Text",
        save_to_sent: bool = True,
    ) -> None:
        """Envia uma mensagem de e-mail.

        Args:
            subject: Assunto do e-mail.
            body: Corpo do e-mail.
            to_recipients: Lista de endereços dos destinatários.
            cc_recipients: Lista de endereços em cópia.
            bcc_recipients: Lista de endereços em cópia oculta.
            body_type: Tipo do corpo (Text ou HTML).
            save_to_sent: Se deve salvar na pasta Itens Enviados.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/sendMail"

        def _build_recipients(addresses: list[str]) -> list[dict[str, dict[str, str]]]:
            return [{"emailAddress": {"address": addr}} for addr in addresses]

        payload: dict = {  # type: ignore[type-arg]
            "message": {
                "subject": subject,
                "body": {
                    "contentType": body_type,
                    "content": body,
                },
                "toRecipients": _build_recipients(to_recipients),
            },
            "saveToSentItems": save_to_sent,
        }

        if cc_recipients:
            payload["message"]["ccRecipients"] = _build_recipients(cc_recipients)
        if bcc_recipients:
            payload["message"]["bccRecipients"] = _build_recipients(bcc_recipients)

        response = requests.post(url, headers=self._get_headers(), json=payload, timeout=30)
        self._handle_response(response)
        logger.info("E-mail enviado com sucesso para %s", to_recipients)

    def reply_to_message(
        self,
        message_id: str,
        comment: str,
    ) -> None:
        """Responde a uma mensagem.

        Args:
            message_id: ID da mensagem original.
            comment: Texto da resposta.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/messages/{message_id}/reply"

        payload = {"comment": comment}
        response = requests.post(url, headers=self._get_headers(), json=payload, timeout=30)
        self._handle_response(response)
        logger.info("Resposta enviada para mensagem %s", message_id)

    def forward_message(
        self,
        message_id: str,
        to_recipients: list[str],
        comment: str | None = None,
    ) -> None:
        """Encaminha uma mensagem.

        Args:
            message_id: ID da mensagem a encaminhar.
            to_recipients: Lista de endereços dos destinatários.
            comment: Comentário opcional.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/messages/{message_id}/forward"

        payload: dict = {  # type: ignore[type-arg]
            "toRecipients": [
                {"emailAddress": {"address": addr}} for addr in to_recipients
            ],
        }
        if comment:
            payload["comment"] = comment

        response = requests.post(url, headers=self._get_headers(), json=payload, timeout=30)
        self._handle_response(response)
        logger.info("Mensagem %s encaminhada para %s", message_id, to_recipients)

    def delete_message(self, message_id: str) -> None:
        """Exclui uma mensagem.

        Args:
            message_id: ID da mensagem a excluir.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/messages/{message_id}"

        response = requests.delete(url, headers=self._get_headers(), timeout=30)
        self._handle_response(response)
        logger.info("Mensagem %s excluída", message_id)

    def mark_as_read(self, message_id: str, is_read: bool = True) -> Message:
        """Marca uma mensagem como lida ou não lida.

        Args:
            message_id: ID da mensagem.
            is_read: True para marcar como lida, False para não lida.

        Returns:
            Mensagem atualizada.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/messages/{message_id}"

        payload = {"isRead": is_read}
        response = requests.patch(url, headers=self._get_headers(), json=payload, timeout=30)
        data = self._handle_response(response)

        return Message.model_validate(data)
