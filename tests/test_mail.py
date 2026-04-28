"""Testes para o serviço de e-mails."""

from unittest.mock import patch

import pytest
import responses

from outlook_connector import OutlookClient, OutlookConfig
from outlook_connector.exceptions import GraphAPIError

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class TestMailService:
    """Testes para MailService."""

    @responses.activate
    def test_list_messages(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa listagem de mensagens."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/mailFolders/inbox/messages",
            json={
                "value": [
                    {
                        "id": "msg-1",
                        "subject": "Teste",
                        "receivedDateTime": "2025-01-10T10:00:00Z",
                        "isRead": False,
                        "hasAttachments": False,
                        "importance": "normal",
                    },
                    {
                        "id": "msg-2",
                        "subject": "Outro teste",
                        "receivedDateTime": "2025-01-10T11:00:00Z",
                        "isRead": True,
                        "hasAttachments": True,
                        "importance": "high",
                    },
                ]
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            messages = client.mail.list_messages(top=10)

        assert len(messages) == 2
        assert messages[0].subject == "Teste"
        assert messages[1].subject == "Outro teste"
        assert messages[1].has_attachments is True

    @responses.activate
    def test_get_message(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa obtenção de mensagem específica."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/messages/msg-123",
            json={
                "id": "msg-123",
                "subject": "E-mail de teste",
                "body": {"contentType": "Text", "content": "Conteúdo do e-mail"},
                "from": {
                    "emailAddress": {
                        "name": "Remetente",
                        "address": "remetente@test.com",
                    }
                },
                "toRecipients": [
                    {
                        "emailAddress": {
                            "name": "Destinatário",
                            "address": "dest@test.com",
                        }
                    }
                ],
                "receivedDateTime": "2025-01-10T10:00:00Z",
                "isRead": False,
                "hasAttachments": False,
                "importance": "normal",
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            message = client.mail.get_message("msg-123")

        assert message.id == "msg-123"
        assert message.subject == "E-mail de teste"
        assert message.body is not None
        assert message.body.content == "Conteúdo do e-mail"

    @responses.activate
    def test_send_message(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa envio de e-mail."""
        responses.add(
            responses.POST,
            f"{GRAPH_BASE}/users/user@test.com/sendMail",
            status=202,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            client.mail.send_message(
                subject="Teste de envio",
                body="Corpo do e-mail",
                to_recipients=["dest@test.com"],
                cc_recipients=["cc@test.com"],
            )

        assert len(responses.calls) == 1
        request_body = responses.calls[0].request.body
        assert b"Teste de envio" in request_body  # type: ignore[arg-type]

    @responses.activate
    def test_reply_to_message(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa resposta a uma mensagem."""
        responses.add(
            responses.POST,
            f"{GRAPH_BASE}/users/user@test.com/messages/msg-123/reply",
            status=202,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            client.mail.reply_to_message("msg-123", "Resposta de teste")

        assert len(responses.calls) == 1

    @responses.activate
    def test_forward_message(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa encaminhamento de mensagem."""
        responses.add(
            responses.POST,
            f"{GRAPH_BASE}/users/user@test.com/messages/msg-123/forward",
            status=202,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            client.mail.forward_message(
                "msg-123",
                to_recipients=["forward@test.com"],
                comment="Encaminhando",
            )

        assert len(responses.calls) == 1

    @responses.activate
    def test_delete_message(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa exclusão de mensagem."""
        responses.add(
            responses.DELETE,
            f"{GRAPH_BASE}/users/user@test.com/messages/msg-123",
            status=204,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            client.mail.delete_message("msg-123")

        assert len(responses.calls) == 1

    @responses.activate
    def test_mark_as_read(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa marcar mensagem como lida."""
        responses.add(
            responses.PATCH,
            f"{GRAPH_BASE}/users/user@test.com/messages/msg-123",
            json={
                "id": "msg-123",
                "subject": "Teste",
                "isRead": True,
                "hasAttachments": False,
                "importance": "normal",
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            message = client.mail.mark_as_read("msg-123")

        assert message.is_read is True

    @responses.activate
    def test_api_error_handling(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa tratamento de erros da API."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/mailFolders/inbox/messages",
            json={
                "error": {
                    "code": "ErrorAccessDenied",
                    "message": "Access is denied.",
                }
            },
            status=403,
        )

        client = OutlookClient(config)
        with (
            patch.object(client.auth, "get_access_token", return_value=mock_token),
            pytest.raises(GraphAPIError) as exc_info,
        ):
            client.mail.list_messages()

        assert exc_info.value.status_code == 403
        assert exc_info.value.error_code == "ErrorAccessDenied"

    def test_missing_user_id_client_credentials(self) -> None:
        """Testa erro quando user_id não é fornecido em client_credentials."""
        config = OutlookConfig(
            client_id="test",
            client_secret="test",
            tenant_id="test",
            user_id=None,
        )
        client = OutlookClient(config)
        with (
            patch.object(client.auth, "get_access_token", return_value="token"),
            pytest.raises(GraphAPIError, match="user_id"),
        ):
            client.mail.list_messages()
