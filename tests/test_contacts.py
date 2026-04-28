"""Testes para o serviço de contatos."""

from unittest.mock import patch

import responses

from outlook_connector import OutlookClient, OutlookConfig

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class TestContactsService:
    """Testes para ContactsService."""

    @responses.activate
    def test_list_contacts(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa listagem de contatos."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/contacts",
            json={
                "value": [
                    {
                        "id": "ct-1",
                        "displayName": "João Silva",
                        "givenName": "João",
                        "surname": "Silva",
                        "emailAddresses": [
                            {"name": "João", "address": "joao@test.com"}
                        ],
                        "mobilePhone": "+5511999999999",
                        "businessPhones": ["+551133334444"],
                        "companyName": "Empresa XYZ",
                        "jobTitle": "Desenvolvedor",
                    },
                    {
                        "id": "ct-2",
                        "displayName": "Maria Santos",
                        "givenName": "Maria",
                        "surname": "Santos",
                        "emailAddresses": [
                            {"name": "Maria", "address": "maria@test.com"}
                        ],
                        "mobilePhone": None,
                        "businessPhones": [],
                        "companyName": None,
                        "jobTitle": None,
                    },
                ]
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            contacts = client.contacts.list_contacts(top=10)

        assert len(contacts) == 2
        assert contacts[0].display_name == "João Silva"
        assert contacts[0].email_addresses[0].address == "joao@test.com"
        assert contacts[1].display_name == "Maria Santos"

    @responses.activate
    def test_get_contact(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa obtenção de contato específico."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/contacts/ct-123",
            json={
                "id": "ct-123",
                "displayName": "Pedro Costa",
                "givenName": "Pedro",
                "surname": "Costa",
                "emailAddresses": [
                    {"name": "Pedro", "address": "pedro@test.com"}
                ],
                "mobilePhone": "+5511988887777",
                "businessPhones": [],
                "companyName": "Tech Corp",
                "jobTitle": "Gerente",
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            contact = client.contacts.get_contact("ct-123")

        assert contact.id == "ct-123"
        assert contact.display_name == "Pedro Costa"
        assert contact.company_name == "Tech Corp"

    @responses.activate
    def test_search_contacts(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa busca de contatos."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/contacts",
            json={
                "value": [
                    {
                        "id": "ct-1",
                        "displayName": "Ana Oliveira",
                        "emailAddresses": [
                            {"name": "Ana", "address": "ana@test.com"}
                        ],
                        "businessPhones": [],
                    },
                ]
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            contacts = client.contacts.search_contacts("Ana", top=5)

        assert len(contacts) == 1
        assert contacts[0].display_name == "Ana Oliveira"

    @responses.activate
    def test_list_contacts_with_filter(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa listagem de contatos com filtro OData."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/contacts",
            json={"value": []},
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            contacts = client.contacts.list_contacts(
                filter_query="givenName eq 'João'"
            )

        assert contacts == []
        assert "%24filter" in responses.calls[0].request.url
