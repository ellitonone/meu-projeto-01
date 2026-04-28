"""Testes para o serviço de calendário."""

from datetime import datetime, timezone
from unittest.mock import patch

import responses

from outlook_connector import OutlookClient, OutlookConfig

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class TestCalendarService:
    """Testes para CalendarService."""

    @responses.activate
    def test_list_events(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa listagem de eventos."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/events",
            json={
                "value": [
                    {
                        "id": "evt-1",
                        "subject": "Reunião",
                        "start": {
                            "dateTime": "2025-01-15T10:00:00",
                            "timeZone": "UTC",
                        },
                        "end": {
                            "dateTime": "2025-01-15T11:00:00",
                            "timeZone": "UTC",
                        },
                        "isAllDay": False,
                    },
                ]
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            events = client.calendar.list_events(top=5)

        assert len(events) == 1
        assert events[0].subject == "Reunião"

    @responses.activate
    def test_list_events_calendar_view(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa listagem de eventos com intervalo de datas."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/calendarView",
            json={"value": []},
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            events = client.calendar.list_events(
                start_datetime=datetime(2025, 1, 1, tzinfo=timezone.utc),
                end_datetime=datetime(2025, 1, 31, tzinfo=timezone.utc),
            )

        assert events == []
        assert "calendarView" in responses.calls[0].request.url

    @responses.activate
    def test_get_event(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa obtenção de evento específico."""
        responses.add(
            responses.GET,
            f"{GRAPH_BASE}/users/user@test.com/events/evt-123",
            json={
                "id": "evt-123",
                "subject": "Daily standup",
                "start": {
                    "dateTime": "2025-01-15T09:00:00",
                    "timeZone": "UTC",
                },
                "end": {
                    "dateTime": "2025-01-15T09:15:00",
                    "timeZone": "UTC",
                },
                "isAllDay": False,
                "attendees": [
                    {
                        "emailAddress": {
                            "name": "Colega",
                            "address": "colega@test.com",
                        },
                        "type": "required",
                    }
                ],
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            event = client.calendar.get_event("evt-123")

        assert event.id == "evt-123"
        assert event.subject == "Daily standup"
        assert len(event.attendees) == 1

    @responses.activate
    def test_create_event(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa criação de evento."""
        responses.add(
            responses.POST,
            f"{GRAPH_BASE}/users/user@test.com/events",
            json={
                "id": "new-evt-1",
                "subject": "Novo evento",
                "start": {
                    "dateTime": "2025-02-01T14:00:00",
                    "timeZone": "UTC",
                },
                "end": {
                    "dateTime": "2025-02-01T15:00:00",
                    "timeZone": "UTC",
                },
                "isAllDay": False,
            },
            status=201,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            event = client.calendar.create_event(
                subject="Novo evento",
                start=datetime(2025, 2, 1, 14, 0, tzinfo=timezone.utc),
                end=datetime(2025, 2, 1, 15, 0, tzinfo=timezone.utc),
                body="Descrição do evento",
                location="Sala 1",
                attendees=["colega@test.com"],
            )

        assert event.id == "new-evt-1"
        assert event.subject == "Novo evento"

    @responses.activate
    def test_update_event(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa atualização de evento."""
        responses.add(
            responses.PATCH,
            f"{GRAPH_BASE}/users/user@test.com/events/evt-123",
            json={
                "id": "evt-123",
                "subject": "Evento atualizado",
                "start": {
                    "dateTime": "2025-02-01T15:00:00",
                    "timeZone": "UTC",
                },
                "end": {
                    "dateTime": "2025-02-01T16:00:00",
                    "timeZone": "UTC",
                },
                "isAllDay": False,
            },
            status=200,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            event = client.calendar.update_event(
                "evt-123",
                subject="Evento atualizado",
            )

        assert event.subject == "Evento atualizado"

    @responses.activate
    def test_delete_event(
        self, config: OutlookConfig, mock_token: str
    ) -> None:
        """Testa exclusão de evento."""
        responses.add(
            responses.DELETE,
            f"{GRAPH_BASE}/users/user@test.com/events/evt-123",
            status=204,
        )

        client = OutlookClient(config)
        with patch.object(client.auth, "get_access_token", return_value=mock_token):
            client.calendar.delete_event("evt-123")

        assert len(responses.calls) == 1
