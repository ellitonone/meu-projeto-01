"""Serviço de calendário do Outlook."""

from __future__ import annotations

import logging
from datetime import datetime
from typing import TYPE_CHECKING

import requests

from outlook_connector.exceptions import GraphAPIError
from outlook_connector.models import Event

if TYPE_CHECKING:
    from outlook_connector.auth import OutlookAuth
    from outlook_connector.config import OutlookConfig

logger = logging.getLogger(__name__)


class CalendarService:
    """Serviço para operações de calendário via Microsoft Graph API."""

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

    def list_events(
        self,
        top: int = 25,
        skip: int = 0,
        start_datetime: datetime | None = None,
        end_datetime: datetime | None = None,
        order_by: str = "start/dateTime",
    ) -> list[Event]:
        """Lista eventos do calendário.

        Args:
            top: Número máximo de eventos a retornar.
            skip: Número de eventos a pular.
            start_datetime: Filtrar eventos a partir desta data.
            end_datetime: Filtrar eventos até esta data.
            order_by: Ordenação dos resultados.

        Returns:
            Lista de eventos.
        """
        user_path = self._get_user_path()

        if start_datetime and end_datetime:
            url = f"{self._config.graph_base_url}{user_path}/calendarView"
            params: dict[str, str | int] = {
                "startDateTime": start_datetime.isoformat(),
                "endDateTime": end_datetime.isoformat(),
                "$top": top,
                "$skip": skip,
                "$orderby": order_by,
            }
        else:
            url = f"{self._config.graph_base_url}{user_path}/events"
            params = {
                "$top": top,
                "$skip": skip,
                "$orderby": order_by,
            }

        response = requests.get(url, headers=self._get_headers(), params=params, timeout=30)
        data = self._handle_response(response)

        return [Event.model_validate(evt) for evt in data.get("value", [])]

    def get_event(self, event_id: str) -> Event:
        """Obtém um evento específico.

        Args:
            event_id: ID do evento.

        Returns:
            Evento completo.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/events/{event_id}"

        response = requests.get(url, headers=self._get_headers(), timeout=30)
        data = self._handle_response(response)

        return Event.model_validate(data)

    def create_event(
        self,
        subject: str,
        start: datetime,
        end: datetime,
        body: str | None = None,
        body_type: str = "Text",
        location: str | None = None,
        attendees: list[str] | None = None,
        is_all_day: bool = False,
        time_zone: str = "UTC",
    ) -> Event:
        """Cria um novo evento no calendário.

        Args:
            subject: Título do evento.
            start: Data/hora de início.
            end: Data/hora de término.
            body: Descrição do evento.
            body_type: Tipo do corpo (Text ou HTML).
            location: Local do evento.
            attendees: Lista de e-mails dos participantes.
            is_all_day: Se é um evento de dia inteiro.
            time_zone: Fuso horário.

        Returns:
            Evento criado.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/events"

        payload: dict = {  # type: ignore[type-arg]
            "subject": subject,
            "start": {
                "dateTime": start.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": time_zone,
            },
            "end": {
                "dateTime": end.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": time_zone,
            },
            "isAllDay": is_all_day,
        }

        if body:
            payload["body"] = {
                "contentType": body_type,
                "content": body,
            }

        if location:
            payload["location"] = {"displayName": location}

        if attendees:
            payload["attendees"] = [
                {
                    "emailAddress": {"address": addr},
                    "type": "required",
                }
                for addr in attendees
            ]

        response = requests.post(url, headers=self._get_headers(), json=payload, timeout=30)
        data = self._handle_response(response)

        logger.info("Evento '%s' criado com sucesso", subject)
        return Event.model_validate(data)

    def update_event(
        self,
        event_id: str,
        subject: str | None = None,
        start: datetime | None = None,
        end: datetime | None = None,
        body: str | None = None,
        location: str | None = None,
        time_zone: str = "UTC",
    ) -> Event:
        """Atualiza um evento existente.

        Args:
            event_id: ID do evento.
            subject: Novo título.
            start: Nova data/hora de início.
            end: Nova data/hora de término.
            body: Nova descrição.
            location: Novo local.
            time_zone: Fuso horário.

        Returns:
            Evento atualizado.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/events/{event_id}"

        payload: dict[str, str | dict[str, str]] = {}

        if subject:
            payload["subject"] = subject
        if start:
            payload["start"] = {
                "dateTime": start.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": time_zone,
            }
        if end:
            payload["end"] = {
                "dateTime": end.strftime("%Y-%m-%dT%H:%M:%S"),
                "timeZone": time_zone,
            }
        if body:
            payload["body"] = {"contentType": "Text", "content": body}
        if location:
            payload["location"] = {"displayName": location}

        response = requests.patch(url, headers=self._get_headers(), json=payload, timeout=30)
        data = self._handle_response(response)

        logger.info("Evento %s atualizado", event_id)
        return Event.model_validate(data)

    def delete_event(self, event_id: str) -> None:
        """Exclui um evento.

        Args:
            event_id: ID do evento a excluir.
        """
        user_path = self._get_user_path()
        url = f"{self._config.graph_base_url}{user_path}/events/{event_id}"

        response = requests.delete(url, headers=self._get_headers(), timeout=30)
        self._handle_response(response)
        logger.info("Evento %s excluído", event_id)
