"""Outlook Connector — Conector Python para Microsoft Outlook via Graph API."""

from outlook_connector.client import OutlookClient
from outlook_connector.config import OutlookConfig
from outlook_connector.exceptions import (
    AuthenticationError,
    ConfigurationError,
    GraphAPIError,
    OutlookConnectorError,
)

__all__ = [
    "OutlookClient",
    "OutlookConfig",
    "AuthenticationError",
    "ConfigurationError",
    "GraphAPIError",
    "OutlookConnectorError",
]
