"""Cliente principal do conector Outlook."""

from outlook_connector.auth import OutlookAuth
from outlook_connector.config import OutlookConfig
from outlook_connector.services.calendar import CalendarService
from outlook_connector.services.contacts import ContactsService
from outlook_connector.services.mail import MailService


class OutlookClient:
    """Cliente unificado para acesso ao Microsoft Outlook via Graph API.

    Exemplo de uso:
        >>> config = OutlookConfig(
        ...     client_id="...",
        ...     client_secret="...",
        ...     tenant_id="...",
        ... )
        >>> client = OutlookClient(config)
        >>> emails = client.mail.list_messages(top=5)
    """

    def __init__(self, config: OutlookConfig) -> None:
        self._config = config
        self._auth = OutlookAuth(config)
        self._mail: MailService | None = None
        self._calendar: CalendarService | None = None
        self._contacts: ContactsService | None = None

    @property
    def auth(self) -> OutlookAuth:
        """Acesso ao gerenciador de autenticação."""
        return self._auth

    @property
    def mail(self) -> MailService:
        """Acesso ao serviço de e-mails."""
        if self._mail is None:
            self._mail = MailService(self._auth, self._config)
        return self._mail

    @property
    def calendar(self) -> CalendarService:
        """Acesso ao serviço de calendário."""
        if self._calendar is None:
            self._calendar = CalendarService(self._auth, self._config)
        return self._calendar

    @property
    def contacts(self) -> ContactsService:
        """Acesso ao serviço de contatos."""
        if self._contacts is None:
            self._contacts = ContactsService(self._auth, self._config)
        return self._contacts
