"""Modelos de dados para o conector Outlook."""

from datetime import datetime

from pydantic import BaseModel, Field


class EmailAddress(BaseModel):
    """Endereço de e-mail."""

    name: str | None = None
    address: str


class Recipient(BaseModel):
    """Destinatário de e-mail."""

    email_address: EmailAddress = Field(alias="emailAddress")

    model_config = {"populate_by_name": True}


class EmailBody(BaseModel):
    """Corpo de um e-mail."""

    content_type: str = Field(default="Text", alias="contentType")
    content: str = ""

    model_config = {"populate_by_name": True}


class Message(BaseModel):
    """Mensagem de e-mail do Outlook."""

    id: str | None = None
    subject: str | None = None
    body: EmailBody | None = None
    sender: Recipient | None = None
    from_: Recipient | None = Field(default=None, alias="from")
    to_recipients: list[Recipient] = Field(default_factory=list, alias="toRecipients")
    cc_recipients: list[Recipient] = Field(default_factory=list, alias="ccRecipients")
    bcc_recipients: list[Recipient] = Field(default_factory=list, alias="bccRecipients")
    received_at: datetime | None = Field(default=None, alias="receivedDateTime")
    sent_at: datetime | None = Field(default=None, alias="sentDateTime")
    has_attachments: bool = Field(default=False, alias="hasAttachments")
    is_read: bool = Field(default=False, alias="isRead")
    importance: str = "normal"
    web_link: str | None = Field(default=None, alias="webLink")

    model_config = {"populate_by_name": True}


class DateTimeTimeZone(BaseModel):
    """Data/hora com fuso horário (formato Graph API)."""

    date_time: str = Field(alias="dateTime")
    time_zone: str = Field(default="UTC", alias="timeZone")

    model_config = {"populate_by_name": True}


class EventAttendee(BaseModel):
    """Participante de um evento."""

    email_address: EmailAddress = Field(alias="emailAddress")
    type: str = "required"

    model_config = {"populate_by_name": True}


class Event(BaseModel):
    """Evento do calendário do Outlook."""

    id: str | None = None
    subject: str | None = None
    body: EmailBody | None = None
    start: DateTimeTimeZone | None = None
    end: DateTimeTimeZone | None = None
    location: dict[str, str] | None = None
    attendees: list[EventAttendee] = Field(default_factory=list)
    is_all_day: bool = Field(default=False, alias="isAllDay")
    organizer: Recipient | None = None
    web_link: str | None = Field(default=None, alias="webLink")

    model_config = {"populate_by_name": True}


class Contact(BaseModel):
    """Contato do Outlook."""

    id: str | None = None
    display_name: str | None = Field(default=None, alias="displayName")
    given_name: str | None = Field(default=None, alias="givenName")
    surname: str | None = None
    email_addresses: list[EmailAddress] = Field(
        default_factory=list, alias="emailAddresses"
    )
    mobile_phone: str | None = Field(default=None, alias="mobilePhone")
    business_phones: list[str] = Field(default_factory=list, alias="businessPhones")
    company_name: str | None = Field(default=None, alias="companyName")
    job_title: str | None = Field(default=None, alias="jobTitle")

    model_config = {"populate_by_name": True}
