import ssl

from smtplib import SMTPAuthenticationError
from smtplib import SMTPConnectError
from smtplib import SMTPDataError
from smtplib import SMTPException
from smtplib import SMTPHeloError
from smtplib import SMTPNotSupportedError
from smtplib import SMTPRecipientsRefused
from smtplib import SMTPResponseException
from smtplib import SMTPSenderRefused
from smtplib import SMTPServerDisconnected


def _smtp_text(value: object) -> str:
    """Return server reply text. SMTP payloads are often bytes."""
    if value is None:
        return ""
    if isinstance(value, bytes):
        return value.decode(errors="replace").strip()
    return str(value).strip()


def _error_text(exc: BaseException) -> str:
    """Text for an exception that does not carry an SMTP status line."""
    if isinstance(exc, OSError) and exc.strerror:
        return str(exc.strerror)
    for arg in exc.args:
        if isinstance(arg, str) and arg.strip():
            return arg.strip()
    text = str(exc).strip()
    return text or exc.__class__.__name__


class RemindersException(Exception):
    """Base class for all Remdinders exceptions to allow catching one exception type."""
    pass


class MissingUser(RemindersException):
    """
    Simple wrapper to format a missing user correctly.
    """
    def __init__(self, username: str, record: str, row: str):
        message = f"Missing '{username}' on {record}, row={row}"
        super().__init__(message)


class AmbiguousUser(RemindersException):
    """
    Simple wrapper to format errors
    """
    def __init__(self, username: str, matches: list[str]):
        self.username = username
        self.matches = matches
        message = f"Ambiguous result for '{username}' matches: {', '.join(matches)}"
        super().__init__(message)


class EmailServerException(RemindersException):
    """
    Failure while connecting to, securing, or authenticating with the mail server.

    Built from the SMTP or connection exception that was raised. An SMTP
    response sets code and error. A refused sender also sets sender. When
    every recipient is refused, recipients maps each address to (code, message).
    """

    def __init__(self, exc: Exception):
        self.code: int | None = None
        self.error: str | None = None
        self.sender: str | None = None
        self.recipients: dict[str, tuple[int, str]] | None = None
        super().__init__(self._message(exc))

    def _message(self, exc: Exception) -> str:
        if isinstance(exc, SMTPResponseException):
            return self._from_response(exc)
        if isinstance(exc, SMTPRecipientsRefused):
            return self._from_recipients(exc)
        if isinstance(exc, SMTPServerDisconnected):
            return f"Email server disconnected: {_error_text(exc)}"
        if isinstance(exc, SMTPNotSupportedError):
            return f"Email server does not support this operation: {_error_text(exc)}"
        # SMTPException is an OSError, so it has to be handled before the
        # generic connection errors below.
        if isinstance(exc, SMTPException):
            return f"Email server error: {_error_text(exc)}"
        if isinstance(exc, ssl.SSLError):
            return f"Email server TLS failed: {_error_text(exc)}"
        if isinstance(exc, OSError):
            return f"Could not connect to the email server: {_error_text(exc)}"
        return f"Email server error: {_error_text(exc)}"

    def _from_response(self, exc: SMTPResponseException) -> str:
        self.code = exc.smtp_code
        self.error = _smtp_text(exc.smtp_error)
        detail = f"{self.code} {self.error}".strip()
        if isinstance(exc, SMTPSenderRefused):
            self.sender = exc.sender
            return f"Email server refused sender '{self.sender}': {detail}"
        return f"Email server {self._response_label(exc)}: {detail}"

    @staticmethod
    def _response_label(exc: SMTPResponseException) -> str:
        if isinstance(exc, SMTPAuthenticationError):
            return "authentication failed"
        if isinstance(exc, SMTPConnectError):
            return "refused the connection"
        if isinstance(exc, SMTPHeloError):
            return "rejected HELO"
        if isinstance(exc, SMTPDataError):
            return "rejected the message data"
        return "returned an error"

    def _from_recipients(self, exc: SMTPRecipientsRefused) -> str:
        self.recipients = {
            addr: (code, _smtp_text(msg))
            for addr, (code, msg) in exc.recipients.items()
        }
        if not self.recipients:
            return "Email server refused recipients"
        refused = []
        for addr, (code, msg) in self.recipients.items():
            status = f"{code} {msg}".strip()
            refused.append(f"{addr} ({status})")
        return f"Email server refused recipients: {', '.join(refused)}"
