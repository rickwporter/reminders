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
from ssl import SSLError

import pytest

from reminders import EmailServerException


@pytest.mark.parametrize(
    ('exc', 'message', 'code', 'error', 'sender', 'recipients'),
    [
        pytest.param(
            SMTPAuthenticationError(535, b'5.7.8 Username and Password not accepted'),
            'Email server authentication failed: 535 5.7.8 Username and Password not accepted',
            535,
            '5.7.8 Username and Password not accepted',
            None,
            None,
            id='authentication',
        ),
        pytest.param(
            SMTPAuthenticationError(535, None),
            'Email server authentication failed: 535',
            535,
            '',
            None,
            None,
            id='authentication-without-text',
        ),
        pytest.param(
            SMTPConnectError(421, b'Service not available'),
            'Email server refused the connection: 421 Service not available',
            421,
            'Service not available',
            None,
            None,
            id='connect',
        ),
        pytest.param(
            SMTPHeloError(501, b'  syntax error  '),
            'Email server rejected HELO: 501 syntax error',
            501,
            'syntax error',
            None,
            None,
            id='helo',
        ),
        pytest.param(
            SMTPDataError(554, b'bad\xffdata'),
            'Email server rejected the message data: 554 bad\ufffddata',
            554,
            'bad\ufffddata',
            None,
            None,
            id='data',
        ),
        pytest.param(
            SMTPResponseException(500, 'Line too long.'),
            'Email server returned an error: 500 Line too long.',
            500,
            'Line too long.',
            None,
            None,
            id='response',
        ),
        pytest.param(
            SMTPSenderRefused(550, b'mailbox unavailable', 'slate@example.com'),
            "Email server refused sender 'slate@example.com': 550 mailbox unavailable",
            550,
            'mailbox unavailable',
            'slate@example.com',
            None,
            id='sender',
        ),
        pytest.param(
            SMTPRecipientsRefused({
                'a@b.com': (550, b'no such user'),
                'c@d.com': (450, b'mailbox busy'),
            }),
            'Email server refused recipients: a@b.com (550 no such user), c@d.com (450 mailbox busy)',
            None,
            None,
            None,
            {
                'a@b.com': (550, 'no such user'),
                'c@d.com': (450, 'mailbox busy'),
            },
            id='recipients',
        ),
        pytest.param(
            SMTPRecipientsRefused({}),
            'Email server refused recipients',
            None,
            None,
            None,
            {},
            id='recipients-empty',
        ),
        pytest.param(
            SMTPServerDisconnected('Connection unexpectedly closed'),
            'Email server disconnected: Connection unexpectedly closed',
            None,
            None,
            None,
            None,
            id='disconnected',
        ),
        pytest.param(
            SMTPNotSupportedError('STARTTLS extension not supported by server.'),
            'Email server does not support this operation: STARTTLS extension not supported by server.',
            None,
            None,
            None,
            None,
            id='not-supported',
        ),
        pytest.param(
            SMTPException('No suitable authentication method found.'),
            'Email server error: No suitable authentication method found.',
            None,
            None,
            None,
            None,
            id='smtp',
        ),
        pytest.param(
            SSLError('certificate verify failed'),
            'Email server TLS failed: certificate verify failed',
            None,
            None,
            None,
            None,
            id='tls',
        ),
        pytest.param(
            SSLError(1, 'certificate verify failed'),
            'Email server TLS failed: certificate verify failed',
            None,
            None,
            None,
            None,
            id='tls-with-errno',
        ),
        pytest.param(
            ConnectionRefusedError(111, 'Connection refused'),
            'Could not connect to the email server: Connection refused',
            None,
            None,
            None,
            None,
            id='connection-refused',
        ),
        pytest.param(
            TimeoutError('timed out'),
            'Could not connect to the email server: timed out',
            None,
            None,
            None,
            None,
            id='timeout',
        ),
        pytest.param(
            TimeoutError(),
            'Could not connect to the email server: TimeoutError',
            None,
            None,
            None,
            None,
            id='timeout-empty',
        ),
        pytest.param(
            ValueError('boom'),
            'Email server error: boom',
            None,
            None,
            None,
            None,
            id='other',
        ),
        pytest.param(
            Exception(1),
            'Email server error: 1',
            None,
            None,
            None,
            None,
            id='non-text',
        ),
    ],
)
def test_email_server_exception(exc, message, code, error, sender, recipients):
    err = EmailServerException(exc)
    assert str(err) == message
    assert err.code == code
    assert err.error == error
    assert err.sender == sender
    assert err.recipients == recipients
