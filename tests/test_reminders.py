import os
from contextlib import redirect_stdout
from datetime import datetime
from io import BytesIO
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock
from unittest.mock import patch
from urllib.error import URLError

import pandas as pd
import pytest
from pandas import ExcelFile
from typer.testing import CliRunner

from reminders import AmbiguousUser
from reminders import Format
from reminders import MissingUser
from reminders import Reminders
from reminders import ROW_HEADER
from reminders import What
from reminders.reminders import app


MAX_WIDTH = 1000


@pytest.fixture
def terminal_width_env():
    env = {
        "TERMINAL_WIDTH": str(MAX_WIDTH),
    }
    with patch.dict(os.environ, env, clear=True):
         yield


def find_actions(correlated: list[tuple], firstname: str) -> list[dict]:
    for (user, user_actions) in correlated:
        if user.get('First') == firstname:
            return user_actions
    return []


def read_text(filename: str) -> str:
    with open(filename) as fp:
        return fp.read()


def write_example_config(directory: str, password: str = 'abc123') -> str:
    text = Path('example/config.ini').read_text().replace(
        'from = slate@slaterockandgravel.com\n',
        f'from = slate@slaterockandgravel.com\npassword = {password}\n',
    )
    config_path = Path(directory) / 'config.ini'
    config_path.write_text(text)
    return str(config_path)


@pytest.mark.usefixtures("terminal_width_env")
def reminders_and_capture(args: list[str]) -> tuple[int, str]:
    result = CliRunner().invoke(app, args)
    if result.exception is not None and not isinstance(result.exception, SystemExit):
        raise result.exception
    return result.exit_code, result.stdout


def test_reminders_sheet_to_dict_errors():
    uut = Reminders()
    assert uut.xls is None
    assert uut.open_xls('foo') == 'foo is not a file!'
    assert uut.xls is None
    assert uut.open_xls('example/bedrock.xlsx') is None
    with pytest.raises(ValueError):
        uut.sheet_to_dict('bar')


def test_reminders_sheet_to_dict_example_action():
    uut = Reminders()
    uut.open_xls('example/bedrock.xlsx')
    items = uut.sheet_to_dict('Actions')
    assert len(items) == 4
    assert [item.get(ROW_HEADER) for item in items] == [f'Actions:{row}' for row in range(1, 5)]
    first = items[0]
    assert first.get('ID') == 'SG1'
    assert first.get('User') == 'Fred'
    assert first.get('Action') == 'Break big rocks into small ones'
    assert first.get('Status') == 'Open'
    assert first.get('Notes') == 'Far in the future'
    assert first.get('Extra') == 'This column is NOT included in the example'
    assert first.get('_row') == 'Actions:1'
    due = first.get('Due Date')
    assert isinstance(due, datetime)
    assert due == datetime(year=2030, month=3, day=24)


def test_reminders_sheet_to_dict_example_user():
    uut = Reminders()
    uut.open_xls('example/bedrock.xlsx')
    items = uut.sheet_to_dict('Users')
    assert len(items) == 4
    assert [item.get(ROW_HEADER) for item in items] == [f'Users:{row}' for row in range(1, 5)]
    keys = set(['User', 'First', 'Email', 'Aliases', ROW_HEADER])
    first = items[0]
    assert set(first.keys()) == keys
    assert first.get('User') == 'Fred Flintstone'
    assert first.get('First') == 'Fred'
    assert first.get('Email') == 'fred@slaterockandgravel.com'
    assert first.get('Aliases') == 'FF'
    assert first.get('_row') == 'Users:1'


def test_reminders_sheet_to_dict_empty():
    uut = Reminders()
    uut.open_xls('resources/empty.xlsx')
    assert uut.sheet_to_dict('Headers') == []
    assert uut.sheet_to_dict('Blank') == []


def test_reminders_find_user():
    uut = Reminders()
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    assert len(users) == 4
    fred = users[0]  # Fred is the first row
    wilma = users[1]
    barney = users[2]
    betty = users[3]

    # find Fred
    assert uut.find_user(users, 'Fred') == fred
    assert uut.find_user(users, 'FF') == fred  # aliases
    assert uut.find_user(users, 'ff') == fred  # aliases, lowercase
    assert uut.find_user(users, 'FreD@slate') == fred  # email case insensitive
    assert uut.find_user(users, 'Fred flint') == fred  # user case insensitive

    # find Wilma
    assert uut.find_user(users, 'Wilma F') == wilma
    assert uut.find_user(users, 'wf') == wilma  # aliases
    assert uut.find_user(users, 'wilma.Fl') == wilma  # email case insensitive

    # find Barney
    assert uut.find_user(users, 'Barney R') == barney
    assert uut.find_user(users, 'BR') == barney  # aliases
    assert uut.find_user(users, 'barney@') == barney  # email case insensitive

    # find Betty
    assert uut.find_user(users, 'Betty R') == betty
    assert uut.find_user(users, 'betty.rubble@') == betty  # email case insensitive

    # No such finding is NOT an error
    assert uut.find_user(users, 'Bambam') is None

    with pytest.raises(AmbiguousUser):
        uut.find_user(users, 'slate')
    with pytest.raises(AmbiguousUser):
        uut.find_user(users, 'flintstone')


def test_reminders_correlate_example():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    actions = uut.sheet_to_dict('Actions')
    correlated = uut.correlate(users, actions)
    assert len(correlated) == len(users)

    items = find_actions(correlated, 'Fred')
    assert set([_.get(ROW_HEADER) for _ in items]) == set(['Actions:1', 'Actions:2', 'Actions:3'])

    items = find_actions(correlated, 'Barney')
    assert set([_.get(ROW_HEADER) for _ in items]) == set(['Actions:2', 'Actions:4'])

    items = find_actions(correlated, 'Betty')
    assert set([_.get(ROW_HEADER) for _ in items]) == set(['Actions:4'])

    items = find_actions(correlated, 'Wilma')
    assert set([_.get(ROW_HEADER) for _ in items]) == set(['Actions:3'])

    # modify a user action to get a MissingUser exception
    actions[2].update({'User': 'Bam Bam'})
    with pytest.raises(MissingUser):
        uut.correlate(users, actions)

def test_reminders_table():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')  # table creation needs the fields initialized
    uut.open_xls('example/bedrock.xlsx')
    actions = uut.sheet_to_dict('Actions')

    expected = read_text('resources/all_actions.html')
    assert uut._create_table(actions, Format.HTML) == expected
    expected = read_text('resources/all_actions.txt')
    assert uut._create_table(actions, Format.TEXT) == expected
    expected = read_text('resources/all_actions.json')
    assert uut._create_table(actions, Format.JSON) == expected
    expected = read_text('resources/all_actions.csv').replace('\n', '\r\n')
    assert uut._create_table(actions, Format.CSV) == expected


def test_reminders_validate_users():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')

    assert uut.validate_users(users) == []

    users[0].update({uut.config.hdr_email: ''})
    users[3].pop(uut.config.hdr_email, None)
    errors = uut.validate_users(users)
    assert len(errors) == 2
    assert 'Fred Flintstone (Users:1) error(s): missing email' in errors
    assert 'Betty Rubble (Users:4) error(s): missing email' in errors

    # change template to catch everyone
    uut.config.msg_preamble = '{Foo}'
    uut.config.msg_close = '{Bar}'

    errors = uut.validate_users(users)
    assert len(errors) == 4
    assert 'Fred Flintstone (Users:1) error(s): missing email, missing email fields Bar/Foo' in errors
    assert 'Wilma Flintstone (Users:2) error(s): missing email fields Bar/Foo' in errors
    assert 'Barney Rubble (Users:3) error(s): missing email fields Bar/Foo' in errors
    assert 'Betty Rubble (Users:4) error(s): missing email, missing email fields Bar/Foo' in errors


def test_reminders_validate_users_unique():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')

    users.append({
        ROW_HEADER: 'Users:5',
        'User': 'Fred Flintstone',
        'First': 'Freddie',
        'Email': 'freddie@example.com',
    })
    users[3].update({uut.config.hdr_email: '   '})
    errors = uut.validate_users(users)
    assert errors == [
        "fred flintstone duplicated on rows: Users:1, Users:5",
        'Betty Rubble (Users:4) error(s): missing email',
    ]

    # A shared alias is a duplicate even when the user names differ.
    users = uut.sheet_to_dict('Users')
    users[2].update({'Aliases': 'FF'})
    errors = uut.validate_users(users)
    assert errors == [
        "ff duplicated on rows: Users:1, Users:3",
    ]


def test_reminders_validate_actions():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
    uut.open_xls('example/bedrock.xlsx')
    actions = uut.sheet_to_dict('Actions')
    users = uut.sheet_to_dict('Users')

    assert uut.validate_actions(actions, users) == []

    numbered = dict(actions[1])
    numbered[uut.config.hdr_id] = 12
    assert uut.validate_actions([numbered], users) == []
    missing_id = dict(actions[0])
    missing_id[uut.config.hdr_id] = None
    assert uut.validate_actions([missing_id], users) == ['None (Actions:1) error(s): missing id']

    unknown = dict(actions[2])
    unknown[uut.config.hdr_user] = 'Bam Bam/slate'
    assert uut.validate_actions([unknown], users) == [
        "FS1 (Actions:3) error(s): ambiguous user: slate, no user(s) for: Bam Bam",
    ]

    actions[0].update({uut.config.hdr_user: ''})
    actions[3].pop(uut.config.hdr_user, None)
    actions[3].update({uut.config.hdr_due: None})
    errors = uut.validate_actions(actions, users)
    assert len(errors) == 2
    assert 'SG1 (Actions:1) error(s): missing assignment' in errors
    assert 'Rubble1 (Actions:4) error(s): missing assignment, missing due date' in errors

    # change template to catch all actions
    uut.config.msg_table_headers = ['Sna', 'Foo']
    errors = uut.validate_actions(actions, users)
    assert len(errors) == 4
    assert 'SG1 (Actions:1) error(s): missing assignment, missing table fields Foo/Sna' in errors
    assert 'SG2 (Actions:2) error(s): missing table fields Foo/Sna' in errors
    assert 'FS1 (Actions:3) error(s): missing table fields Foo/Sna' in errors
    assert 'Rubble1 (Actions:4) error(s): missing assignment, missing due date, missing table fields Foo/Sna' in errors  # noqa: E501


@patch('smtplib.SMTP.sendmail')
@patch('smtplib.SMTP.login')
@patch('smtplib.SMTP.starttls')
def test_reminders_run_example(mock_starttls, mock_login, mock_send):
    # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
    with TemporaryDirectory() as directory:
        result, output = reminders_and_capture([
            'send',
            write_example_config(directory),
            '-s',
            'example/bedrock.xlsx',
        ])
    assert result == 0
    assert mock_starttls.call_count == 1
    assert mock_login.call_count == 1
    mock_login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert mock_send.call_count == 3
    expected = (
        'Sending emails about items due in the next 14 days:\n'
        '    Barney Rubble: 2\n'
        '    Betty Rubble: 1\n'
        '    Fred Flintstone: 1\n'
    )
    assert output == expected


def test_reminders_run_empty_config():
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'empty.ini'
        config_path.write_text('')
        result, output = reminders_and_capture(['send', str(config_path)])
    assert result == 5
    expected = (
        'Configuration errors:\n'
        '\tMissing spreadsheet tab name for actions\n'
        '\tMissing spreadsheet tab name for users\n'
        '\tMissing user/action user-id field\n'
        '\tMissing user email field\n'
        '\tMissing action identifier field\n'
        '\tMissing action due date field\n'
        '\tMissing action status field\n'
        '\tMissing mail server or port\n'
        '\tMissing mail from address\n'
        '\tMissing mail subject\n'
        '\tMissing message table headers\n'
    )
    assert output == expected


@pytest.mark.usefixtures("terminal_width_env")
def test_reminders_run_no_config():
    result = CliRunner().invoke(app, ['send', '-s', 'example/bedrock.xlsx'])
    assert result.exit_code == 2
    assert "Missing argument 'CONFIG-FILE'" in result.stderr


def test_reminders_run_no_spreadsheet():
    result, output = reminders_and_capture(['send', 'example/config.ini'])
    assert result == 1
    assert output == 'bedrock.xlsx is not a file!\n'


def test_reminders_run_spreadsheet_unset():
    config = (
        Path('example/config.ini').read_text().replace('spreadsheet = bedrock.xlsx\n', '')
    )
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(config)
        result, output = reminders_and_capture(['send', str(config_path)])
    assert result == 1
    assert output == (
        'Missing spreadsheet: pass --spreadsheet or set source/spreadsheet in the config file\n'
    )


def test_reminders_run_missing_spreadsheet():
    result, output = reminders_and_capture([
        'send',
        'example/config.ini',
        '-s',
        'example/missing.xlsx',
    ])
    assert result == 1
    assert output == 'example/missing.xlsx is not a file!\n'


class BytesResponse:
    def __init__(self, data: bytes):
        self._data = data

    def read(self) -> bytes:
        return self._data

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False


def test_is_spreadsheet_url():
    assert Reminders.is_spreadsheet_url('https://example.com/files/bedrock.xlsx')
    assert Reminders.is_spreadsheet_url('  HTTP://example.com/bedrock.xlsx  ')
    assert not Reminders.is_spreadsheet_url('example/bedrock.xlsx')
    assert not Reminders.is_spreadsheet_url('file:///tmp/bedrock.xlsx')
    assert not Reminders.is_spreadsheet_url('https://')


def test_open_xls_spreadsheet_url():
    url = 'https://example.com/files/bedrock.xlsx'
    data = Path('example/bedrock.xlsx').read_bytes()
    uut = Reminders()
    with (
        patch('reminders.reminders.urlopen', return_value=BytesResponse(data)),
        patch('reminders.reminders.ExcelFile', wraps=ExcelFile) as mock_excel,
    ):
        error = uut.open_xls(url)
    assert error is None
    buffer = mock_excel.call_args.args[0]
    assert isinstance(buffer, BytesIO)
    assert buffer.getvalue() == data
    assert len(uut.sheet_to_dict('Actions')) == 4


def test_open_xls_spreadsheet_url_returns_error():
    url = 'https://example.com/missing.xlsx'
    uut = Reminders()
    with (
        patch('reminders.reminders.urlopen', side_effect=URLError('offline')),
        redirect_stdout(StringIO()) as stdout,
    ):
        error = uut.open_xls(url)
    assert uut.xls is None
    assert stdout.getvalue() == ''
    assert error == f'Could not download spreadsheet {url}: <urlopen error offline>'


def test_reminders_check_spreadsheet_url():
    url = 'https://example.com/files/bedrock.xlsx'
    with patch(
        'reminders.reminders.urlopen',
        return_value=BytesResponse(Path('example/bedrock.xlsx').read_bytes()),
    ) as mock_urlopen:
        result, output = reminders_and_capture([
            'check',
            'example/config.ini',
            '-s',
            url,
        ])
    assert result == 0
    assert output == 'Checked 4 action items\n'
    mock_urlopen.assert_called_once_with(url)


def test_reminders_check_spreadsheet_url_without_suffix():
    url = 'https://example.com/spreadsheets/d/abc/export?format=xlsx'
    with patch(
        'reminders.reminders.urlopen',
        return_value=BytesResponse(Path('example/bedrock.xlsx').read_bytes()),
    ) as mock_urlopen:
        result, output = reminders_and_capture([
            'check',
            'example/config.ini',
            '-s',
            url,
        ])
    assert result == 0
    assert output == 'Checked 4 action items\n'
    mock_urlopen.assert_called_once_with(url)


def test_reminders_check_spreadsheet_url_in_config():
    url = 'http://example.com/bedrock.xlsx'
    config = Path('example/config.ini').read_text().replace(
        'spreadsheet = bedrock.xlsx\n',
        f'spreadsheet = {url}\n',
    )
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(config)
        with patch(
            'reminders.reminders.urlopen',
            return_value=BytesResponse(Path('example/bedrock.xlsx').read_bytes()),
        ) as mock_urlopen:
            result, output = reminders_and_capture(['check', str(config_path)])
    assert result == 0
    assert output == 'Checked 4 action items\n'
    mock_urlopen.assert_called_once_with(url)


def test_reminders_show_spreadsheet_url_missing_person():
    url = 'https://example.com/files/bedrock.xlsx'
    with patch(
        'reminders.reminders.urlopen',
        return_value=BytesResponse(Path('example/bedrock.xlsx').read_bytes()),
    ):
        result, output = reminders_and_capture([
            'show',
            'example/config.ini',
            '-s',
            url,
            '-p',
            'Pebbles',
        ])
    assert result == 0
    assert output.startswith('No open user actions found in')
    assert f'{url} for Pebbles in the next 14 days' in output


def test_reminders_spreadsheet_url_download_fails():
    url = 'https://example.com/missing.xlsx'
    with patch('reminders.reminders.urlopen', side_effect=URLError('offline')):
        result, output = reminders_and_capture([
            'check',
            'example/config.ini',
            '-s',
            url,
        ])
    assert result == 1
    assert output == f'Could not download spreadsheet {url}: <urlopen error offline>\n'


def test_reminders_spreadsheet_url_empty_response():
    url = 'https://example.com/empty.xlsx'
    with patch('reminders.reminders.urlopen', return_value=BytesResponse(b'')):
        result, output = reminders_and_capture([
            'send',
            'example/config.ini',
            '-s',
            url,
        ])
    assert result == 1
    assert output == f'Could not download spreadsheet {url}: empty response\n'


@patch('smtplib.SMTP.sendmail')
@patch('smtplib.SMTP.login')
@patch('smtplib.SMTP.starttls')
def test_reminders_run_person_filter(mock_starttls, mock_login, mock_send):
    # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
    with TemporaryDirectory() as directory:
        result, output = reminders_and_capture([
            'send',
            write_example_config(directory),
            '-s',
            'example/bedrock.xlsx',
            '-p',
            'fred',
            '-d',
            '30',
        ])
    assert result == 0
    assert mock_starttls.call_count == 1
    assert mock_login.call_count == 1
    mock_login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert mock_send.call_count == 1
    expected = (
        'Sending emails about items due in the next 30 days:\n'
        '    Fred Flintstone: 1\n'
    )
    assert output == expected


def test_reminders_run_missing_person_filter():
    # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
    result, output = reminders_and_capture([
        'send',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
        '-p',
        'Pebbles',
    ])
    assert result == 0
    # NOTE: file name changes for Windows, so test snippets
    assert output.startswith("No open user actions found in")
    assert "bedrock.xlsx for Pebbles in the next 14 days" in output


def test_reminders_run_missing_config():
    result, output = reminders_and_capture([
        'send',
        'resources/missing_config.ini',
        '-s',
        'example/bedrock.xlsx',
    ])
    assert result == 4
    assert output == 'resources/missing_config.ini is not a file\n'


def test_reminders_run_missing_bad_users():
    result, output = reminders_and_capture([
        'send',
        'resources/bad_users.ini',
        '-s',
        'example/bedrock.xlsx',
    ])
    assert result == 2
    assert output.startswith('Invalid users:')


def test_reminders_run_missing_bad_actions():
    result, output = reminders_and_capture([
        'send',
        'resources/bad_actions.ini',
        '-s',
        'example/bedrock.xlsx',
    ])
    assert result == 3
    assert output.startswith('Invalid actions:')


def test_reminders_valid_id_and_date():
    uut = Reminders()
    assert uut.valid_id('SG1') is True
    assert uut.valid_id(12) is True
    assert uut.valid_id(12.0) is True
    assert uut.valid_id('  ') is False
    assert uut.valid_id(None) is False
    assert uut.valid_id(True) is False
    assert uut.valid_id(object()) is False
    assert uut.valid_id(float('nan')) is False
    moment = datetime(2030, 3, 24)
    assert uut.valid_id(moment) is False


def test_reminders_valid_date():
    uut = Reminders()
    moment = datetime(2030, 3, 24)
    assert uut.valid_date(moment) is True
    assert uut.valid_date(moment.date()) is True
    assert uut.valid_date(None) is False
    assert uut.valid_date(pd.NaT) is False


def test_reminders_assignee_names():
    uut = Reminders()
    assert uut.assignee_names('Fred/fred/ /Barney') == ['Fred', 'Barney']
    assert uut.assignee_names(None) == []


def test_reminders_get_time():
    uut = Reminders()
    moment = datetime(2030, 3, 24, 15, 45)
    assert uut._get_time(moment) == moment.date()
    # A date is not a datetime, and non-dates have no deadline to sort on.
    assert uut._get_time(moment.date()) is None
    assert uut._get_time('2030-03-24') is None


def test_reminders_substitute():
    uut = Reminders()
    user = {'First': 'Fred'}
    # The field pattern does not cross newlines, matching the message templates.
    assert uut.substitute('{First}\nin {days} days', user, 9) == 'Fred\nin 9 days'
    with pytest.raises(ValueError, match="Missing user field='Missing'"):
        uut.substitute('Hello {Missing}', user, 9)


def test_reminders_send_email_cc():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    actions = uut.sheet_to_dict('Actions')
    user = users[0]
    server = MagicMock()

    uut.config.mail_cc = 'boss@example.com'
    uut.send_email_via_server(server, user, actions[:1], 14)
    sender, recipients, payload = server.sendmail.call_args.args
    assert sender == uut.config.mail_from
    assert recipients == [user.get('Email'), 'boss@example.com']
    assert 'Hi Fred' in payload
    assert 'CC: boss@example.com' in payload
    assert 'SG1' in payload

    server.sendmail.reset_mock()
    uut.config.mail_cc = ['a@example.com', 'b@example.com']
    uut.send_email_via_server(server, user, actions[:1], 14)
    sender, recipients, payload = server.sendmail.call_args.args
    assert sender == uut.config.mail_from
    assert recipients == [user.get('Email'), 'a@example.com', 'b@example.com']
    assert 'CC: a@example.com, b@example.com' in payload


@patch('reminders.reminders.SMTP')
@patch('reminders.reminders.getpass', return_value='s3cret')
def test_reminders_get_email_server_prompts(mock_getpass, mock_smtp):
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    assert uut.config.mail_password is None

    server = uut.get_email_server()

    mock_getpass.assert_called_once_with(f"{uut.config.mail_from} email password:")
    mock_smtp.assert_called_once_with(uut.config.mail_server, uut.config.mail_port)
    instance = mock_smtp.return_value
    instance.starttls.assert_called_once_with()
    instance.login.assert_called_once_with(uut.config.mail_from, 's3cret')
    assert server is instance


def test_reminders_prompt_for_what():
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    actions = uut.sheet_to_dict('Actions')
    user = users[0]
    stdout = StringIO()
    with (
        patch('builtins.input', side_effect=['show', 'nope', 'email']) as mock_input,
        redirect_stdout(stdout),
    ):
        what = uut.prompt_for_what(user, actions[:1])
    assert what == What.EMAIL.value
    assert mock_input.call_count == 3
    output = stdout.getvalue()
    name = user.get(uut.config.hdr_user)
    assert f"{name}: 1" in output
    assert output.count("  skip - skip sending email to this user") == 1
    assert f"  email - send email to {user.get(uut.config.hdr_email)}" in output
    assert 'SG1' in output


@patch('reminders.reminders.Reminders.send_email_via_server')
@patch('reminders.reminders.Reminders.get_email_server')
@patch('reminders.reminders.Reminders.prompt_for_what', side_effect=[What.SKIP, What.EMAIL, What.EMAIL])
def test_reminders_interactive_send_email(mock_prompt, mock_server, mock_send):
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    actions = uut.sheet_to_dict('Actions')
    user_actions = [
        (users[0], actions[:1]),
        (users[1], actions[1:2]),
        (users[2], actions[2:3]),
    ]
    server = MagicMock()
    mock_server.return_value = server
    stdout = StringIO()
    with redirect_stdout(stdout):
        uut.interactive_send_email(user_actions, 10)

    assert mock_prompt.call_count == 3
    mock_server.assert_called_once()
    assert [call.args for call in mock_send.call_args_list] == [
        (server, users[1], actions[1:2], 10),
        (server, users[2], actions[2:3], 10),
    ]
    server.quit.assert_called_once()
    assert 'No more users' in stdout.getvalue()


@patch('reminders.reminders.Reminders.send_email_via_server')
@patch('reminders.reminders.Reminders.get_email_server')
@patch('reminders.reminders.Reminders.prompt_for_what', return_value=What.EXIT)
def test_reminders_interactive_exit(mock_prompt, mock_server, mock_send):
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    users = uut.sheet_to_dict('Users')
    actions = uut.sheet_to_dict('Actions')
    user_actions = [
        (users[0], actions[:1]),
        (users[1], actions[1:2]),
    ]
    stdout = StringIO()
    with redirect_stdout(stdout):
        uut.interactive_send_email(user_actions, 10)

    mock_prompt.assert_called_once()
    mock_server.assert_not_called()
    mock_send.assert_not_called()
    assert 'No more users' in stdout.getvalue()


@patch('reminders.reminders.SMTP')
@patch('builtins.input', side_effect=['email', 'skip', 'exit'])
def test_reminders_run_interactive(mock_input, mock_smtp):
    with TemporaryDirectory() as directory:
        result, output = reminders_and_capture([
            'send',
            write_example_config(directory),
            '-s',
            'example/bedrock.xlsx',
            '-i',
        ])
    assert result == 0
    assert mock_input.call_count == 3
    instance = mock_smtp.return_value
    instance.login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert instance.sendmail.call_count == 1
    instance.quit.assert_called_once()
    assert 'No more users' in output
    assert "Barney Rubble's action?" in output


def test_main_success():
    stdout = StringIO()
    argv = [
        'reminders',
        'send',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
        '-p',
        'Pebbles',
    ]
    with (
        patch('sys.argv', argv),
        redirect_stdout(stdout),
        pytest.raises(SystemExit) as caught,
    ):
        app()
    assert caught.value.code == 0
    output = stdout.getvalue().replace("\r\n", "\n")
    assert output.startswith("No open user actions found in")
    assert "bedrock.xlsx for Pebbles in the next 14 days" in output


def test_main_failure():
    stdout = StringIO()
    argv = [
        'reminders',
        'send',
        'resources/missing_config.ini',
        '-s',
        'example/bedrock.xlsx',
    ]
    with (
        patch('sys.argv', argv),
        redirect_stdout(stdout),
        pytest.raises(SystemExit) as caught,
    ):
        app()
    assert caught.value.code == 4
    assert stdout.getvalue().replace("\r\n", "\n") == 'resources/missing_config.ini is not a file\n'


def test_reminders_check_example():
    result, output = reminders_and_capture([
        'check',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
    ])
    assert result == 0
    assert output == 'Checked 4 action items\n'


def test_reminders_check_empty_config():
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'empty.ini'
        config_path.write_text('')
        result, output = reminders_and_capture(['check', str(config_path)])
    assert result == 5
    assert output.startswith('Configuration errors:\n')
    assert '\tMissing action identifier field\n' in output


def test_reminders_check_bad_items():
    result, output = reminders_and_capture([
        'check',
        'example/config.ini',
        '-s',
        'resources/bad_items.xlsx',
    ])
    assert result == 6
    assert output == (
        'Invalid users:\n'
        '\tBetty Rubble (Users:4) error(s): missing email\n'
        'Invalid actions:\n'
        '\tnan (Actions:1) error(s): missing id, ambiguous user: slate, missing due date\n'
        '\tSG2 (Actions:2) error(s): missing assignment\n'
        '\tFS1 (Actions:3) error(s): no user(s) for: Bam Bam\n'
    )


def test_reminders_check_only_users_or_actions():
    text = Path('example/config.ini').read_text()
    with TemporaryDirectory() as directory:
        users_config = Path(directory) / 'users.ini'
        users_config.write_text(text.replace('tab_actions = Actions', 'tab_actions = ValidActions'))
        result, output = reminders_and_capture([
            'check',
            str(users_config),
            '-s',
            'resources/bad_items.xlsx',
        ])
        assert result == 6
        assert output == (
            'Invalid users:\n'
            '\tBetty Rubble (Users:4) error(s): missing email\n'
        )

        actions_config = Path(directory) / 'actions.ini'
        actions_config.write_text(text.replace('tab_users = Users', 'tab_users = ValidUsers'))
        result, output = reminders_and_capture([
            'check',
            str(actions_config),
            '-s',
            'resources/bad_items.xlsx',
        ])
    assert result == 6
    assert output == (
        'Invalid actions:\n'
        '\tnan (Actions:1) error(s): missing id, ambiguous user: slate, missing due date\n'
        '\tSG2 (Actions:2) error(s): missing assignment\n'
        '\tFS1 (Actions:3) error(s): no user(s) for: Bam Bam\n'
    )


def test_reminders_show_due_actions():
    result, output = reminders_and_capture([
        'show',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
    ])
    assert result == 0
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    actions = uut.sheet_to_dict('Actions')
    by_id = {item.get('ID'): item for item in actions}
    # Overdue open items, in due-date order. SG1 is still open but not due yet,
    # and FS1 is closed.
    due = [by_id['Rubble1'], by_id['SG2']]
    assert output == f"{uut._create_table(due, Format.TEXT)}\n"


def test_reminders_show_person_filter():
    result, output = reminders_and_capture([
        'show',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
        '-p',
        'fred',
        '-d',
        '30',
    ])
    assert result == 0
    uut = Reminders()
    uut.config.parse_config('example/config.ini')
    uut.open_xls('example/bedrock.xlsx')
    actions = uut.sheet_to_dict('Actions')
    fred_due = [item for item in actions if item.get('ID') == 'SG2']
    assert output == f"{uut._create_table(fred_due, Format.TEXT)}\n"


def test_reminders_show_missing_person():
    result, output = reminders_and_capture([
        'show',
        'example/config.ini',
        '-s',
        'example/bedrock.xlsx',
        '-p',
        'Pebbles',
    ])
    assert result == 0
    assert output.startswith("No open user actions found in")
    assert "bedrock.xlsx for Pebbles in the next 14 days" in output


@pytest.mark.usefixtures("terminal_width_env")
def test_cli_help():
    result = CliRunner().invoke(app, ['--help'])
    assert result.exit_code == 0
    assert "send" in result.stdout
    assert "show" in result.stdout
    assert "check" in result.stdout
    assert "Show action items that are due." in result.stdout
    assert "Check configuration and action item data." in result.stdout

    send_help = CliRunner().invoke(app, ['send', '--help'])
    assert send_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [required]" in send_help.stdout
    for flag in ('--spreadsheet', '--person', '--days', '--interactive', '-i'):
        assert flag in send_help.stdout

    show_help = CliRunner().invoke(app, ['show', '--help'])
    assert show_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [required]" in show_help.stdout
    for flag in ('--spreadsheet', '--person', '--days'):
        assert flag in show_help.stdout
    assert "--interactive" not in show_help.stdout

    check_help = CliRunner().invoke(app, ['check', '--help'])
    assert check_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [required]" in check_help.stdout
    assert "--spreadsheet" in check_help.stdout
    for flag in ('--person', '--days', '--interactive'):
        assert flag not in check_help.stdout
