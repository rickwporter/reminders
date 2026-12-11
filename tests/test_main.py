import os
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from smtplib import SMTPAuthenticationError
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.error import URLError

import pytest
from typer.testing import CliRunner

from reminders import Configuration
from reminders import Format
from reminders import Reminders
from reminders.main import app
from reminders.main import schedule_expression


MAX_WIDTH = 1000


@pytest.fixture
def terminal_width_env():
    env = {
        "TERMINAL_WIDTH": str(MAX_WIDTH),
    }
    with patch.dict(os.environ, env, clear=True):
         yield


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


class BytesResponse:
    def __init__(self, data: bytes):
        self._data = data

    def read(self) -> bytes:
        return self._data

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False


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
    assert "CONFIG-FILE      <str>  Configuration file [env var: REMINDERS_CONFIG] [required]" in send_help.stdout
    for flag in ('--spreadsheet', '--person', '--days', '--interactive', '-i'):
        assert flag in send_help.stdout

    show_help = CliRunner().invoke(app, ['show', '--help'])
    assert show_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [env var: REMINDERS_CONFIG] [required]" in show_help.stdout
    for flag in ('--spreadsheet', '--person', '--days'):
        assert flag in show_help.stdout
    assert "--interactive" not in show_help.stdout

    check_help = CliRunner().invoke(app, ['check', '--help'])
    assert check_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [env var: REMINDERS_CONFIG] [required]" in check_help.stdout
    assert "--spreadsheet" in check_help.stdout
    for flag in ('--person', '--days', '--interactive'):
        assert flag not in check_help.stdout


@pytest.mark.usefixtures("terminal_width_env")
def test_schedule_help():
    result = CliRunner().invoke(app, ['--help'])
    assert result.exit_code == 0
    assert (
        "Send action items on a schedule. "
        "Prompts once for the email password when it is not configured."
    ) in result.stdout

    schedule_help = CliRunner().invoke(app, ['schedule', '--help'])
    assert schedule_help.exit_code == 0
    assert "CONFIG-FILE      <str>  Configuration file [env var: REMINDERS_CONFIG] [required]" in schedule_help.stdout
    assert "SCHEDULE" not in schedule_help.stdout
    for flag in ('--when', '-w', '--spreadsheet', '--person', '--days', '--error-out', '--no-error-out'):
        assert flag in schedule_help.stdout
    assert "Overrides the scheduling section" in schedule_help.stdout
    assert "Exit when a scheduled send fails" in schedule_help.stdout
    assert "[default: 14]" in schedule_help.stdout
    assert "--interactive" not in schedule_help.stdout
    assert "-i" not in schedule_help.stdout

    for command in ('send', 'show', 'check'):
        other = CliRunner().invoke(app, [command, '--help'])
        assert other.exit_code == 0
        assert "--when" not in other.stdout
        assert "--error-out" not in other.stdout


def test_blank_expression_uses_component_fields():
    loaded = Configuration()
    loaded.expression = '   '
    loaded.period = 'daily'
    loaded.time_of_day = '09:00'
    assert schedule_expression(loaded, '  ') == '0 9 * * *'


def test_schedule_prompts_once_for_password():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 3:
            raise KeyboardInterrupt

    with (
        patch('reminders.main.time.sleep', side_effect=fake_sleep),
        patch('reminders.main.getpass', side_effect=['   ', 's3cret']) as mock_getpass,
        patch('reminders.reminders.SMTP') as mock_smtp,
    ):
        result, output = reminders_and_capture([
            'schedule',
            'example/config.ini',
            '-s',
            'example/bedrock.xlsx',
        ])
    assert result == 0
    assert mock_getpass.call_count == 2
    mock_getpass.assert_called_with('slate@slaterockandgravel.com email password:')
    instance = mock_smtp.return_value
    assert instance.login.call_count == 2
    assert instance.login.call_args_list == [
        (('slate@slaterockandgravel.com', 's3cret'),),
        (('slate@slaterockandgravel.com', 's3cret'),),
    ]
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_continues_after_send_exits():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 2:
            raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            result, output = reminders_and_capture([
                'schedule',
                config,
                '-s',
                'example/bedrock.xlsx',
                '-p',
                'Pebbles',
            ])
    assert result == 0
    assert len(sleeps) == 2
    assert 'No open user actions found' in output
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_continues_after_mail_failure():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 2:
            raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        # The example turns error_out on. This test is the case where it is left unset.
        Path(config).write_text(Path(config).read_text().replace('error_out = true\n', ''))
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.SMTP') as mock_smtp,
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            mock_smtp.return_value.login.side_effect = SMTPAuthenticationError(535, b'bad credentials')
            result, output = reminders_and_capture([
                'schedule',
                config,
                '--when',
                'hourly',
                '-s',
                'example/bedrock.xlsx',
                '-p',
                'fred',
                '-d',
                '30',
            ])
    assert result == 0
    assert len(sleeps) == 2
    mock_smtp.return_value.login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert 'FAILED: Email server authentication failed: 535 bad credentials' in output
    assert output.count('Next reminder send at') == 2
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_continues_after_failed_send():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 2:
            raise KeyboardInterrupt

    with (
        patch('reminders.main.time.sleep', side_effect=fake_sleep),
        patch('reminders.main.getpass', return_value='s3cret'),
    ):
        result, output = reminders_and_capture([
            'schedule',
            'resources/bad_users.ini',
            '--when',
            'hourly',
            '-s',
            'example/bedrock.xlsx',
        ])
    assert result == 0
    assert len(sleeps) == 2
    assert 'Invalid users:' in output
    assert 'FAILED: exit code 2' in output
    assert output.count('Next reminder send at') == 2
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_error_out_on_mail_failure():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 3:
            raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        Path(config).write_text(Path(config).read_text().replace('error_out = true', 'error_out = false'))
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.SMTP') as mock_smtp,
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            mock_smtp.return_value.login.side_effect = SMTPAuthenticationError(535, b'bad credentials')
            result, output = reminders_and_capture([
                'schedule',
                config,
                '--error-out',
                '--when',
                'hourly',
                '-s',
                'example/bedrock.xlsx',
                '-p',
                'fred',
                '-d',
                '30',
            ])
    assert result == 1
    assert len(sleeps) == 1
    mock_smtp.return_value.login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert 'FAILED: Email server authentication failed: 535 bad credentials' in output
    assert 'Stopped scheduled reminder sends' not in output


def test_schedule_error_out_from_config():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 3:
            raise KeyboardInterrupt

    text = Path('resources/bad_users.ini').read_text() + '\n[schedule]\nerror_out = true\n'
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(text)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.main.getpass', return_value='s3cret'),
        ):
            result, output = reminders_and_capture([
                'schedule',
                str(config_path),
                '--when',
                'hourly',
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 2
    assert len(sleeps) == 1
    assert 'Invalid users:' in output
    assert 'FAILED: exit code 2' in output
    assert 'Stopped scheduled reminder sends' not in output


def test_schedule_no_error_out_overrides_config():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 2:
            raise KeyboardInterrupt

    text = Path('resources/bad_users.ini').read_text() + '\n[schedule]\nerror_out = yes\n'
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(text)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.main.getpass', return_value='s3cret'),
        ):
            result, output = reminders_and_capture([
                'schedule',
                str(config_path),
                '--no-error-out',
                '--when',
                'hourly',
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 0
    assert len(sleeps) == 2
    assert 'FAILED: exit code 2' in output
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_rejects_invalid_schedule():
    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        with patch('reminders.main.time.sleep') as mock_sleep:
            result, output = reminders_and_capture([
                'schedule',
                config,
                '--when',
                'whenever',
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 8
    assert output.startswith("Invalid schedule 'whenever'.")
    mock_sleep.assert_not_called()


def test_schedule_missing_config():
    result, output = reminders_and_capture([
        'schedule',
        'resources/missing_config.ini',
    ])
    assert result == 4
    assert output == 'resources/missing_config.ini is not a file\n'


def test_schedule_missing_period():
    text = Path('example/config.ini').read_text().replace('period = daily\n', '').replace('time_of_day = 09:00\n', '')
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(text)
        with patch('reminders.main.time.sleep') as mock_sleep:
            result, output = reminders_and_capture([
                'schedule',
                str(config_path),
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 8
    assert output == (
        'Missing schedule: pass --when or set scheduling/expression '
        'or scheduling/period in the config file\n'
    )
    mock_sleep.assert_not_called()


def test_schedule_rejects_invalid_configured_period():
    text = Path('example/config.ini').read_text().replace('period = daily', 'period = whenever')
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(text)
        with patch('reminders.main.time.sleep') as mock_sleep:
            result, output = reminders_and_capture([
                'schedule',
                str(config_path),
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 8
    assert output == "Invalid scheduling/period 'whenever'. Use hourly, daily, weekly, or monthly.\n"
    mock_sleep.assert_not_called()


def test_schedule_expression_replaces_component_fields():
    def fake_sleep(_delay):
        raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        text = Path(config).read_text().replace(
            'period = daily\n',
            'expression = hourly\nperiod = whenever\n',
        )
        Path(config).write_text(text)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            result, output = reminders_and_capture([
                'schedule',
                config,
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 0
    assert '(0 * * * *)' in output
    assert '(0 9 * * *)' not in output
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_rejects_invalid_expression():
    text = Path('example/config.ini').read_text().replace(
        'period = daily\n',
        'expression = whenever\nperiod = daily\n',
    )
    with TemporaryDirectory() as directory:
        config_path = Path(directory) / 'config.ini'
        config_path.write_text(text)
        with patch('reminders.main.time.sleep') as mock_sleep:
            result, output = reminders_and_capture([
                'schedule',
                str(config_path),
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 8
    assert output.startswith("Invalid schedule 'whenever'.")
    mock_sleep.assert_not_called()


def test_schedule_builds_weekly_from_config():
    def fake_sleep(_delay):
        raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        text = Path(config).read_text()
        text = text.replace('period = daily\n', 'period = weekly\n')
        text = text.replace(
            'time_of_day = 09:00\n',
            'time_of_day = 09:30\ndays_of_week = monday, friday\n',
        )
        Path(config).write_text(text)
        with patch('reminders.main.time.sleep', side_effect=fake_sleep):
            result, output = reminders_and_capture([
                'schedule',
                config,
                '--when',
                '   ',
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 0
    assert '(30 9 * * 1,5)' in output
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_rejects_interactive():
    rejected = CliRunner().invoke(app, [
        'schedule',
        'example/config.ini',
        '--interactive',
    ])
    assert rejected.exit_code != 0
    assert 'No such option: --interactive' in rejected.stderr

    short = CliRunner().invoke(app, [
        'schedule',
        'example/config.ini',
        '-i',
    ])
    assert short.exit_code != 0
    assert 'No such option: -i' in short.stderr


def test_schedule_sends_on_schedule():
    sleeps = []

    def fake_sleep(_delay):
        sleeps.append(_delay)
        if len(sleeps) >= 2:
            raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        text = Path(config).read_text().replace(
            'period = daily\n',
            'expression = monday 09:30\nperiod = daily\n',
        )
        Path(config).write_text(text)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.SMTP') as mock_smtp,
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            result, output = reminders_and_capture([
                'schedule',
                config,
                '--when',
                'hourly',
                '-s',
                'example/bedrock.xlsx',
                '-p',
                'fred',
                '-d',
                '30',
            ])
    assert result == 0
    assert len(sleeps) == 2
    assert all(delay >= 0 for delay in sleeps)
    instance = mock_smtp.return_value
    instance.login.assert_called_once_with('slate@slaterockandgravel.com', 'abc123')
    assert instance.sendmail.call_count == 1
    assert output.count('Next reminder send at') == 2
    assert '(0 * * * *)' in output
    assert '(30 9 * * 1)' not in output
    assert '(0 9 * * *)' not in output
    assert (
        'Sending emails about items due in the next 30 days:\n'
        '    Fred Flintstone: 1\n'
    ) in output
    assert output.endswith('Stopped scheduled reminder sends\n')


def test_schedule_uses_configured_when():
    def fake_sleep(_delay):
        raise KeyboardInterrupt

    with TemporaryDirectory() as directory:
        config = write_example_config(directory)
        with (
            patch('reminders.main.time.sleep', side_effect=fake_sleep),
            patch('reminders.reminders.getpass', side_effect=AssertionError('prompted for password')),
        ):
            result, output = reminders_and_capture([
                'schedule',
                config,
                '-s',
                'example/bedrock.xlsx',
            ])
    assert result == 0
    assert '(0 9 * * *)' in output
    assert output.endswith('Stopped scheduled reminder sends\n')
