import runpy
import unittest

from contextlib import redirect_stderr
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Dict
from typing import List
from typing import Tuple
from unittest.mock import MagicMock
from unittest.mock import patch

from datetime import datetime
from reminders import AmbiguousUser
from reminders import Format
from reminders import MissingUser
from reminders import Reminders
from reminders import ROW_HEADER
from reminders import What
from reminders.reminders import main


class TestReminders(unittest.TestCase):
    def test_reminders_sheet_to_dict_errors(self):
        uut = Reminders()
        self.assertRaises(FileNotFoundError, lambda: uut.sheet_to_dict('foo', 'bar'))
        self.assertRaises(ValueError, lambda: uut.sheet_to_dict('example/bedrock.xlsx', 'bar'))

    def test_reminders_sheet_to_dict_example_action(self):
        uut = Reminders()
        items = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
        self.assertEqual(4, len(items))
        self.assertEqual([f'Actions:{row}' for row in range(1, 5)], [item.get(ROW_HEADER) for item in items])
        first = items[0]
        self.assertEqual('SG1', first.get('ID'))
        self.assertEqual('Fred', first.get('User'))
        self.assertEqual('Break big rocks into small ones', first.get('Action'))
        self.assertEqual('Open', first.get('Status'))
        self.assertEqual('Far in the future', first.get('Notes'))
        self.assertEqual('This column is NOT included in the example', first.get('Extra'))
        self.assertEqual('Actions:1', first.get('_row'))
        due = first.get('Due Date')
        self.assertTrue(isinstance(due, datetime))
        self.assertEqual(datetime(year=2030, month=3, day=24), due)

    def test_reminders_sheet_to_dict_example_user(self):
        uut = Reminders()
        items = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        self.assertEqual(4, len(items))
        self.assertEqual([f'Users:{row}' for row in range(1, 5)], [item.get(ROW_HEADER) for item in items])
        keys = set(['User', 'First', 'Email', 'Aliases', ROW_HEADER])
        first = items[0]
        self.assertEqual(keys, set(first.keys()))
        self.assertEqual('Fred Flintstone', first.get('User'))
        self.assertEqual('Fred', first.get('First'))
        self.assertEqual('fred@slaterockandgravel.com', first.get('Email'))
        self.assertEqual('FF', first.get('Aliases'))
        self.assertEqual('Users:1', first.get('_row'))

    def test_reminders_sheet_to_dict_empty(self):
        uut = Reminders()
        self.assertEqual([], uut.sheet_to_dict('resources/empty.xlsx', 'Headers'))
        self.assertEqual([], uut.sheet_to_dict('resources/empty.xlsx', 'Blank'))

    def test_reminders_find_user(self):
        uut = Reminders()
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        self.assertEqual(4, len(users))
        fred = users[0]  # Fred is the first row
        wilma = users[1]
        barney = users[2]
        betty = users[3]

        # find Fred
        self.assertEqual(fred, uut.find_user(users, 'Fred'))
        self.assertEqual(fred, uut.find_user(users, 'FF'))  # aliases
        self.assertEqual(fred, uut.find_user(users, 'ff'))  # aliases, lowercase
        self.assertEqual(fred, uut.find_user(users, 'FreD@slate'))  # email case insensitive
        self.assertEqual(fred, uut.find_user(users, 'Fred flint'))  # user case insensitive

        # find Wilma
        self.assertEqual(wilma, uut.find_user(users, 'Wilma F'))
        self.assertEqual(wilma, uut.find_user(users, 'wf'))  # aliases
        self.assertEqual(wilma, uut.find_user(users, 'wilma.Fl'))  # email case insensitive

        # find Barney
        self.assertEqual(barney, uut.find_user(users, 'Barney R'))
        self.assertEqual(barney, uut.find_user(users, 'BR'))  # aliases
        self.assertEqual(barney, uut.find_user(users, 'barney@'))  # email case insensitive

        # find Betty
        self.assertEqual(betty, uut.find_user(users, 'Betty R'))
        self.assertEqual(betty, uut.find_user(users, 'betty.rubble@'))  # email case insensitive

        # No such finding is NOT an error
        self.assertIsNone(uut.find_user(users, 'Bambam'))

        self.assertRaises(AmbiguousUser, lambda: uut.find_user(users, 'slate'))
        self.assertRaises(AmbiguousUser, lambda: uut.find_user(users, 'flintstone'))

    def findActions(self, correlated: List[Tuple], firstname: str) -> List[Dict]:
        for (user, userActions) in correlated:
            if user.get('First') == firstname:
                return userActions
        return []

    def test_reminders_correlate_example(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
        correlated = uut.correlate(users, actions)
        self.assertEqual(len(users), len(correlated))

        items = self.findActions(correlated, 'Fred')
        self.assertEqual(
            set(['Actions:1', 'Actions:2', 'Actions:3']),
            set([_.get(ROW_HEADER) for _ in items])
        )

        items = self.findActions(correlated, 'Barney')
        self.assertEqual(
            set(['Actions:2', 'Actions:4']),
            set([_.get(ROW_HEADER) for _ in items])
        )

        items = self.findActions(correlated, 'Betty')
        self.assertEqual(
            set(['Actions:4']),
            set([_.get(ROW_HEADER) for _ in items])
        )

        items = self.findActions(correlated, 'Wilma')
        self.assertEqual(
            set(['Actions:3']),
            set([_.get(ROW_HEADER) for _ in items])
        )

        # modify a user action to get a MissingUser exception
        actions[2].update({'User': 'Bam Bam'})
        self.assertRaises(MissingUser, lambda: uut.correlate(users, actions))

    def read_text(self, filename: str) -> str:
        with open(filename) as fp:
            return fp.read()

    def test_reminders_table(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')  # table creation needs the fields initialized
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')

        expected = self.read_text('resources/all_actions.html')
        self.assertEqual(expected, uut._create_table(actions, Format.HTML))
        expected = self.read_text('resources/all_actions.txt')
        self.assertEqual(expected, uut._create_table(actions, Format.TEXT))
        expected = self.read_text('resources/all_actions.json')
        self.assertEqual(expected, uut._create_table(actions, Format.JSON))
        expected = self.read_text('resources/all_actions.csv').replace('\n', '\r\n')
        self.assertEqual(expected, uut._create_table(actions, Format.CSV))

    def test_reminders_validate_users(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')

        self.assertEqual([], uut.validate_users(users))

        users[0].update({uut.config.hdr_email: ''})
        users[3].pop(uut.config.hdr_email, None)
        errors = uut.validate_users(users)
        self.assertEqual(2, len(errors))
        self.assertIn('Fred Flintstone (Users:1) error(s): missing email', errors)
        self.assertIn('Betty Rubble (Users:4) error(s): missing email', errors)

        # change template to catch everyone
        uut.config.msg_preamble = '{Foo}'
        uut.config.msg_close = '{Bar}'

        errors = uut.validate_users(users)
        self.assertEqual(4, len(errors))
        self.assertIn('Fred Flintstone (Users:1) error(s): missing email, missing email fields Bar/Foo', errors)
        self.assertIn('Wilma Flintstone (Users:2) error(s): missing email fields Bar/Foo', errors)
        self.assertIn('Barney Rubble (Users:3) error(s): missing email fields Bar/Foo', errors)
        self.assertIn('Betty Rubble (Users:4) error(s): missing email, missing email fields Bar/Foo', errors)

    def test_reminders_validate_actions(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')  # correlation needs the fields initialized
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')

        self.assertEqual([], uut.validate_actions(actions))

        actions[0].update({uut.config.hdr_user: ''})
        actions[3].pop(uut.config.hdr_user, None)
        actions[3].update({uut.config.hdr_due: None})
        errors = uut.validate_actions(actions)
        self.assertEqual(2, len(errors))
        self.assertIn('SG1 (Actions:1) error(s): missing assignment', errors)
        self.assertIn('Rubble1 (Actions:4) error(s): missing assignment, missing due date', errors)

        # change template to catch all actions
        uut.config.msg_table_headers = ['Sna', 'Foo']
        errors = uut.validate_actions(actions)
        self.assertEqual(4, len(errors))
        self.assertIn('SG1 (Actions:1) error(s): missing assignment, missing table fields Foo/Sna', errors)
        self.assertIn('SG2 (Actions:2) error(s): missing table fields Foo/Sna', errors)
        self.assertIn('FS1 (Actions:3) error(s): missing table fields Foo/Sna', errors)
        self.assertIn('Rubble1 (Actions:4) error(s): missing assignment, missing due date, missing table fields Foo/Sna', errors)  # noqa: E501

    def run_and_capture(self, uut: Reminders, args: List[str]) -> Tuple[int, str]:
        stdout = StringIO()
        with redirect_stdout(stdout):
            result = uut.run(args)
        return result, stdout.getvalue().replace("\r\n", "\n")

    @patch('smtplib.SMTP.sendmail')
    @patch('smtplib.SMTP.login')
    @patch('smtplib.SMTP.starttls')
    def test_reminders_run_example(self, mock_starttls, mock_login, mock_send):
        uut = Reminders()
        uut.config.mail_password = 'abc123'  # avoid prompting

        args = [
            '-c',
            'example/config.ini',
            # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
            '-s',
            'example/bedrock.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(0, result)
        self.assertEqual(1, mock_starttls.call_count)
        self.assertEqual(1, mock_login.call_count)
        mock_login.assert_called_once_with(uut.config.mail_from, uut.config.mail_password)
        self.assertEqual(3, mock_send.call_count)
        expected = (
            'Sending emails about items due in the next 14 days:\n'
            '    Barney Rubble: 2\n'
            '    Betty Rubble: 1\n'
            '    Fred Flintstone: 1\n'
        )
        self.assertEqual(expected, output)

    def test_reminders_run_empty_config(self):
        uut = Reminders()
        with TemporaryDirectory() as directory:
            config_path = Path(directory) / 'empty.ini'
            config_path.write_text('')
            result, output = self.run_and_capture(uut, ['-c', str(config_path)])
        self.assertEqual(5, result)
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
        self.assertEqual(expected, output)

    def test_reminders_run_no_config(self):
        uut = Reminders()
        stderr = StringIO()
        with redirect_stderr(stderr), self.assertRaises(SystemExit) as caught:
            uut.run(['-s', 'example/bedrock.xlsx'])
        self.assertEqual(2, caught.exception.code)
        self.assertIn('--config', stderr.getvalue())

    def test_reminders_run_no_spreadsheet(self):
        uut = Reminders()
        uut.config.mail_password = 'abc123'  # avoid prompting

        args = [
            '-c',
            'example/config.ini',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(1, result)
        self.assertEqual('bedrock.xlsx is not a file!\n', output)

    def test_reminders_run_spreadsheet_unset(self):
        uut = Reminders()
        config = (
            Path('example/config.ini').read_text().replace('spreadsheet = bedrock.xlsx\n', '')
        )
        with TemporaryDirectory() as directory:
            config_path = Path(directory) / 'config.ini'
            config_path.write_text(config)
            result, output = self.run_and_capture(uut, ['-c', str(config_path)])
        self.assertEqual(1, result)
        self.assertEqual(
            'Missing spreadsheet: pass --spreadsheet or set source/spreadsheet in the config file\n',
            output,
        )

    def test_reminders_run_missing_spreadsheet(self):
        uut = Reminders()
        uut.config.mail_password = 'abc123'  # avoid prompting

        args = [
            '-c',
            'example/config.ini',
            '-s',
            'example/missing.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(1, result)
        self.assertEqual('example/missing.xlsx is not a file!\n', output)

    @patch('smtplib.SMTP.sendmail')
    @patch('smtplib.SMTP.login')
    @patch('smtplib.SMTP.starttls')
    def test_reminders_run_person_filter(self, mock_starttls, mock_login, mock_send):
        uut = Reminders()
        uut.config.mail_password = 'abc123'  # avoid prompting

        args = [
            '-c',
            'example/config.ini',
            # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
            '-s',
            'example/bedrock.xlsx',
            '-p',
            'fred',
            '-d',
            '30',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(0, result)
        self.assertEqual(1, mock_starttls.call_count)
        self.assertEqual(1, mock_login.call_count)
        mock_login.assert_called_once_with(uut.config.mail_from, uut.config.mail_password)
        self.assertEqual(1, mock_send.call_count)
        expected = (
            'Sending emails about items due in the next 30 days:\n'
            '    Fred Flintstone: 1\n'
        )
        self.assertEqual(expected, output)

    def test_reminders_run_missing_person_filter(self):
        uut = Reminders()
        uut.config.mail_password = 'abc123'  # avoid prompting

        args = [
            '-c',
            'example/config.ini',
            # NOTE: must specify filename, since config.ini assumes it is in same directory as config.ini
            '-s',
            'example/bedrock.xlsx',
            '-p',
            'Pebbles',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(0, result)
        # NOTE: file name changes for Windows, so test snippets
        assert output.startswith("No open user actions found in")
        assert "bedrock.xlsx for Pebbles in the next 14 days" in output

    def test_reminders_run_missing_config(self):
        uut = Reminders()

        args = [
            '-c',
            'resources/missing_config.ini',
            '-s',
            'example/bedrock.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(4, result)
        self.assertEqual('resources/missing_config.ini is not a file\n', output)

    def test_reminders_run_missing_bad_users(self):
        uut = Reminders()

        args = [
            '-c',
            'resources/bad_users.ini',
            '-s',
            'example/bedrock.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(2, result)
        self.assertTrue(output.startswith('Invalid users:'))

    def test_reminders_run_missing_bad_actions(self):
        uut = Reminders()

        args = [
            '-c',
            'resources/bad_actions.ini',
            '-s',
            'example/bedrock.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(3, result)
        self.assertTrue(output.startswith('Invalid actions:'))

    def test_reminders_get_time(self):
        uut = Reminders()
        moment = datetime(2030, 3, 24, 15, 45)
        self.assertEqual(moment.date(), uut._get_time(moment))
        # A date is not a datetime, and non-dates have no deadline to sort on.
        self.assertIsNone(uut._get_time(moment.date()))
        self.assertIsNone(uut._get_time('2030-03-24'))

    def test_reminders_substitute(self):
        uut = Reminders()
        user = {'First': 'Fred'}
        # The field pattern does not cross newlines, matching the message templates.
        self.assertEqual('Fred\nin 9 days', uut.substitute('{First}\nin {days} days', user, 9))
        with self.assertRaises(ValueError) as caught:
            uut.substitute('Hello {Missing}', user, 9)
        self.assertEqual("Missing user field='Missing'", str(caught.exception))

    def test_reminders_send_email_cc(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
        user = users[0]
        server = MagicMock()

        uut.config.mail_cc = 'boss@example.com'
        uut.send_email_via_server(server, user, actions[:1], 14)
        sender, recipients, payload = server.sendmail.call_args.args
        self.assertEqual(uut.config.mail_from, sender)
        self.assertEqual([user.get('Email'), 'boss@example.com'], recipients)
        self.assertIn('Hi Fred', payload)
        self.assertIn('CC: boss@example.com', payload)
        self.assertIn('SG1', payload)

        server.sendmail.reset_mock()
        uut.config.mail_cc = ['a@example.com', 'b@example.com']
        uut.send_email_via_server(server, user, actions[:1], 14)
        sender, recipients, payload = server.sendmail.call_args.args
        self.assertEqual(uut.config.mail_from, sender)
        self.assertEqual([user.get('Email'), 'a@example.com', 'b@example.com'], recipients)
        self.assertIn('CC: a@example.com, b@example.com', payload)

    @patch('reminders.reminders.SMTP')
    @patch('reminders.reminders.getpass', return_value='s3cret')
    def test_reminders_get_email_server_prompts(self, mock_getpass, mock_smtp):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')
        self.assertIsNone(uut.config.mail_password)

        server = uut.get_email_server()

        mock_getpass.assert_called_once_with(f"{uut.config.mail_from} email password:")
        mock_smtp.assert_called_once_with(uut.config.mail_server, uut.config.mail_port)
        instance = mock_smtp.return_value
        instance.starttls.assert_called_once_with()
        instance.login.assert_called_once_with(uut.config.mail_from, 's3cret')
        self.assertIs(server, instance)

    def test_reminders_prompt_for_what(self):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
        user = users[0]
        stdout = StringIO()
        with (
            patch('builtins.input', side_effect=['show', 'nope', 'email']) as mock_input,
            redirect_stdout(stdout),
        ):
            what = uut.prompt_for_what(user, actions[:1])
        self.assertEqual(What.EMAIL, what)
        self.assertEqual(3, mock_input.call_count)
        output = stdout.getvalue()
        name = user.get(uut.config.hdr_user)
        self.assertIn(f"{name}: 1", output)
        self.assertEqual(1, output.count(f"  {What.SKIP} - skip sending email to this user"))
        self.assertIn(f"  {What.EMAIL} - send email to {user.get(uut.config.hdr_email)}", output)
        self.assertIn('SG1', output)

    @patch('reminders.reminders.Reminders.send_email_via_server')
    @patch('reminders.reminders.Reminders.get_email_server')
    @patch('reminders.reminders.Reminders.prompt_for_what', side_effect=[What.SKIP, What.EMAIL, What.EMAIL])
    def test_reminders_interactive_send_email(self, mock_prompt, mock_server, mock_send):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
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

        self.assertEqual(3, mock_prompt.call_count)
        mock_server.assert_called_once()
        self.assertEqual(
            [
                (server, users[1], actions[1:2], 10),
                (server, users[2], actions[2:3], 10),
            ],
            [call.args for call in mock_send.call_args_list],
        )
        server.quit.assert_called_once()
        self.assertIn('No more users', stdout.getvalue())

    @patch('reminders.reminders.Reminders.send_email_via_server')
    @patch('reminders.reminders.Reminders.get_email_server')
    @patch('reminders.reminders.Reminders.prompt_for_what', return_value=What.EXIT)
    def test_reminders_interactive_exit(self, mock_prompt, mock_server, mock_send):
        uut = Reminders()
        uut.config.parse_config('example/config.ini')
        users = uut.sheet_to_dict('example/bedrock.xlsx', 'Users')
        actions = uut.sheet_to_dict('example/bedrock.xlsx', 'Actions')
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
        self.assertIn('No more users', stdout.getvalue())

    @patch('reminders.reminders.SMTP')
    @patch('builtins.input', side_effect=['email', 'skip', 'exit'])
    def test_reminders_run_interactive(self, mock_input, mock_smtp):
        uut = Reminders()
        uut.config.mail_password = 'abc123'

        args = [
            '-i',
            '-c',
            'example/config.ini',
            '-s',
            'example/bedrock.xlsx',
        ]
        result, output = self.run_and_capture(uut, args)
        self.assertEqual(0, result)
        self.assertEqual(3, mock_input.call_count)
        instance = mock_smtp.return_value
        instance.login.assert_called_once_with(uut.config.mail_from, 'abc123')
        self.assertEqual(1, instance.sendmail.call_count)
        instance.quit.assert_called_once()
        self.assertIn('No more users', output)
        self.assertIn("Barney Rubble's action?", output)

    @patch('reminders.reminders.sys.exit')
    @patch('reminders.reminders.Reminders.run', return_value=0)
    def test_reminders_main(self, mock_run, mock_exit):
        with patch('reminders.reminders.sys.argv', ['reminders', '-s', 'example/bedrock.xlsx', '-d', '7']):
            main()
        mock_run.assert_called_once_with(['-s', 'example/bedrock.xlsx', '-d', '7'])
        mock_exit.assert_called_once_with(0)

    def test_reminders_module_main(self):
        argv = [
            'reminders',
            '-c',
            'resources/missing_config.ini',
            '-s',
            'example/bedrock.xlsx',
        ]
        with patch('sys.argv', argv), patch('sys.exit') as mock_exit, redirect_stdout(StringIO()):
            runpy.run_path('reminders/reminders.py', run_name='__main__')
        mock_exit.assert_called_once_with(4)
