import pytest

from reminders import CSECT_EMAIL
from reminders import CSECT_MSG
from reminders import CSECT_SCHEDULE
from reminders import Configuration
from reminders import SafeConfigParser


def test_config_parser_empty():
    uut = SafeConfigParser()
    uut.read_string("")
    assert uut.get("foo", "bar") == ''


def test_config_parser_basic():
    uut = SafeConfigParser()
    uut.read_string("[sna]\nfoo = bar")
    assert uut.get('sna', 'foo') == 'bar'
    assert uut.get('sna', 'bar') == ''  # section exists
    assert uut.get('blah', 'bar') == ''  # section does NOT exists


def test_config_parser_hash():
    uut = SafeConfigParser()
    uut.read_string("[sna]\nfoo = #bar")

    # we get back the hash value
    assert uut.get('sna', 'foo') == '#bar'


def test_config_example():
    uut = Configuration()
    uut.parse_config('example/config.ini')
    assert uut.spreadsheet == 'bedrock.xlsx'
    assert uut.tab_user == 'Users'
    assert uut.tab_action == 'Actions'
    assert uut.hdr_user == 'User'
    assert uut.hdr_email == 'Email'
    assert uut.hdr_id == 'ID'
    assert uut.hdr_due == 'Due Date'
    assert uut.hdr_status == 'Status'

    assert uut.mail_server == 'smtp.office365.com'
    assert uut.mail_port == '587'
    assert uut.mail_password is None
    assert uut.mail_from == 'slate@slaterockandgravel.com'
    assert uut.mail_subject == 'Do It! Now!!!'
    assert uut.mail_cc is None

    assert 'The following actions assigned to you' in uut.msg_preamble
    assert uut.msg_close == '<p/><p>Thank you,</p><p>Mr. Slate<br/>Slate Rock and Gravel</p>'
    assert uut.msg_table_headers == ['ID', 'Action', 'User', 'Due Date', 'Notes']
    assert uut.msg_table_align == {'Action': 'l', 'Notes': 'l'}
    assert uut.expression is None
    assert uut.period == 'daily'
    assert uut.time_of_day == '09:00'
    assert uut.days_of_week is None
    assert uut.days_of_month is None

    assert uut.check_config() == []


def test_config_empty():
    uut = Configuration()
    errors = uut.check_config()
    assert 'Missing spreadsheet tab name for actions' in errors
    assert 'Missing spreadsheet tab name for users' in errors
    assert 'Missing user/action user-id field' in errors
    assert 'Missing user email field' in errors
    assert 'Missing action identifier field' in errors
    assert 'Missing action due date field' in errors
    assert 'Missing action status field' in errors
    assert 'Missing mail server or port' in errors
    assert 'Missing mail from address' in errors
    assert 'Missing mail subject' in errors
    assert 'Missing message table headers' in errors


def test_config_cc():
    uut = Configuration()

    # start with a baseline config
    config = SafeConfigParser()
    config.read('example/config.ini')

    config.remove_option(CSECT_EMAIL, 'cc')
    uut.update_config(config)
    assert uut.mail_cc is None

    config.set(CSECT_EMAIL, 'cc', '')
    uut.update_config(config)
    assert uut.mail_cc is None

    config.set(CSECT_EMAIL, 'cc', ',   ,    ,')
    uut.update_config(config)
    assert uut.mail_cc is None

    mail1 = "fred@flintstone.com"
    mail2 = "barney@rubble.com"
    config.set(CSECT_EMAIL, 'cc', f"{mail1},   ,  {mail2}  ,")
    uut.update_config(config)
    assert uut.mail_cc == [mail1, mail2]


def test_config_table_headers():
    uut = Configuration()

    # start with a baseline config
    config = SafeConfigParser()
    config.read('example/config.ini')

    config.remove_option(CSECT_MSG, 'columns')
    uut.update_config(config)
    assert uut.msg_table_headers is None

    config.set(CSECT_MSG, 'columns', '')
    uut.update_config(config)
    assert uut.msg_table_headers is None

    config.set(CSECT_MSG, 'columns', ',   ,    ,')
    uut.update_config(config)
    assert uut.msg_table_headers is None

    hdr1 = "User"
    hdr2 = "Due Date"
    config.set(CSECT_MSG, 'columns', f"  , {hdr1},   ,  {hdr2}  ,")
    uut.update_config(config)
    assert uut.msg_table_headers == [hdr1, hdr2]


def test_config_table_align():
    uut = Configuration()

    # start with a baseline config
    config = SafeConfigParser()
    config.read('example/config.ini')

    config.remove_option(CSECT_MSG, 'align')
    uut.update_config(config)
    assert uut.msg_table_align is None

    config.set(CSECT_MSG, 'align', '')
    uut.update_config(config)
    assert uut.msg_table_align is None

    config.set(CSECT_MSG, 'align', ',   ,    ,')
    uut.update_config(config)
    assert uut.msg_table_align is None

    hdr1 = "User"
    hdr2 = "Due Date"
    config.set(CSECT_MSG, 'align', f"  , {hdr1},   ,  {hdr2}: l  ,")
    with pytest.raises(ValueError):
        uut.update_config(config)

    config.set(CSECT_MSG, 'align', f"  , {hdr1}: r,   ,  {hdr2}: l  ,")
    uut.update_config(config)
    assert uut.msg_table_align == {hdr1: 'r', hdr2: 'l'}


def test_config_schedule():
    uut = Configuration()
    config = SafeConfigParser()
    config.read_string('[source]\nspreadsheet = bedrock.xlsx\n')
    uut.update_config(config)
    assert uut.expression is None
    assert uut.period is None
    assert uut.days_of_week is None
    assert uut.time_of_day is None
    assert uut.days_of_month is None
    assert uut.error_out is None

    config.read('example/config.ini')
    uut.update_config(config)
    assert uut.expression is None
    assert uut.period == 'daily'
    assert uut.time_of_day == '09:00'
    assert uut.days_of_week is None
    assert uut.days_of_month is None
    assert uut.error_out is True

    config.remove_option(CSECT_SCHEDULE, 'period')
    uut.update_config(config)
    assert uut.period == 'daily'

    config.set(CSECT_SCHEDULE, 'period', '')
    uut.update_config(config)
    assert uut.period == 'daily'

    config.set(CSECT_SCHEDULE, 'period', 'weekly')
    config.set(CSECT_SCHEDULE, 'time_of_day', '18:45')
    config.set(CSECT_SCHEDULE, 'days_of_week', ' monday, , friday ')
    config.set(CSECT_SCHEDULE, 'days_of_month', '1, 15')
    uut.update_config(config)
    assert uut.period == 'weekly'
    assert uut.time_of_day == '18:45'
    assert uut.days_of_week == ['monday', 'friday']
    assert uut.days_of_month == ['1', '15']

    config.set(CSECT_SCHEDULE, 'days_of_week', ', ,')
    config.set(CSECT_SCHEDULE, 'days_of_month', '')
    uut.update_config(config)
    assert uut.days_of_week == ['monday', 'friday']
    assert uut.days_of_month == ['1', '15']

    config.set(CSECT_SCHEDULE, 'expression', '0 9 * * 1-5')
    uut.update_config(config)
    assert uut.expression == '0 9 * * 1-5'

    config.set(CSECT_SCHEDULE, 'expression', '')
    uut.update_config(config)
    assert uut.expression == '0 9 * * 1-5'

    spaced = SafeConfigParser()
    spaced.read_string('[schedule]\nexpression =   hourly  \nperiod =   daily  \ntime_of_day =   09:15  \n')
    uut.update_config(spaced)
    assert uut.expression == 'hourly'
    assert uut.period == 'daily'
    assert uut.time_of_day == '09:15'


@pytest.mark.parametrize('value', ['true', 'TRUE', 'yes', 'on', '1', '  true  '])
def test_config_error_out_true(value):
    uut = Configuration()
    config = SafeConfigParser()
    config.read_string(f'[schedule]\nerror_out = {value}\n')
    uut.update_config(config)
    assert uut.error_out is True


@pytest.mark.parametrize('value', ['false', 'no', 'off', '0', 'maybe', '   '])
def test_config_error_out_ignores_false_blank_and_invalid(value):
    uut = Configuration()
    config = SafeConfigParser()
    config.read_string(f'[schedule]\nerror_out = {value}\n')
    uut.update_config(config)
    assert uut.error_out is None

    config.set(CSECT_SCHEDULE, 'error_out', 'true')
    uut.update_config(config)
    assert uut.error_out is True

    config.set(CSECT_SCHEDULE, 'error_out', value)
    uut.update_config(config)
    assert uut.error_out is True
