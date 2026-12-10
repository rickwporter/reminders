import re

import pytest

from reminders.schedule import build_schedule
from reminders.schedule import parse_schedule


@pytest.mark.parametrize(
    ('schedule', 'expected'),
    [
        ('hourly', '0 * * * *'),
        ('every hour', '0 * * * *'),
        ('daily', '0 0 * * *'),
        ('every day', '0 0 * * *'),
        ('daily 09:00', '0 9 * * *'),
        ('daily 9:30', '30 9 * * *'),
        ('every day at 09:00', '0 9 * * *'),
        ('weekly', '0 0 * * 0'),
        ('every week', '0 0 * * 0'),
        ('weekly 18:45', '45 18 * * 0'),
        ('every week at 18:00', '0 18 * * 0'),
        ('monday', '0 0 * * 1'),
        ('Monday 09:30', '30 9 * * 1'),
        ('every monday at 09:30', '30 9 * * 1'),
        ('sunday 00:00', '0 0 * * 0'),
        ('saturday 23:59', '59 23 * * 6'),
        ('0 9 * * 1-5', '0 9 * * 1-5'),
        ('*/15 * * * *', '*/15 * * * *'),
        ('0 9 * * MON', '0 9 * * mon'),
    ],
)
def test_parse_schedule(schedule, expected):
    assert parse_schedule(schedule) == expected


@pytest.mark.parametrize(
    'schedule',
    [
        'whenever',
        'daily 24:00',
        'daily 09:60',
        'daily noon',
        'daily 9:5',
        'weekly noon',
        'monday 25:00',
        'yesterday',
        'every 10 minutes',
        '',
        '   ',
        'monthly',
        'notaday 09:00',
    ],
)
def test_parse_schedule_invalid(schedule):
    with pytest.raises(ValueError):
        parse_schedule(schedule)


@pytest.mark.parametrize(
    ('period', 'days_of_week', 'time_of_day', 'days_of_month', 'expected'),
    [
        ('daily', None, '09:00', None, '0 9 * * *'),
        ('daily', None, None, None, '0 0 * * *'),
        ('daily', [], '  ', [], '0 0 * * *'),
        ('  weekly  ', 'monday, , friday', '09:30', None, '30 9 * * 1,5'),
        ('Day', None, '09:00', None, '0 9 * * *'),
        ('hourly', None, None, None, '0 * * * *'),
        ('daily', ['1'], '09:00', None, '0 9 * * 1'),
        ('daily', None, None, ['5-5'], '0 0 5 * *'),
        ('hourly', None, '09:15', None, '15 * * * *'),
        ('hourly', ['monday'], None, None, '0 * * * 1'),
        ('hourly', None, None, ['1', '15'], '0 * 1,15 * *'),
        ('weekly', None, None, None, '0 0 * * 0'),
        ('week', ['sunday'], '00:00', None, '0 0 * * 0'),
        ('weekly', ['Friday', 'Monday'], '9:30', None, '30 9 * * 1,5'),
        ('weekly', '7, sun', '18:45', None, '45 18 * * 0'),
        ('monthly', None, None, None, '0 0 1 * *'),
        ('month', None, '08:00', ['15', '1', '1'], '0 8 1,15 * *'),
        ('daily', ['mon', 'wed'], '09:00', None, '0 9 * * 1,3'),
        ('daily', None, '18:45', ['1-5', '15'], '45 18 1-5,15 * *'),
    ],
)
def test_build_schedule(period, days_of_week, time_of_day, days_of_month, expected):
    assert build_schedule(period, days_of_week, time_of_day, days_of_month) == expected


@pytest.mark.parametrize(
    ('period', 'days_of_week', 'time_of_day', 'days_of_month', 'message'),
    [
        (None, None, None, None, 'Missing scheduling/period'),
        ('   ', None, None, None, 'Missing scheduling/period'),
        ('yearly', None, None, None, "Invalid scheduling/period 'yearly'"),
        ('daily', None, 'noon', None, "Invalid scheduling/time_of_day 'noon'"),
        ('daily', None, '24:00', None, "Invalid scheduling/time_of_day '24:00'"),
        ('daily', None, '09:60', None, "Invalid scheduling/time_of_day '09:60'"),
        ('daily', ['notaday'], None, None, "Invalid scheduling/days_of_week 'notaday'"),
        ('daily', ['8'], None, None, "Invalid scheduling/days_of_week '8'"),
        ('daily', None, None, ['0'], "Invalid scheduling/days_of_month '0'"),
        ('daily', None, None, ['32'], "Invalid scheduling/days_of_month '32'"),
        ('daily', None, None, ['5-1'], "Invalid scheduling/days_of_month '5-1'"),
        ('daily', None, None, ['yesterday'], "Invalid scheduling/days_of_month 'yesterday'"),
        ('daily', ['monday'], None, ['1'], 'Set scheduling/days_of_week or scheduling/days_of_month, not both.'),
        ('weekly', None, None, ['1'], 'scheduling/days_of_month does not apply when period is weekly.'),
        ('monthly', ['monday'], None, None, 'scheduling/days_of_week does not apply when period is monthly.'),
    ],
)
def test_build_schedule_invalid(period, days_of_week, time_of_day, days_of_month, message):
    with pytest.raises(ValueError, match=re.escape(message)):
        build_schedule(period, days_of_week, time_of_day, days_of_month)


