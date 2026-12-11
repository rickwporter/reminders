import re

from croniter import croniter


_WEEKDAYS = {
    'sunday': '0',
    'monday': '1',
    'tuesday': '2',
    'wednesday': '3',
    'thursday': '4',
    'friday': '5',
    'saturday': '6',
}
_HHMM = re.compile(r'^(\d{1,2}):(\d{2})$')
_SCHEDULE_NAMES = {'hour': 'hourly', 'day': 'daily', 'week': 'weekly'}


def _normalize_schedule(schedule: str) -> list[str]:
    """
    Turn loose phrases into the short forms parse_schedule understands.

    "every day at 09:00" becomes ["daily", "09:00"]. "every monday at 09:30"
    becomes ["monday", "09:30"].
    """
    parts = schedule.strip().lower().split()
    if parts[:1] == ['every']:
        parts = parts[1:]
    if parts and parts[0] in _SCHEDULE_NAMES:
        parts = [_SCHEDULE_NAMES[parts[0]], *parts[1:]]
    return [part for part in parts if part != 'at']


def _clock_cron(value: str, day: str) -> str | None:
    """Return a cron expression for HH:MM on the given day field, or None."""
    match = _HHMM.fullmatch(value)
    if not match:
        return None
    hour = int(match.group(1))
    minute = int(match.group(2))
    if hour > 23 or minute > 59:
        return None
    return f'{minute} {hour} * * {day}'


def parse_schedule(schedule: str) -> str:
    """
    Translate a schedule into a cron expression.

    Short forms are hourly, daily, daily HH:MM, weekly, weekly HH:MM, a weekday
    name, or a weekday name plus HH:MM. "every" and "at" are optional, so
    "every day at 09:00" and "monday 09:30" both work. Anything else must be a
    cron expression.
    """
    parts = _normalize_schedule(schedule)
    text = ' '.join(parts)
    if text == 'hourly':
        return '0 * * * *'
    if text == 'daily':
        return '0 0 * * *'
    if text == 'weekly':
        return '0 0 * * 0'
    if len(parts) == 2 and parts[0] == 'daily':
        cron = _clock_cron(parts[1], '*')
        if cron:
            return cron
    if len(parts) == 2 and parts[0] == 'weekly':
        cron = _clock_cron(parts[1], '0')
        if cron:
            return cron
    if len(parts) == 1 and parts[0] in _WEEKDAYS:
        return f'0 0 * * {_WEEKDAYS[parts[0]]}'
    if len(parts) == 2 and parts[0] in _WEEKDAYS:
        cron = _clock_cron(parts[1], _WEEKDAYS[parts[0]])
        if cron:
            return cron
    if croniter.is_valid(text):
        return text
    raise ValueError(schedule)


_PERIODS = {
    'hour': 'hourly',
    'hourly': 'hourly',
    'day': 'daily',
    'daily': 'daily',
    'week': 'weekly',
    'weekly': 'weekly',
    'month': 'monthly',
    'monthly': 'monthly',
}
_WEEKDAY_NAMES = {
    'sunday': 0,
    'sun': 0,
    'u': 0,
    'monday': 1,
    'mon': 1,
    'm': 1,
    'tuesday': 2,
    'tue': 2,
    't': 2,
    'wednesday': 3,
    'wed': 3,
    'w': 3,
    'thursday': 4,
    'thu': 4,
    'r': 4,
    'friday': 5,
    'fri': 5,
    'f': 5,
    'saturday': 6,
    'sat': 6,
    's': 6,
}
_MONTH_DAY = re.compile(r'^(\d{1,2})(?:-(\d{1,2}))?$')


def _schedule_items(value: str | list[str] | None) -> list[str]:
    if value is None:
        return []
    parts = value.split(',') if isinstance(value, str) else value
    return [str(part).strip() for part in parts if str(part).strip()]


def _schedule_clock(value: str | None) -> tuple[int, int] | None:
    """Return hour and minute from HH:MM, or None when time_of_day is unset."""
    if value is None or not str(value).strip():
        return None
    text = str(value).strip()
    match = _HHMM.fullmatch(text)
    if not match:
        raise ValueError(f"Invalid scheduling/time_of_day '{value}'. Use HH:MM.")
    hour = int(match.group(1))
    minute = int(match.group(2))
    if hour > 23 or minute > 59:
        raise ValueError(f"Invalid scheduling/time_of_day '{value}'. Use HH:MM.")
    return hour, minute


def _schedule_weekdays(value: str | list[str] | None) -> list[int] | None:
    items = _schedule_items(value)
    if not items:
        return None
    days = []
    for item in items:
        key = item.lower()
        if key in _WEEKDAY_NAMES:
            days.append(_WEEKDAY_NAMES[key])
            continue
        if key.isdigit() and int(key) in range(8):
            number = int(key)
            days.append(0 if number == 7 else number)
            continue
        raise ValueError(f"Invalid scheduling/days_of_week '{item}'. Use weekday names or 0-7.")
    return sorted(set(days))


def _schedule_monthdays(value: str | list[str] | None) -> list[str] | None:
    items = _schedule_items(value)
    if not items:
        return None
    parsed = []
    for item in items:
        match = _MONTH_DAY.fullmatch(item)
        if not match:
            raise ValueError(f"Invalid scheduling/days_of_month '{item}'. Use 1-31 or a range like 1-5.")
        start = int(match.group(1))
        end = int(match.group(2)) if match.group(2) else start
        if not 1 <= start <= end <= 31:
            raise ValueError(f"Invalid scheduling/days_of_month '{item}'. Use 1-31 or a range like 1-5.")
        parsed.append((start, str(start) if end == start else f'{start}-{end}'))
    days = []
    seen = set()
    for _start, text in sorted(parsed):
        if text in seen:
            continue
        seen.add(text)
        days.append(text)
    return days


def build_schedule(
    period: str | None,
    days_of_week: str | list[str] | None,
    time_of_day: str | None,
    days_of_month: str | list[str] | None,
) -> str:
    """
    Build a cron expression from the scheduling section.

    period chooses hourly, daily, weekly, or monthly. time_of_day is HH:MM.
    For hourly, only the minute is used. days_of_week and days_of_month narrow
    the days, and only one of those two may be set. weekly defaults to Sunday,
    and monthly defaults to the 1st.
    """
    if period is None or not str(period).strip():
        raise ValueError('Missing scheduling/period')
    name = _PERIODS.get(str(period).strip().lower())
    if name is None:
        raise ValueError(
            f"Invalid scheduling/period '{period}'. Use hourly, daily, weekly, or monthly."
        )

    weekdays = _schedule_weekdays(days_of_week)
    monthdays = _schedule_monthdays(days_of_month)
    clock = _schedule_clock(time_of_day)
    if weekdays and monthdays:
        raise ValueError('Set scheduling/days_of_week or scheduling/days_of_month, not both.')
    if name == 'weekly' and monthdays:
        raise ValueError('scheduling/days_of_month does not apply when period is weekly.')
    if name == 'monthly' and weekdays:
        raise ValueError('scheduling/days_of_week does not apply when period is monthly.')

    if name == 'hourly':
        minute = '0' if clock is None else str(clock[1])
        hour = '*'
    elif clock is None:
        minute, hour = '0', '0'
    else:
        minute, hour = str(clock[1]), str(clock[0])

    if monthdays:
        day_of_month = ','.join(monthdays)
    elif name == 'monthly':
        day_of_month = '1'
    else:
        day_of_month = '*'

    if weekdays:
        day_of_week = ','.join(str(day) for day in weekdays)
    elif name == 'weekly':
        day_of_week = '0'
    else:
        day_of_week = '*'

    return f'{minute} {hour} {day_of_month} * {day_of_week}'


