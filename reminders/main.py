#!/usr/bin/env python3
import datetime
import time
import typer

from croniter import croniter
from getpass import getpass
from pathlib import Path
from typing import Annotated

from reminders.configuration import Configuration
from reminders.exceptions import RemindersException
from reminders.reminders import ROW_HEADER
from reminders.reminders import Reminders
from reminders.schedule import build_schedule
from reminders.schedule import parse_schedule
from reminders.types import Format


NL = '\n\t'

###############################################################################
# Typer definitions
###############################################################################
app = typer.Typer(no_args_is_help=True, help="Manage action items in a spreadsheet.")

ConfigFileArgument = Annotated[
    str,
    typer.Argument(metavar="CONFIG-FILE", envvar="REMINDERS_CONFIG", help="Configuration file"),
]
SpreadsheetOption = Annotated[
    str | None,
    typer.Option(
        "-s",
        "--spreadsheet",
        help="Excel spreadsheet to query, as a file path or URL. Overrides source/spreadsheet in the config file.",
        show_default=False,
    ),
]
PersonOption = Annotated[
    str | None,
    typer.Option(
        "-p",
        "--person",
        help="Specify person for whom to generate reminders. Unspecified will look at everyone.",
        show_default=False,
    ),
]
DaysOption = Annotated[
    int,
    typer.Option("-d", "--days", help="Number of days ahead of deadline to warn."),
]
WhenOption = Annotated[
    str | None,
    typer.Option(
        "-w",
        "--when",
        help=(
            "When to send reminders. A cron expression such as '0 9 * * 1', or 'monday 09:30'. "
            "Overrides the scheduling section in the config file."
        ),
        show_default=False,
    ),
]
ErrorOutOption = Annotated[
    bool | None,
    typer.Option(
        "--error-out/--no-error-out",
        help=(
            "Exit when a scheduled send fails. Overrides scheduling/error_out in the config file. "
            "The default is to report the failure and keep going."
        ),
        show_default=False,
    ),
]


###############################################################################
# CLI function definitions
###############################################################################
def create_reminders(config: str, spreadsheet: str | None) -> Reminders:
    """
    Load and check the configuration, then return a Reminders object for that
    spreadsheet. Exits when the config is missing or invalid, or no spreadsheet is set.
    """
    if not Path(config).is_file():
        print(f"{config} is not a file")
        raise typer.Exit(4)

    loaded = Configuration()
    loaded.parse_config(config)
    if spreadsheet:
        loaded.spreadsheet = spreadsheet

    errors = loaded.check_config()
    if errors:
        print(f"Configuration errors:{NL}{NL.join(errors)}")
        raise typer.Exit(5)

    if not loaded.spreadsheet:
        print("Missing spreadsheet: pass --spreadsheet or set source/spreadsheet in the config file")
        raise typer.Exit(1)

    return Reminders(loaded)


def get_user_actions(
    reminders: Reminders,
    person: str | None,
    days: int,
) -> list[tuple[dict, list[dict]]]:
    """
    Keep open action items due within the given number of days and group them
    by user. Exits when the workbook data is invalid or nothing is due.
    """
    error = reminders.open_xls(reminders.config.spreadsheet)
    if error:
        print(error)
        raise typer.Exit(1)

    users = reminders.sheet_to_dict(reminders.config.tab_user)
    errors = reminders.validate_users(users)
    if errors:
        print(f"Invalid users: {NL}{NL.join(errors)}")
        raise typer.Exit(2)

    actions = reminders.sheet_to_dict(reminders.config.tab_action)
    errors = reminders.validate_actions(actions, users)
    if errors:
        print(f"Invalid actions: {NL}{NL.join(errors)}")
        raise typer.Exit(3)

    # start by filtering out non-Open items... may contain users no longer in the system
    actions = [_ for _ in actions if _.get(reminders.config.hdr_status) == 'Open']

    # remove actions not due, before correlating with by users
    before = datetime.datetime.now() + datetime.timedelta(days=days)
    actions = [_ for _ in actions if _.get(reminders.config.hdr_due) < before]

    # sort by time here, so it is displayed in order
    actions = sorted(actions, key=lambda i: reminders._get_time(i[reminders.config.hdr_due]))

    user_actions = reminders.correlate(users, actions)

    # reduce the list to focus only on the specified people
    if person:
        user = reminders.find_user(users, person)
        user_actions = [(u, a) for (u, a) in user_actions if u == user]

    # check after filtering
    if not user_actions:
        filter_info = f" for {person}" if person else ""
        print(
            f"No open user actions found in {reminders.config.spreadsheet}"
            f"{filter_info} in the next {days} days"
        )
        raise typer.Exit(0)

    return user_actions


@app.command("send", help="Send action items that coming due.")
def send_reminders(
    config: ConfigFileArgument,
    spreadsheet: SpreadsheetOption = None,
    person: PersonOption = None,
    days: DaysOption = 14,
    interactive: Annotated[
        bool,
        typer.Option(
            "-i",
            "--interactive",
            help="Interactive mode allows viewing per user data before sending.",
            show_default=False,
        ),
    ] = False,
) -> None:
    """Parse the specified Excel file looking for action items to remind."""
    deliver_reminders(config, spreadsheet, person, days, interactive)
    raise typer.Exit(0)


def usable_mail_password(password: str | None) -> str | None:
    """Return password when it is a non-blank string."""
    if isinstance(password, str) and password.strip():
        return password
    return None


def remember_mail_password(reminders: Reminders, remembered: str | None) -> str | None:
    """
    Return the password to keep for later sends.

    A configured password is used as-is. Otherwise the remembered password is
    reused. Prompt only when neither one is set, and keep the entered password
    in memory.
    """
    if usable_mail_password(reminders.config.mail_password):
        return remembered
    remembered = usable_mail_password(remembered)
    if remembered is None:
        remembered = usable_mail_password(getpass(f"{reminders.config.mail_from} email password:"))
    if remembered is not None:
        reminders.config.mail_password = remembered
    return remembered


def deliver_reminders(
    config: str,
    spreadsheet: str | None,
    person: str | None,
    days: int,
    interactive: bool = False,
    password: str | None = None,
) -> None:
    """Send reminder emails. password is kept in memory by the schedule command."""
    reminders = create_reminders(config, spreadsheet)
    if usable_mail_password(password) and not usable_mail_password(reminders.config.mail_password):
        reminders.config.mail_password = password
    user_actions = get_user_actions(reminders, person, days)
    if not interactive:
        reminders.send_all_emails(user_actions, days)
    else:
        reminders.interactive_send_email(user_actions, days)


@app.command("show", help="Show action items that are due.")
def show_reminders(
    config: ConfigFileArgument,
    spreadsheet: SpreadsheetOption = None,
    person: PersonOption = None,
    days: DaysOption = 14,
) -> None:
    """Print a table of action items that are due."""
    reminders = create_reminders(config, spreadsheet)
    user_actions = get_user_actions(reminders, person, days)
    seen = set()
    actions = []
    for _user, items in user_actions:
        for item in items:
            marker = item.get(ROW_HEADER)
            if marker in seen:
                continue
            seen.add(marker)
            actions.append(item)
    actions = sorted(actions, key=lambda i: reminders._get_time(i[reminders.config.hdr_due]))
    reminders.print(reminders._create_table(actions, Format.TEXT))
    raise typer.Exit(0)


@app.command("check", help="Check configuration and action item data.")
def check_reminders(
    config: ConfigFileArgument,
    spreadsheet: SpreadsheetOption = None,
) -> None:
    """Check that users are unique and every assignee is found by find_users()."""
    reminders = create_reminders(config, spreadsheet)
    error = reminders.open_xls(reminders.config.spreadsheet)
    if error:
        print(error)
        raise typer.Exit(1)

    users = reminders.sheet_to_dict(reminders.config.tab_user)
    user_errors = reminders.validate_users(users)

    actions = reminders.sheet_to_dict(reminders.config.tab_action)
    action_errors = reminders.validate_actions(actions, users)
    if user_errors or action_errors:
        if user_errors:
            print(f"Invalid users:{NL}{NL.join(user_errors)}")
        if action_errors:
            print(f"Invalid actions:{NL}{NL.join(action_errors)}")
        raise typer.Exit(6)
    reminders.print(f"Checked {len(actions)} action items")
    raise typer.Exit(0)


def _parse_schedule_or_exit(schedule: str) -> str:
    try:
        return parse_schedule(schedule)
    except ValueError:
        print(
            f"Invalid schedule '{schedule}'. "
            "Use a cron expression such as '0 9 * * 1', hourly, daily, daily HH:MM, weekly, "
            "or a weekday such as 'monday 09:30'."
        )
        raise typer.Exit(8)


def schedule_expression(loaded: Configuration, when: str | None) -> str:
    """
    Return the cron expression for this run.

    --when overrides the scheduling section. A non-empty scheduling/expression
    is used instead of period, days_of_week, time_of_day, and days_of_month.
    """
    if isinstance(when, str) and when.strip():
        return _parse_schedule_or_exit(when)
    if isinstance(loaded.expression, str) and loaded.expression.strip():
        return _parse_schedule_or_exit(loaded.expression)

    try:
        return build_schedule(
            loaded.period,
            loaded.days_of_week,
            loaded.time_of_day,
            loaded.days_of_month,
        )
    except ValueError as exc:
        if str(exc) == 'Missing scheduling/period':
            print(
                "Missing schedule: pass --when or set scheduling/expression "
                "or scheduling/period in the config file"
            )
        else:
            print(exc)
        raise typer.Exit(8)


@app.command(
    "schedule",
    help="Send action items on a schedule. Prompts once for the email password when it is not configured.",
)
def schedule_reminders(
    config: ConfigFileArgument,
    when: WhenOption = None,
    spreadsheet: SpreadsheetOption = None,
    person: PersonOption = None,
    days: DaysOption = 14,
    error_out: ErrorOutOption = None,
) -> None:
    """Send reminder emails on a schedule. A prompted password is kept in memory."""
    reminders = create_reminders(config, spreadsheet)
    expression = schedule_expression(reminders.config, when)
    # The flag overrides the config. When neither is set, a failed send is reported and the loop continues.
    if error_out is None:
        error_out = reminders.config.error_out
    password = remember_mail_password(reminders, None)
    try:
        while True:
            nxt = croniter(expression, datetime.datetime.now()).get_next(datetime.datetime)
            print(f"Next reminder send at {nxt.strftime('%Y-%m-%d %H:%M')} ({expression})")
            delay = (nxt - datetime.datetime.now()).total_seconds()
            time.sleep(max(0, delay))
            # Reload in case the config gained a password; otherwise reuse the prompted one.
            current = create_reminders(config, spreadsheet)
            password = remember_mail_password(current, password)
            try:
                deliver_reminders(
                    config,
                    spreadsheet,
                    person,
                    days,
                    password=password,
                )
            except RemindersException as ex:
                print(f"FAILED: {ex}")
                if error_out:
                    raise typer.Exit(1)
            except typer.Exit as ex:
                # A send run can exit after it finishes. Exit 0 means nothing was due.
                if ex.exit_code != 0:
                    print(f"FAILED: exit code {ex.exit_code}")
                    if error_out:
                        raise typer.Exit(ex.exit_code)
    except KeyboardInterrupt:
        print("Stopped scheduled reminder sends")
        raise typer.Exit(0)


if __name__ == "__main__":
    app()
