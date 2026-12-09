#!/usr/bin/env python3
import datetime
import prettytable
import re
import typer

from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from getpass import getpass
from io import BytesIO
from numbers import Real
from pandas import ExcelFile
from pathlib import Path
from smtplib import SMTP
from typing import Annotated
from typing import Any
from urllib.parse import urlparse
from urllib.request import urlopen

from reminders.configuration import Configuration
from reminders.exceptions import AmbiguousUser
from reminders.exceptions import MissingUser
from reminders.types import Format
from reminders.types import What


ROW_HEADER = '_row'

FIELD_RE = re.compile(r'\{.*\}')
USER_VALUES = re.compile(r'[,;|/]')
NL = '\n\t'

###############################################################################
# Typer definitions
###############################################################################
app = typer.Typer(no_args_is_help=True, help="Manage action items in a spreadsheet.")

ConfigFileArgument = Annotated[
    str,
    typer.Argument(metavar="CONFIG-FILE", help="Configuration file"),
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


###############################################################################
# Class definition
###############################################################################
class Reminders:
    def __init__(self, config: Configuration | None = None):
        self.config = config if config is not None else Configuration()
        self.xls: ExcelFile | None = None

    def print(self, *args, **kwargs) -> None:
        """
        This is used for easier mocking/capture in tests
        """
        print(*args, **kwargs)

    @staticmethod
    def is_spreadsheet_url(value: str) -> bool:
        """True when value is an HTTP or HTTPS URL."""
        parsed = urlparse(value.strip())
        return parsed.scheme.lower() in {'http', 'https'} and bool(parsed.netloc)

    def open_xls(self, filename: str) -> str | None:
        """
        Open the Excel workbook and keep it for later sheet reads.

        A local path must name a file. An http or https URL is downloaded and
        the response bytes are opened. Returns an error message when the file
        is missing, the download fails, or the response is empty.
        """
        assert self.xls is None  # this is a one-time operation
        if not self.is_spreadsheet_url(filename):
            spreadsheet_path = Path(filename)
            if not spreadsheet_path.is_file():
                return f"{spreadsheet_path.as_posix()} is not a file!"
            self.xls = ExcelFile(filename)
            return None

        url = filename.strip()
        try:
            with urlopen(url) as response:
                data = response.read()
            if not data:
                raise ValueError('empty response')
        except (OSError, ValueError) as exc:
            return f"Could not download spreadsheet {url}: {exc}"
        self.xls = ExcelFile(BytesIO(data))
        return None

    def sheet_to_dict(self, sheetname: str) -> list[dict]:
        """
        Parse the items in the specified sheet of the open workbook to a list of
        dictionaries, where the dictionary property names align with the sheet header
        column strings.
        """
        sheet = self.xls.parse(sheetname)
        result = sheet.to_dict(orient='records')
        for row, item in enumerate(result, start=1):
            item[ROW_HEADER] = f"{sheetname}:{row}"
        return result

    def find_users(self, users: list[dict], username: str) -> list[dict]:
        """
        Return every user who has a field containing username, case-insensitive.
        """
        matches = []
        searchname = username.lower().strip()
        for user in users:
            for v in user.values():
                if not isinstance(v, str):
                    continue

                if searchname in v.lower():
                    # if we find a match, break out of the inner loop
                    matches.append(user)
                    break
        return matches

    def find_user(self, users: list[dict], username: str) -> dict:
        """
        Search the whole list of users to find a user who has something in a field that matches (case-insensitive)
        """
        matches = self.find_users(users, username)
        if not matches:
            return None

        if len(matches) > 1:
            raise AmbiguousUser(username, [_.get(ROW_HEADER) for _ in matches])

        return matches[0]

    def find_duplicate_users(self, users: list[dict]) -> list[str]:
        """Create a map of username pieces to rows they came from."""
        result = {}
        for user in users:
            location = user.get(ROW_HEADER)
            for v in user.values():
                if not isinstance(v, str) or location == v:
                    continue
                parts = [_.strip().lower() for _ in USER_VALUES.split(v) if _.strip()]
                for k in parts:
                    result.setdefault(k, []).append(location)

        duplicates = {k: v for k, v in result.items() if len(set(v)) > 1}
        return [
            f"{name} duplicated on rows: {', '.join(sorted(set(rows)))}"
            for name, rows in sorted(duplicates.items())
        ]

    def correlate(self, users: list[dict], actions: list[dict]) -> list[tuple[dict, list[dict]]]:
        """
        Organizes the actions by user. It returns a list of tuples(user, list(actions))

        To avoid issues with hashing a dictionary, a Tuple is used. However, to collect
        the items for a given tuple, a dictionary is used internally and converted to a
        list of tuples as the last step.
        """
        uname_actions = {}
        for action in actions:
            for username in USER_VALUES.split(action.get(self.config.hdr_user)):
                user = self.find_user(users, username)
                if not user:
                    raise MissingUser(username, action.get(self.config.hdr_id), action.get(ROW_HEADER))
                uname = user.get(self.config.hdr_user)
                uact = uname_actions.get(uname, [])
                uact.append(action)
                uname_actions.update({uname: uact})

        # convert the internal uname_actions dictionary into a list of tuple(user, list(actions))
        return [(self.find_user(users, uname), uact) for uname, uact in uname_actions.items()]

    def _format(self, value: Any) -> str:
        """
        Creates strings out of each cell/value
        """
        # now, try to the cell/data value
        if isinstance(value, datetime.datetime):
            value = str(value.date())
        return str(value)

    def _get_time(self, value: datetime.datetime) -> datetime.date | None:
        """
        Pulls the date out of the provided value
        """
        if isinstance(value, datetime.datetime):
            return value.date()
        return None

    def substitute(self, template: str, user: dict, days: int) -> str:
        """
        Substitutes the {}'s in the template with either the days, or a value
        from the user.

        For example, a '{First Name}' would get the value of 'user.get("First Name")'.
        If the field name does not exist in user (and not equal to 'days'), a ValueError
        is raised (instead of sending email with an unknown/missing value)
        """
        def new_value(group: str) -> str:
            # the group includes the braces, so trim to avoid the braces
            v = group[1:-1]
            if v == 'days':
                return str(days)
            if v in user:
                return user.get(v)
            raise ValueError(f"Missing user field='{v}'")

        return FIELD_RE.sub(lambda m: new_value(m.group()), template)

    def _create_table(self, actions: list[dict], fmt: Format) -> str:
        """
        Creates a formatted table out of the list of actions.
        """
        table = prettytable.PrettyTable()
        table.field_names = self.config.msg_table_headers
        # horizontal alignment can be overridden
        for h, v in self.config.msg_table_align.items():
            table.align[h] = v

        for item in actions:
            # remove the time, and turn the datetime value into a string
            values = [self._format(item.get(h)) for h in self.config.msg_table_headers]
            table.add_row(values)

        if fmt == Format.HTML:
            return table.get_html_string(
                header=True,
                border=True,
                hrules=prettytable.ALL,
                vrules=prettytable.ALL,
                format=True,
            )
        if fmt == Format.CSV:
            return table.get_csv_string()
        if fmt == Format.JSON:
            return table.get_json_string()
        return table.get_string()

    def get_email_server(self) -> SMTP:
        """
        Simple "utility" to log into a mail server
        """
        # log into the email server once
        password = self.config.mail_password or getpass(f"{self.config.mail_from} email password:")
        server = SMTP(self.config.mail_server, self.config.mail_port)
        server.starttls()
        server.login(self.config.mail_from, password)
        return server

    def send_email_via_server(self, server: SMTP, user: dict, actions: list[dict], days: int) -> None:
        """
        Formats the message to the user, and sends it using the server.
        """
        to_user = user.get(self.config.hdr_email)
        intro = self.substitute(self.config.msg_preamble, user, days)
        closing = self.substitute(self.config.msg_close, user, days)
        table = self._create_table(actions, Format.HTML)
        body = f"{intro}{table}{closing}"
        to = [to_user]
        if isinstance(self.config.mail_cc, str):
            to.append(self.config.mail_cc)
        elif isinstance(self.config.mail_cc, list):
            to.extend(self.config.mail_cc)

        message = MIMEMultipart("alternative")
        message['Subject'] = self.config.mail_subject
        message['From'] = self.config.mail_from
        message['To'] = to_user
        # A configured CC is a list of addresses; the header itself is one string.
        if isinstance(self.config.mail_cc, list):
            message['CC'] = ', '.join(self.config.mail_cc)
        else:
            message['CC'] = self.config.mail_cc
        message.attach(MIMEText(body, "html"))
        server.sendmail(self.config.mail_from, to, message.as_string())
        return

    def send_all_emails(self, user_actions: dict, days: int) -> None:
        """
        Send emails to all the users in the list with actions.
        """
        self.print(f"Sending emails about items due in the next {days} days:")
        for (user, actions) in user_actions:
            self.print(f"    {user.get(self.config.hdr_user)}: {len(actions)}")

        # each user gets a tailored email
        server = self.get_email_server()
        for (user, actions) in user_actions:
            self.send_email_via_server(server, user, actions, days)

        # close things out nicely
        server.quit()
        return

    def prompt_for_what(self, user: dict, actions: list[dict]) -> What:
        """
        Provides menu for what to do with a particular user/actions.
        """
        self.print(f"{user.get(self.config.hdr_user)}: {len(actions)}")
        what = None
        values = [v.value for v in What if v not in What.EXIT]
        while what not in (What.SKIP, What.EMAIL, What.EXIT):
            self.print(f"What should be done with {user.get(self.config.hdr_user)}'s action?")
            if not what:
                self.print(f"  {What.SKIP.value} - skip sending email to this user")
                self.print(f"  {What.EMAIL.value} - send email to {user.get(self.config.hdr_email)}")
                self.print(f"  {What.SHOW.value} - show the actions (another choice allowed)")
                self.print(f"  {What.EXIT.value} - do NOT send anymore emails to anyone")
            what = input(f"Choose {', '.join(values)}, or {What.EXIT.value}: ").lower()
            if what == What.SHOW:
                self.print(f"{self._create_table(actions, Format.TEXT)}")
        return what

    def interactive_send_email(self, user_actions: list[tuple[dict, list[dict]]], days: int) -> None:
        """
        Walks the user/actions, prompts what to do for each user, and takes the
        appropriate action.
        """
        server = None
        # each user gets a tailored email
        for (user, actions) in user_actions:
            what = self.prompt_for_what(user, actions)
            if what == What.EXIT:
                break
            if what == What.EMAIL:
                server = server or self.get_email_server()
                self.send_email_via_server(server, user, actions, days)

        self.print('No more users')

        if server:
            server.quit()
        return

    def get_fields(self, string: str) -> set[str]:
        return set([_.replace('{', '').replace('}', '') for _ in FIELD_RE.findall(string)])

    def valid_string(self, value: Any) -> bool:
        if isinstance(value, str):
            return bool(value.strip())
        return False

    def valid_date(self, value: Any) -> bool:
        # A blank spreadsheet date is pandas NaT. NaT subclasses datetime, but it
        # is not a real date: it does not compare equal to itself.
        if isinstance(value, datetime.date) and value == value:
            return True
        return False

    def valid_id(self, value: Any) -> bool:
        """
        True when a cell holds an identifier: a non-blank string or a number.
        """
        if isinstance(value, str):
            return bool(value.strip())
        if isinstance(value, bool) or value is None or isinstance(value, datetime.date):
            return False
        if isinstance(value, Real):
            return value == value
        return False

    def assignee_names(self, value: Any) -> list[str]:
        """
        Split an assignment cell on '/' into unique, stripped names.
        """
        if not self.valid_string(value):
            return []
        names = []
        seen = set()
        for part in USER_VALUES.split(value):
            name = part.strip()
            key = name.lower()
            if not key or key in seen:
                continue
            seen.add(key)
            names.append(name)
        return names

    def validate_users(self, users: list[dict]) -> list[str]:
        """
        Verifies all users have required fields, an email address, and no duplicate
        name, alias, or other field value.
        """
        fields = self.get_fields(self.config.msg_preamble) | self.get_fields(self.config.msg_close)
        fields.discard('days')  # not part of user record
        fields.discard(self.config.hdr_email)  # already check for missing email

        errors = self.find_duplicate_users(users)
        for user in users:
            reasons = []
            if not self.valid_string(user.get(self.config.hdr_email)):
                reasons.append('missing email')
            missing = fields - user.keys()
            if missing:
                reasons.append(f"missing email fields {'/'.join(sorted(missing))}")
            if reasons:
                errors.append(
                    f"{user.get(self.config.hdr_user)} ({user.get(ROW_HEADER)}) error(s): {', '.join(reasons)}"
                )

        return errors

    def validate_actions(self, actions: list[dict], users: list[dict]) -> list[str]:
        """
        Verifies every action item has an id, at least one assignee (and no ambiguous assignees), a due date, and the
        columns used in the message table.
        """
        fields = set(self.config.msg_table_headers)
        # remove the important fields we already check for (to avoid redundant errors)
        fields.discard(self.config.hdr_user)
        fields.discard(self.config.hdr_due)
        fields.discard(self.config.hdr_id)

        errors = []
        for action in actions:
            reasons = []
            if not self.valid_id(action.get(self.config.hdr_id)):
                reasons.append('missing id')
            assignees = self.assignee_names(action.get(self.config.hdr_user))
            if not assignees:
                reasons.append('missing assignment')
            else:
                missing = []
                ambiguous = []
                for assignee in assignees:
                    matches = self.find_users(users, assignee)
                    if len(matches) > 1:
                        ambiguous.append(assignee)
                    elif not matches:
                        missing.append(assignee)
                if ambiguous:
                    reasons.append(f"ambiguous user: {', '.join(ambiguous)}")
                if missing:
                    reasons.append(f"no user(s) for: {', '.join(missing)}")
            if not self.valid_date(action.get(self.config.hdr_due)):
                reasons.append('missing due date')
            missing = fields - action.keys()
            if missing:
                reasons.append(f"missing table fields {'/'.join(sorted(missing))}")
            if reasons:
                errors.append(
                    f"{action.get(self.config.hdr_id)} ({action.get(ROW_HEADER)}) error(s): {', '.join(reasons)}"
                )

        return errors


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
    reminders = create_reminders(config, spreadsheet)
    user_actions = get_user_actions(reminders, person, days)
    if not interactive:
        reminders.send_all_emails(user_actions, days)
    else:
        reminders.interactive_send_email(user_actions, days)
    raise typer.Exit(0)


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


if __name__ == "__main__":
    app()
