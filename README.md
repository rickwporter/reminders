[![codecov](https://codecov.io/gh/rickwporter/reminders/branch/main/graph/badge.svg)](https://codecov.io/gh/rickwporter/reminders)

# Reminders

Welcome to the 'reminders' project. This started as a tool to help automate sending email based on data in an Excel spreadsheet for my wife. Since I'm not a Visual Basic programmer and don't even have Excel installed on my computer, I reached for Python to help.

## Installation

This project uses [uv](https://docs.astral.sh/uv/) for Python and dependencies. From the repository root:

```sh
uv sync
```

That creates `.venv` and installs the runtime packages plus the dev tools used by the Makefile (`coverage`, `pytest`, `ruff`). Run the program through that environment:

```sh
uv run reminders --help
```

`make test`, `make lint`, and `make coverage` call `uv run`, so they use the same environment.

## Usage

This program includes many fields to generate emails. The configuration file is a required argument. It supplies the email and message settings — too many to pass as CLI options. The spreadsheet can be passed with `--spreadsheet` or set in the configuration file.

```sh
uv run reminders send config.ini
uv run reminders show config.ini
uv run reminders check config.ini
uv run reminders schedule config.ini
uv run reminders schedule config.ini --when "monday 09:30"
```

Here's a quick explanation of each sub-command:
* `send` emails people about open action items that are due. 
* `show` prints those items as a table. 
* `check` validates the configuration, the users, and every action item. Each action item needs an id, an assignee, and a due date. User field values cannot be duplicated, and every assignee must match a user.
* `schedule` runs `send` on the schedule built from the **scheduling** section. `--when` overrides that section. When the email password is not in the config file, the command prompts once and reuses that password for later sends. There is no interactive mode. `--days` works the same way as on `send`. A failed send is reported and the schedule continues, unless `schedule/error_out` is true or `--error-out` is passed. `--no-error-out` keeps going even when the config turns `error_out` on.

The spreadsheet is taken from the first of these that is set:
* `-s|--spreadsheet` - Excel spreadsheet to query. A file path or an `http`/`https` URL.
* **source/spreadsheet** in the configuration file. Same path or URL rules as `--spreadsheet`.

Other options:
* `-d|--days` - specifies how many days before the item is due. Currently, defaults to 14 days.
* `-p|--person` - used to target at a specific person
* `-i|--interactive` - `send` only. Provides interactive mode where you can skip single users, or just view.

The schedule is taken from the first of these that is set:
* `-w|--when` - a cron expression such as `0 9 * * 1`, or a short form: `hourly`, `daily`, `daily 09:00`, `weekly`, `monday 09:30`, or `every day at 09:00`. `weekly` means Sunday.
* The **scheduling** section in the configuration file. A non-empty `expression` is used as the schedule. Otherwise `period`, `time_of_day`, `days_of_week`, and `days_of_month` are built into a cron expression.

The command sleeps until the next time, sends, and then waits for the following one. Stop it with Ctrl+C.

These options may change over time, so consutling the current `--help` is the best way to see what you are doing.

## Configuration File

The configuration file is the means for providing the inputs to generate the emails from an Excel spreadsheet. It has several sections for improved understanding. The sections are:
* **source** - spreadsheet tabs and fields
* **email** - server and address information
* **message** - information included in the message message
* **schedule** - when the `schedule` command sends reminders

More details about each section below.

### Section "source"

This section identifes fields that are important for determinig which action items need a reminder, where to send the reminders, and how to correlate the actions and users. 

Here are the fields:
* **spreadsheet** - Excel spreadsheet to query: a file path or an `http`/`https` URL. The `--spreadsheet` argument overrides this value.
* **user_id** - Used to correlate users in the actions and users tabs. This field must be present in both tabs
* **tab_users** - Used to identify the spreadsheet tab containing User fields
    * **email_addr** - Column that contains the "target" email address
* **tab_actions** - Used to identify the spreadsheet tab containing Action fields
    * **action_id** - Column that contains the ID. Used as shorthand in some of the parsing
    * **action_due** - Column that contains the due date that is used for identifying actions that need reminders.
    * **action_status** - Column that contains the status. Anything not listed as `Open` in this column will be ignored.


### Section "email"

This section identifies the email parameters.

Here are the fields:
* **server** - SMTP server name
* **port** - SMTP server port
* **from** - email address from which the email will be sent
* **password** (optional) - password will be prompted for (non-echoed) if not provided here
* **cc** - a comma delimted list of email addresses to get copied on each email
* **subject** - subject line for email

### Section "message"

This section defines the body of the emails. Each email body contains a **preamble**, a table using the **columns** from the user actions, and a **close**.

Here are the fields:
* **preamble** - templatized greeting for the message
* **columns** - lists columns in table in the email sent to each user
* **align** - comma delimted field used to change alignment for individual columns.
* **close** - templatized closing for the message

The **preamble** and **close** allow for templating from the User values. The format is HTML for special things (e.g. `<br/>`, `<p/>`). The `{}` denotes a field that will be replaced with something from the User tab. For example, `{First Name}` would get replace with the value from the user's `First Name` column in the user tab.

The **columns** is a comma delimted list of Action columns in the table sent to users. The **align** is used to change from the default alignment (centered); it is a comma delimited list of the form `column-name:alignment` where alignment is `l`, `r`, or `c`.

### Section "schedule"

This section tells the `schedule` command when to send reminders. `send`, `show`, and `check` ignore the section. `--when` overrides the whole section.

When **expression** is not empty, it is the schedule and **period**, **time_of_day**, **days_of_week**, and **days_of_month** are ignored. Otherwise those fields are built into a cron expression. **error_out** is independent of the expression.

Here are the fields:
* **expression** - a cron expression such as `0 9 * * 1`, or a short form: `hourly`, `daily`, `daily 09:00`, `weekly`, `monday 09:30`, or `every day at 09:00`. `weekly` means Sunday.
* **period** - `hourly`, `daily`, `weekly`, or `monthly`. Used when **expression** is empty.
* **time_of_day** - clock time `HH:MM`. The default is `00:00`. When **period** is `hourly`, only the minute is used, so `09:15` runs every hour at minute 15. The hourly default is minute `00`.
* **days_of_week** - comma-separated weekday names (`monday, friday`) or numbers `0`-`7` (`0` and `7` are Sunday). Applies to `hourly`, `daily`, and `weekly`. `weekly` defaults to Sunday.
* **days_of_month** - comma-separated days `1`-`31`, or a range such as `1-5`. Applies to `hourly`, `daily`, and `monthly`. `monthly` defaults to the 1st.
* **error_out** - `true` or `false`. When true, a failed send stops the schedule and the command exits with a non-zero code. A mail failure exits with code 1. A send that already exited, such as invalid users, keeps that exit code. The default is false, so the failure is printed and the schedule continues. `--error-out` and `--no-error-out` override this value.

Set **days_of_week** or **days_of_month**, not both. `weekly` does not use **days_of_month**, and `monthly` does not use **days_of_week**.

```ini
[schedule]
period = weekly
days_of_week = monday, friday
time_of_day = 09:30
```

## Example

There is a short example in `example/`. The example allows you to see how this could be used, and provides a little comedic relief. It is best to run in interactive mode (using `-i|--interactive` flag) so you can see what the table would look like for the provided data.

Here's an example run:
```sh
~/reminders/example> uv run reminders send config.ini -i
example % uv run reminders send config.ini -i
Barney Rubble: 2
What should be done with Barney Rubble's action?
  skip - skip sending email to this user
  email - send email to barney@slaterockandgravel.com
  show - show the actions (another choice allowed)
  exit - do NOT send anymore emails to anyone
Choose skip, email, show, or exit: show
+---------+------------------+--------------+------------+-------------------------------------------------------+
|    ID   | Action           |     User     |  Due Date  | Notes                                                 |
+---------+------------------+--------------+------------+-------------------------------------------------------+
| Rubble1 | Get married      | Barney/Betty | 1963-06-20 | Left open from a long time ago                        |
|   SG2   | Show up to work  | Fred/ Barney | 1980-03-17 | Need to do this every day, so date is far in the past |
+---------+------------------+--------------+------------+-------------------------------------------------------+
What should be done with Barney Rubble's action?
Choose skip, email, show, or exit: skip
Betty Rubble: 1
What should be done with Betty Rubble's action?
  skip - skip sending email to this user
  email - send email to betty.rubble@hotmail.com
  show - show the actions (another choice allowed)
  exit - do NOT send anymore emails to anyone
Choose skip, email, show, or exit: show
+---------+-------------+--------------+------------+--------------------------------+
|    ID   | Action      |     User     |  Due Date  | Notes                          |
+---------+-------------+--------------+------------+--------------------------------+
| Rubble1 | Get married | Barney/Betty | 1963-06-20 | Left open from a long time ago |
+---------+-------------+--------------+------------+--------------------------------+
What should be done with Betty Rubble's action?
Choose skip, email, show, or exit: exit
No more users
example %
```

## Docker

Build an image whose entrypoint is the `reminders` script:

```sh
docker build -t reminders .
docker run --rm reminders --help
```

Mount the directory that holds the configuration file and spreadsheet. Paths in the config are resolved from `/work`:

```sh
docker run --rm -v "$PWD:/work" reminders send config.ini
```

## Contributing

This is an open source project, and I hope you find some utililty in this program (or at least some of the code examples). I would be happy to accept contributions to improve this so others may find it useful, too.
