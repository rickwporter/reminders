from configparser import ConfigParser


###############################################################################
###############################################################################
CSECT_EMAIL = 'email'
CSECT_MSG = 'message'
CSECT_SCHEDULE = 'schedule'
CSECT_SOURCE = 'source'


class SafeConfigParser(ConfigParser):
    """
    Class with a get that does NOT throw when item does NOT exist
    """
    def get(self, section: str, option: str, raw: bool = True, **kwargs) -> str:
        if not self.has_option(section, option):
            return ''
        return super().get(section, option, raw=raw, **kwargs)


class Configuration:
    """
    Spreadsheet, email, message, and schedule settings used to build reminder emails.
    """
    def __init__(self):
        self.spreadsheet = None
        self.tab_user = None
        self.tab_action = None
        self.hdr_user = None
        self.hdr_email = None
        self.hdr_id = None
        self.hdr_due = None
        self.hdr_status = None
        self.mail_server = None
        self.mail_port = None
        self.mail_from = None
        self.mail_password = None
        self.mail_subject = None
        self.mail_cc = None
        self.msg_preamble = None
        self.msg_table_headers = None
        self.msg_table_align = None
        self.msg_close = None
        self.expression = None
        self.period = None
        self.days_of_week = None
        self.time_of_day = None
        self.days_of_month = None
        self.error_out = None

    def parse_config(self, filename: str) -> None:
        config = SafeConfigParser()
        config.read(filename)
        self.update_config(config)

    @staticmethod
    def _to_list(original: str) -> list[str]:
        """Turn the original string into a list of strings, split by ','."""
        return [_.strip() for _ in original.split(',') if _.strip()]

    @staticmethod
    def _as_bool(value: str) -> bool | None:
        """Parse a config boolean. Blank is handled by the caller."""
        key = value.strip().lower()
        if not key:
            return None
        try:
            return ConfigParser.BOOLEAN_STATES[key]
        except KeyError:
            # TODO: warning???
            return None

    def update_config(self, config: SafeConfigParser) -> None:
        self.spreadsheet = config.get(CSECT_SOURCE, 'spreadsheet') or self.spreadsheet
        self.tab_user = config.get(CSECT_SOURCE, 'tab_users') or self.tab_user
        self.tab_action = config.get(CSECT_SOURCE, 'tab_actions') or self.tab_action
        self.hdr_user = config.get(CSECT_SOURCE, 'user_id') or self.hdr_user
        self.hdr_email = config.get(CSECT_SOURCE, 'email_addr') or self.hdr_email
        self.hdr_id = config.get(CSECT_SOURCE, 'action_id') or self.hdr_id
        self.hdr_due = config.get(CSECT_SOURCE, 'action_due') or self.hdr_due
        self.hdr_status = config.get(CSECT_SOURCE, 'action_status') or self.hdr_status

        self.mail_server = config.get(CSECT_EMAIL, 'server') or self.mail_server
        self.mail_port = config.get(CSECT_EMAIL, 'port') or self.mail_port
        self.mail_password = config.get(CSECT_EMAIL, 'password') or self.mail_password
        self.mail_from = config.get(CSECT_EMAIL, 'from') or self.mail_from
        self.mail_subject = config.get(CSECT_EMAIL, 'subject') or self.mail_subject
        self.mail_cc = self._to_list(config.get(CSECT_EMAIL, 'cc')) or self.mail_cc

        self.msg_preamble = config.get(CSECT_MSG, 'preamble') or self.msg_preamble
        self.msg_close = config.get(CSECT_MSG, 'close') or self.msg_close
        self.msg_table_headers = self._to_list(config.get(CSECT_MSG, 'columns')) or self.msg_table_headers
        avalues = self._to_list(config.get(CSECT_MSG, 'align'))
        if avalues:
            self.msg_table_align = {}
            for a in avalues:
                parts = [_.strip() for _ in a.split(':') if _.strip()]
                if len(parts) != 2:
                    raise ValueError(f"The {CSECT_MSG}/align option must be of the form 'header: align-value'")
                name = parts[0]
                align = parts[1]
                self.msg_table_align.update({name: align})

        self.expression = config.get(CSECT_SCHEDULE, 'expression') or self.expression
        self.period = config.get(CSECT_SCHEDULE, 'period') or self.period
        self.time_of_day = config.get(CSECT_SCHEDULE, 'time_of_day') or self.time_of_day
        self.days_of_week = self._to_list(config.get(CSECT_SCHEDULE, 'days_of_week')) or self.days_of_week
        self.days_of_month = self._to_list(config.get(CSECT_SCHEDULE, 'days_of_month')) or self.days_of_month
        self.error_out = self._as_bool(config.get(CSECT_SCHEDULE, 'error_out')) or self.error_out
        return

    def check_config(self) -> list[str]:
        """
        Insures all the "required" fields have been filled in.

        Returns a list with any errors.
        """
        errors = []
        if not self.tab_action:
            errors += ["Missing spreadsheet tab name for actions"]
        if not self.tab_user:
            errors += ["Missing spreadsheet tab name for users"]
        if not self.hdr_user:
            errors += ["Missing user/action user-id field"]
        if not self.hdr_email:
            errors += ["Missing user email field"]
        if not self.hdr_id:
            errors += ["Missing action identifier field"]
        if not self.hdr_due:
            errors += ["Missing action due date field"]
        if not self.hdr_status:
            errors += ["Missing action status field"]
        if not self.mail_server or not self.mail_port:
            errors += ["Missing mail server or port"]
        if not self.mail_from:
            errors += ["Missing mail from address"]
        if not self.mail_subject:
            errors += ["Missing mail subject"]
        if not self.msg_table_headers:
            errors += ["Missing message table headers"]
        # TODO: check that preamble and closing exist?
        return errors
