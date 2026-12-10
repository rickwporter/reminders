class RemindersException(Exception):
    """Base class for all Remdinders exceptions to allow catching one exception type."""
    pass


class MissingUser(RemindersException):
    """
    Simple wrapper to format a missing user correctly.
    """
    def __init__(self, username: str, record: str, row: str):
        message = f"Missing '{username}' on {record}, row={row}"
        super().__init__(message)


class AmbiguousUser(RemindersException):
    """
    Simple wrapper to format errors
    """
    def __init__(self, username: str, matches: list[str]):
        self.username = username
        self.matches = matches
        message = f"Ambiguous result for '{username}' matches: {', '.join(matches)}"
        super().__init__(message)
