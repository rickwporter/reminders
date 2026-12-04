from enum import Enum


#####################
# constants for program
class Format(str, Enum):
    HTML = 'html'
    JSON = 'json'
    CSV = 'csv'
    TEXT = 'text'


# what to do in interactive mode
class What(str, Enum):
    SKIP = 'skip'
    EMAIL = 'email'
    SHOW = 'show'
    EXIT = 'exit'
