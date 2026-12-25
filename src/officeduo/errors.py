"""What can go wrong. Every message says what is wrong and, where it can, what to do."""


def told(error: BaseException) -> str:
    """What an error from other code says, in one line, with its kind."""
    return " ".join(f"{type(error).__name__}: {error}".split()).rstrip(": ")


class OfficeError(Exception):
    """Something is wrong with a document, or with what was asked of it."""


class UnsafeFile(OfficeError):
    """The file could do harm when it is opened."""


class EngineError(OfficeError):
    """A program is missing, did not answer, or could not do what was asked."""


class SignatureWarning(UserWarning):
    """A signed document was changed, so its signature is void."""


class CopyWarning(UserWarning):
    """A text box was changed, and its copy for old programs says something else and was not."""


class PluginWarning(UserWarning):
    """Something that another package adds could not be loaded."""
