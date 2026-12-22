"""Expected, user-facing failures of the merger."""


class MergeBlockedError(Exception):
    """A blocking configuration, input, preflight, or output error."""


class ConfigError(MergeBlockedError):
    """Invalid configuration."""


class InputError(MergeBlockedError):
    """Invalid or unreadable input."""


class OutputError(MergeBlockedError):
    """Invalid output target or failed atomic write."""
