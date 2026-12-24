"""User-facing errors for Sheetwright."""


class SheetwrightError(Exception):
    """Something could not be done; the message is safe to show to the user."""


class ConflictError(SheetwrightError):
    """Input needs a decision from the user before it can be applied."""

    def __init__(self, message: str, issues: list[str] | None = None) -> None:
        super().__init__(message)
        self.issues = issues or []
