from dataclasses import dataclass


class DocgenError(Exception):
    """The template, its data or the request can't be processed."""


@dataclass
class Issue:
    """A problem that did not stop generation. Mirrors the API's Issue schema."""

    message: str
    issue_type: str  # Type | Formatting | Select | NodeDoesNotExist | NodeNull | Verify
    tag: str = ""
    is_error: bool = False

    def to_dict(self):
        return {"Message": self.message, "IsError": self.is_error, "IsWarning": not self.is_error,
                "IssueType": self.issue_type, "Tag": self.tag}
