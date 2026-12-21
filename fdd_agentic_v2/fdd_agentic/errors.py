"""What a tool raises when it will not do what it was asked, and the one way an account name is resolved. Kept apart from the registry so the modules
that read a workbook can refuse a request without importing the runtime."""
from __future__ import annotations

from typing import Any, Dict, Optional


class ToolError(Exception):
    """A refusal the caller can read: a code, a sentence, and whatever helps the next request be right (the accounts that exist, the sheets there are)."""

    def __init__(self, code: str, message: str, data: Optional[Dict[str, Any]] = None):
        super().__init__(message)
        self.code, self.message, self.data = code, message, data or {}


def resolve_account(session: Any, name: Any) -> str:
    """The session's account for a name as a model or a person wrote it. One account or a refusal that lists the candidates; never a guess."""
    key = session.resolve_account(str(name or ""))
    if key is None:
        wanted = str(name or "").strip().lower()
        choices = [k for k in session.contracts if wanted and wanted in k.lower()][:8]
        raise ToolError("UNKNOWN_ACCOUNT", f"no single account matches {name!r}", {"accounts": choices or list(session.contracts)[:40]})
    return key
