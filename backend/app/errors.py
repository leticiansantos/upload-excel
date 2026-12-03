"""API error type rendered as {"error": {"code", "message", "details"}} (see api-contract.md)."""
from __future__ import annotations

from typing import Any, Optional


class ApiError(Exception):
    def __init__(self, status_code: int, code: str, message: str, details: Optional[dict[str, Any]] = None):
        super().__init__(message)
        self.status_code = status_code
        self.code = code
        self.message = message  # pt-BR, user-facing
        self.details = details or {}

    def body(self) -> dict:
        return {"error": {"code": self.code, "message": self.message, "details": self.details}}
