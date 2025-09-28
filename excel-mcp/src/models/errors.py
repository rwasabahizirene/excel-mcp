from __future__ import annotations

from typing import Optional

class MCPError(Exception):
    code: str = "E_INTERNAL"

    def __init__(self, message: str = "", *, code: Optional[str] = None):
        super().__init__(message)
        if code:
            self.code = code
        self.message = message

    def to_dict(self) -> dict:
        return {"code": self.code, "message": self.message}


class E_AUTHZ(MCPError):
    code = "E_AUTHZ"


class E_NOT_FOUND(MCPError):
    code = "E_NOT_FOUND"


class E_SCHEMA(MCPError):
    code = "E_SCHEMA"


class E_CONFLICT(MCPError):
    code = "E_CONFLICT"


class E_CAPABILITY(MCPError):
    code = "E_CAPABILITY"


class E_RANGE(MCPError):
    code = "E_RANGE"


class E_LIMIT(MCPError):
    code = "E_LIMIT"


class E_IO(MCPError):
    code = "E_IO"


class E_TXN(MCPError):
    code = "E_TXN"


class E_ENGINE(MCPError):
    code = "E_ENGINE"


class E_INTERNAL(MCPError):
    code = "E_INTERNAL"
