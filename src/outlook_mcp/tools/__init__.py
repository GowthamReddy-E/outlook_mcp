"""Tool modules. Each module exposes `register(t: Registrar)`; add new ones to TOOLSETS."""

from mcp.server.mcpserver import MCPServer

from outlook_mcp.audit import AuditLog
from outlook_mcp.tools import calendars, contacts, insights, mail, system
from outlook_mcp.tools._common import Registrar

# Toolset name (used in OUTLOOK_TOOLSETS) -> module
TOOLSETS = {
    "insights": insights,
    "mail": mail,
    "calendar": calendars,
    "contacts": contacts,
    "system": system,
}

# Presets usable in OUTLOOK_TOOLSETS (can be mixed with group names)
PRESETS = {
    "assistant": ["insights", "mail", "calendar", "contacts"],
    "all": list(TOOLSETS),
}


def expand_toolsets(names: list[str]) -> list[str]:
    """Expand presets into group names, keeping order and dropping duplicates."""
    out: list[str] = []
    for n in names:
        for g in PRESETS.get(n, [n]):
            if g not in out:
                out.append(g)
    return out


def register_all(mcp: MCPServer, read_only: bool = True, toolsets: list[str] | None = None,
                 audit: AuditLog | None = None) -> None:
    t = Registrar(mcp, read_only, audit)
    for name, module in TOOLSETS.items():
        if not toolsets or name in toolsets:
            module.register(t)
