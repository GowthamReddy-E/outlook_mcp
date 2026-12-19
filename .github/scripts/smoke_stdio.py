"""Start the server exactly like an MCP client does (stdio) and check the handshake.

Usage: python .github/scripts/smoke_stdio.py <command> [args...]
Needs no Microsoft account: only the MCP handshake and the tool/prompt lists are checked.
"""

import asyncio
import os
import sys

from mcp import Client, StdioServerParameters

EXPECTED_READ_ONLY_TOOLS = 19
EXPECTED_PROMPTS = 3


async def main() -> None:
    env = {**os.environ, "OUTLOOK_CLIENT_ID": "00000000-0000-0000-0000-000000000000",
           "OUTLOOK_READ_ONLY": "true", "OUTLOOK_AUDIT_LOG": "off"}
    params = StdioServerParameters(command=sys.argv[1], args=sys.argv[2:], env=env)
    async with Client(params) as client:
        tools = (await client.list_tools()).tools
        prompts = (await client.list_prompts()).prompts
    print(f"{' '.join(sys.argv[1:])}: {len(tools)} tools, {len(prompts)} prompts")
    assert len(tools) == EXPECTED_READ_ONLY_TOOLS, len(tools)
    assert len(prompts) == EXPECTED_PROMPTS, len(prompts)


asyncio.run(main())
