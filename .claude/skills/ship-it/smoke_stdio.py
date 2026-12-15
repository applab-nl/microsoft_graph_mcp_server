"""Stdio smoke test for the MCP server, used by the project ship-it skill.

Starts the server, then sends one request at a time and waits for each reply:
initialize, tools/list, and a tools/call with bad arguments, which must come
back as an input-validation error. Makes no Microsoft Graph calls.

Usage: uv run python .claude/skills/ship-it/smoke_stdio.py
Exit code 0 means pass.
"""

import json
import subprocess
import sys

CMD = ["uv", "run", "-q", "microsoft-graph-mcp-server"]


def main() -> int:
    proc = subprocess.Popen(
        CMD,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )

    def call(msg_id, method, params=None):
        msg = {"jsonrpc": "2.0", "id": msg_id, "method": method}
        if params is not None:
            msg["params"] = params
        proc.stdin.write(json.dumps(msg) + "\n")
        proc.stdin.flush()
        while True:
            line = proc.stdout.readline()
            if not line:
                raise RuntimeError(f"server closed stdout before answering {method}")
            reply = json.loads(line)
            if reply.get("id") == msg_id:
                if "error" in reply:
                    raise RuntimeError(f"{method} returned error: {reply['error']}")
                return reply["result"]

    try:
        init = call(
            1,
            "initialize",
            {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "ship-it-smoke", "version": "0"},
            },
        )
        assert "tools" in init["capabilities"], f"no tools capability: {init}"
        proc.stdin.write(
            json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n"
        )
        proc.stdin.flush()

        tools = call(2, "tools/list")["tools"]
        assert tools, "tools/list returned no tools"

        bad = call(3, "tools/call", {"name": "auth", "arguments": {"action": 123}})
        text = bad["content"][0]["text"]
        assert bad.get("isError") is True, f"bad arguments not rejected: {bad}"
        assert "Input validation error" in text, f"unexpected error text: {text}"

        print(
            f"PASS: {init['serverInfo']['name']} {init['serverInfo']['version']}, "
            f"{len(tools)} tools, argument validation on"
        )
        return 0
    except Exception as exc:  # report any failure as a plain FAIL line
        print(f"FAIL: {exc}")
        return 1
    finally:
        proc.stdin.close()
        try:
            proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            proc.kill()


if __name__ == "__main__":
    sys.exit(main())
