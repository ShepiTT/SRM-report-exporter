"""SRM MCP 控制台入口，使用 UTF-8 stdio。"""
from __future__ import annotations

import sys


def main() -> int:
    args = sys.argv[1:]
    if not args:
        detail = "summary"
    elif len(args) == 2 and args[0] == "--detail" and args[1] in ("summary", "full"):
        detail = args[1]
    else:
        print("参数有误。用法：SRMReportMCP.exe [--detail summary|full]", file=sys.stderr)
        return 2
    if sys.stdin.isatty():
        print("这是给 AI 客户端用的 MCP 服务，请在 AI 客户端里配置，不需要直接打开。按回车退出。")
        try:
            input()
        except (EOFError, KeyboardInterrupt):
            pass
        return 0

    source, sink = sys.stdin.buffer, sys.stdout.buffer
    sys.stdout = sys.stderr
    from mcp_server import Server

    Server(detail).serve(source, sink)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
