"""优先从 src 导入待测包，并在测试之间隔离 MCP 会话状态。"""

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
# editable 安装可能已把 src 放在较后位置；必须优先于根目录同名兼容脚本。
if str(SRC) in sys.path:
    sys.path.remove(str(SRC))
sys.path.insert(0, str(SRC))


@pytest.fixture(autouse=True)
def reset_server_state():
    """隔离各测试的 GUI 状态，测试中不启动真实 Stata 进程。"""
    from stata_mcp import server

    server.SESSIONS.clear()
    server.SESSION_REGISTRIES.clear()
    server.KNOWN_REGISTRY_PATHS.clear()
    server.LAST_SESSION_KEY = None
    server.STATA_ERROR = ""
    yield
    server.SESSIONS.clear()
    server.SESSION_REGISTRIES.clear()
    server.KNOWN_REGISTRY_PATHS.clear()
    server.LAST_SESSION_KEY = None
    server.STATA_ERROR = ""
