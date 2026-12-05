"""验证隐藏任务工具的分流、日志展示与 GUI 注册表隔离，不启动真实 Stata。"""

import asyncio
import json
from concurrent.futures import ThreadPoolExecutor
from types import SimpleNamespace

import pytest

from stata_mcp import server


# ==========================================
# 工具分流与默认兼容
# ==========================================

def test_cleaned_task_reports_replacement_without_reading_recreated_path(tmp_path):
    """历史日志已清理后，即使原路径出现新文件，也不能作为旧输出返回。"""
    log_path = tmp_path / "output.log"
    log_path.write_text("UNRELATED_NEW_OUTPUT", encoding="utf-8")
    result = server._format_batch_task({
        "task_id": "old-task",
        "status": "succeeded",
        "log_path": str(log_path),
        "artifacts_cleaned": True,
        "replaced_by_task_id": "new-task",
    })
    assert "旧日志及包装文件已由同组后续任务替换清理" in result
    assert "new-task" in result
    assert "UNRELATED_NEW_OUTPUT" not in result
    assert "日志尚未生成" not in result
    assert '"status": "succeeded"' in result


def test_tool_schema_defaults_to_gui_and_exposes_task_actions():
    """工具声明默认保留 GUI，并明确隐藏模式与任务操作。"""
    tools = {tool.name: tool for tool in asyncio.run(server.list_tools())}
    mode = tools["stata_run_dofile"].inputSchema["properties"]["execution_mode"]
    assert mode["default"] == "gui"
    assert mode["enum"] == ["gui", "batch_hidden"]
    actions = tools["stata_task"].inputSchema["properties"]["action"]["enum"]
    assert actions == ["list", "status", "stop"]


def test_default_dofile_still_uses_gui(monkeypatch, tmp_path):
    """省略执行模式时，保持原有 GUI 调用参数。"""
    source = tmp_path / "analysis.do"
    source.write_text("display 1", encoding="utf-8")
    observed = []

    def run_gui(*args):
        """记录 GUI 调用参数。"""
        observed.append(args)
        return "GUI output"

    monkeypatch.setattr(server, "_run_dofile_session", run_gui)
    result = asyncio.run(server.call_tool("stata_run_dofile", {"path": str(source)}))
    assert result[0].text == "GUI output"
    assert observed == [(str(source), "", "entry", "replace")]


def test_hidden_dofile_does_not_require_com_or_change_recent_gui(monkeypatch, tmp_path):
    """独立隐藏任务不进入 COM，会话及最近日志保持原样。"""
    source = tmp_path / "中文 analysis.do"
    source.write_text("display 1", encoding="utf-8")
    observed = []
    server.LAST_SESSION_KEY = "existing-gui"
    server.SESSION_REGISTRIES["existing-gui"] = "existing-registry"
    monkeypatch.setattr(server, "PYWIN32_READY", False)

    def submit(path, executable, session_id):
        """模拟独立任务提交。"""
        observed.append((path, executable, session_id))
        return {"task_id": "test-task", "status": "running"}

    def reject_gui(*args):
        """禁止隐藏任务连接 GUI。"""
        pytest.fail("batch must not connect to GUI")

    monkeypatch.setattr(server, "BATCH_MANAGER", SimpleNamespace(submit=submit))
    monkeypatch.setattr(server, "_run_dofile_session", reject_gui)
    result = asyncio.run(server.call_tool("stata_run_dofile", {
        "path": str(source), "execution_mode": "batch_hidden", "session_id": "analysis",
    }))
    assert observed == [(source.resolve(), server.STATA_EXE, "analysis")]
    assert '"task_id": "test-task"' in result[0].text
    assert server.LAST_SESSION_KEY == "existing-gui"
    assert server.SESSION_REGISTRIES == {"existing-gui": "existing-registry"}


def test_invalid_mode_is_rejected_before_execution(monkeypatch, tmp_path):
    """无效执行模式不会启动任何后端。"""
    source = tmp_path / "analysis.do"
    source.write_text("display 1", encoding="utf-8")
    result = asyncio.run(server.call_tool("stata_run_dofile", {
        "path": str(source), "execution_mode": "invalid",
    }))
    assert "仅支持 gui 或 batch_hidden" in result[0].text


# ==========================================
# 注册表与日志展示
# ==========================================

def test_batch_registry_preserves_sessions_and_other_tasks(tmp_path):
    """任务更新只替换对应条目，不覆盖 GUI 与其他任务。"""
    registry = tmp_path / "task_registry.json"
    initial = {"sessions": {"gui": {"status": "ready"}}, "tasks": {"old": {"status": "failed"}}}
    registry.write_text(json.dumps(initial), encoding="utf-8")
    server._persist_batch_task(registry, {"task_id": "new", "status": "running"})
    actual = json.loads(registry.read_text(encoding="utf-8"))
    assert actual["sessions"] == initial["sessions"]
    assert actual["tasks"]["old"] == initial["tasks"]["old"]
    assert actual["tasks"]["new"]["status"] == "running"
    assert server.LAST_SESSION_KEY is None


def test_parallel_gui_and_batch_registry_updates_preserve_both(tmp_path):
    """GUI 与批处理并发更新同一注册表时，不丢失任何条目。"""
    registry = tmp_path / "task_registry.json"

    def update(index):
        """分别写入会话与独立任务。"""
        server._update_task_registry(f"gui-{index}", registry, status="ready")
        server._persist_batch_task(registry, {"task_id": f"batch-{index}", "status": "running"})

    with ThreadPoolExecutor(max_workers=4) as pool:
        list(pool.map(update, range(12)))
    actual = json.loads(registry.read_text(encoding="utf-8"))
    assert len(actual["sessions"]) == 12
    assert len(actual["tasks"]) == 12


def test_batch_registry_does_not_overwrite_corrupt_records(tmp_path):
    """损坏的项目注册表必须保留供人工排查。"""
    registry = tmp_path / "task_registry.json"
    registry.write_text("broken json", encoding="utf-8")
    with pytest.raises(ValueError):
        server._persist_batch_task(registry, {"task_id": "new"})
    assert registry.read_text(encoding="utf-8") == "broken json"


def test_running_task_log_is_partial_and_truncated(monkeypatch, tmp_path):
    """运行中只能展示部分日志，截断不影响磁盘完整内容。"""
    log_path = tmp_path / "run.log"
    log_path.write_text("0123456789", encoding="utf-8")
    monkeypatch.setenv("STATA_MCP_MAX_OUTPUT_CHARS", "5")
    output = server._format_batch_task({"status": "running", "log_path": str(log_path)})
    assert "output (partial)" in output
    assert "output_truncated: true" in output
    assert "56789" in output
    assert log_path.read_text(encoding="utf-8") == "0123456789"


@pytest.mark.parametrize("action", ["status", "stop"])
def test_task_tool_forwards_explicit_action_without_gui(monkeypatch, action):
    """状态查询和显式停止只发送给任务管理器。"""
    observed = []

    def task(requested_action, task_id, project_path):
        """记录任务接口参数并返回任务快照。"""
        observed.append((requested_action, task_id, project_path))
        return {"task_id": task_id, "status": "running"}

    monkeypatch.setattr(server, "BATCH_MANAGER", SimpleNamespace(task=task))
    result = asyncio.run(server.call_tool("stata_task", {"action": action, "task_id": "owned-task"}))
    assert observed == [(action, "owned-task", "")]
    assert '"task_id": "owned-task"' in result[0].text
    assert server.LAST_SESSION_KEY is None


def test_task_tool_lists_without_reading_all_logs(monkeypatch):
    """列表展示任务信息，空列表也提供明确结果。"""
    monkeypatch.setattr(server, "BATCH_MANAGER", SimpleNamespace(task=lambda *args: []))
    result = asyncio.run(server.call_tool("stata_task", {"action": "list"}))
    assert result[0].text == "暂无隐藏批处理任务"
