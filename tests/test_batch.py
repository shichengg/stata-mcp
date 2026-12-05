"""用模拟子进程验证隐藏批处理证据、隔离和生命周期，不启动真实 Stata。"""

from copy import deepcopy
from pathlib import Path
import threading
from types import SimpleNamespace

import pytest

from stata_mcp import batch
from stata_mcp.batch import BatchManager


# ==========================================
# 模拟进程与回调
# ==========================================

class FakeProcess:
    """以事件控制退出，不依赖定时等待或真实系统进程。"""

    def __init__(self, pid: int):
        """初始化进程编号、退出事件和停止调用记录。"""
        self.pid = pid
        self.returncode = None
        self.done = threading.Event()
        self.terminate_calls = 0
        self.terminate_error = None
        self.wait_error = None

    def wait(self):
        """阻塞到测试显式释放进程，并模拟等待失败。"""
        assert self.done.wait(5), "测试未释放模拟进程"
        if self.wait_error:
            raise self.wait_error
        return self.returncode

    def poll(self):
        """返回测试设定的退出码。"""
        return self.returncode

    def terminate(self):
        """只登记停止请求，不虚构已经退出。"""
        self.terminate_calls += 1
        if self.terminate_error:
            raise self.terminate_error

    def exit(self, code=0):
        """设置退出码并释放后台监控线程。"""
        self.returncode = code
        self.done.set()


@pytest.fixture
def env(tmp_path, monkeypatch):
    """构造隔离项目、内存持久化和可回收的真实 daemon 监控线程。"""
    source = tmp_path / "中文 project" / "analysis.do"
    source.parent.mkdir()
    source.write_text('display "hello"\n', encoding="utf-8")
    executable = tmp_path / "Stata MP.exe"
    executable.touch()
    storage = {}
    launches = []
    threads = []
    thread_class = threading.Thread

    def persist(registry_path, record):
        """模拟只更新单任务且保留项目其他记录的事务回调。"""
        assert isinstance(registry_path, Path)
        storage.setdefault(registry_path, {})[record["task_id"]] = deepcopy(record)

    def load(registry_path):
        """返回指定 registry 的 tasks 映射副本。"""
        return deepcopy(storage.get(registry_path, {}))

    def popen(args, **kwargs):
        """记录启动参数并确认进程创建前任务已经持久化。"""
        task_id = Path(args[-1]).parent.name
        assert any(task_id in tasks for tasks in storage.values())
        process = FakeProcess(100 + len(launches))
        launches.append((args, kwargs, process))
        return process

    def thread(*args, **kwargs):
        """保留监控线程以便测试结束时显式回收。"""
        result = thread_class(*args, **kwargs)
        threads.append(result)
        return result

    monkeypatch.setattr(batch.sys, "platform", "win32")
    monkeypatch.setattr(batch.subprocess, "STARTUPINFO", SimpleNamespace, raising=False)
    # SimpleNamespace 没有 Windows 默认字段，提供最小真实接口。
    def startupinfo():
        """模拟 Windows 隐藏窗口启动参数。"""
        return SimpleNamespace(dwFlags=0, wShowWindow=1)

    monkeypatch.setattr(batch.subprocess, "STARTUPINFO", startupinfo)
    monkeypatch.setattr(batch.subprocess, "STARTF_USESHOWWINDOW", 1, raising=False)
    monkeypatch.setattr(batch.subprocess, "SW_HIDE", 0, raising=False)
    monkeypatch.setattr(batch.subprocess, "Popen", popen)
    monkeypatch.setattr(batch.threading, "Thread", thread)
    manager = BatchManager(persist, load)
    result = SimpleNamespace(
        manager=manager, source=source, executable=executable,
        storage=storage, launches=launches, threads=threads,
    )
    yield result
    for _, _, process in launches:
        process.exit(1)
    for monitor in threads:
        monitor.join(5)
        assert not monitor.is_alive()


def complete(env, record, rc=0, exit_code=0, *, proof=None, log=True):
    """写入测试凭据并等待对应后台线程完成。"""
    log_path = Path(record["log_path"])
    if log:
        log_path.write_text("partial output\nr(999); user display only\n", encoding="utf-8")
    if proof is None:
        proof = f'{record["task_id"]}\n{rc}\n'
    (log_path.parent / "completion.txt").write_text(proof, encoding="utf-8")
    index = next(i for i, launch in enumerate(env.launches) if launch[2].pid == record["pid"])
    env.launches[index][2].exit(exit_code)
    env.threads[index].join(5)
    assert not env.threads[index].is_alive()
    return env.manager.task("status", record["task_id"])


# ==========================================
# 启动隔离与完成证据
# ==========================================

def test_success_launch_and_wrapper(env):
    """成功需三类证据，启动参数隐藏且日志不会污染源目录。"""
    original = env.source.read_bytes()
    record = env.manager.submit(env.source, env.executable, "group")
    args, options, _ = env.launches[0]
    assert args[:3] == [str(env.executable.resolve()), "/e", "do"]
    wrapper = Path(args[-1])
    assert options["shell"] is False
    assert options["startupinfo"].dwFlags & 1
    assert options["startupinfo"].wShowWindow == 0
    assert options["cwd"] == wrapper.parent
    assert wrapper.parent == env.source.parent / ".stata-mcp" / "cache" / "tasks" / record["task_id"]
    text = wrapper.read_text(encoding="utf-8")
    assert f'cd "{env.source.parent.as_posix()}"' in text
    assert f'capture noisily do "{env.source.as_posix()}"\nlocal mcp_rc = _rc' in text
    assert "file write `mcp_done'" in text
    assert '"`mcp_rc\'" _n' in text
    assert record["task_id"] in text
    assert 'name(mcp_batch)' in text
    assert env.threads[0].daemon
    assert "server" not in batch.__dict__
    assert not any("com" in name.lower() for name in batch.__dict__ if name.lower().startswith("win32"))
    result = complete(env, record)
    assert result["status"] == "succeeded"
    assert result["process_exit_code"] == result["stata_rc"] == 0
    assert result["finished_at"]
    assert not result["can_stop"]
    assert not env.manager.processes
    assert env.source.read_bytes() == original
    assert not (env.source.parent / "wrapper.log").exists()
    assert env.storage[Path(record["registry_path"])][record["task_id"]] == result


@pytest.mark.parametrize("rc,exit_code,status", [(198, 0, "failed"), (601, 1, "failed"), (0, 1, "unknown")])
def test_stata_error_and_conflict(env, rc, exit_code, status):
    """可信非零 Stata 返回码失败，成功与异常退出冲突则未知。"""
    record = env.manager.submit(env.source, env.executable)
    assert complete(env, record, rc, exit_code)["status"] == status


@pytest.mark.parametrize("proof", ["wrong\n0\n", "{id}\n0\nextra\n", "{id}\n-1\n", "{id}\n0", "{id}\n00\n", "{id}\n0.0\n", ""])
def test_invalid_completion(env, proof):
    """完成文件必须精确匹配本任务及规范整数，不接受部分或额外内容。"""
    record = env.manager.submit(env.source, env.executable)
    result = complete(env, record, proof=proof.replace("{id}", record["task_id"]))
    assert result["status"] == "unknown"
    assert result["stata_rc"] is None


@pytest.mark.parametrize("exit_code", [0, 9])
def test_missing_completion(env, exit_code):
    """提前退出或无完成文件不能依靠进程码报告成功。"""
    record = env.manager.submit(env.source, env.executable)
    env.launches[0][2].exit(exit_code)
    env.threads[0].join(5)
    assert env.manager.task("status", record["task_id"])["status"] == ("unknown" if exit_code == 0 else "failed")


def test_missing_log(env):
    """成功凭据与正常退出仍不足以替代任务日志。"""
    record = env.manager.submit(env.source, env.executable)
    assert complete(env, record, log=False)["status"] == "unknown"


def test_running_log_and_snapshot_copy(env):
    """运行中暴露独立日志路径，返回快照不会改变内部记录。"""
    record = env.manager.submit(env.source, env.executable)
    Path(record["log_path"]).write_text("partial", encoding="utf-8")
    record["status"] = "bad"
    result = env.manager.task("status", record["task_id"])
    assert result["status"] == "running"
    assert Path(result["log_path"]).read_text(encoding="utf-8") == "partial"


@pytest.mark.parametrize("kind", ["missing_exe", "missing_source", "platform", "popen"])
def test_launch_failure(env, monkeypatch, kind):
    """配置及进程创建失败均返回可持久化 failed 记录，不回退 COM。"""
    executable = env.executable
    if kind == "missing_exe":
        executable = None
    elif kind == "missing_source":
        env.source.unlink()
    elif kind == "platform":
        monkeypatch.setattr(batch.sys, "platform", "linux")
    else:
        def fail(*args, **kwargs):
            """模拟系统拒绝创建进程。"""
            raise OSError("launch denied")
        monkeypatch.setattr(batch.subprocess, "Popen", fail)
    record = env.manager.submit(env.source, executable)
    assert record["status"] == "failed"
    assert record["pid"] is None
    assert record["finished_at"]
    assert not record["can_stop"]
    assert not env.launches


def test_registry_failure_prevents_launch(env):
    """预登记失败直接报错，不能用空表掩盖损坏 registry。"""
    def fail(registry_path, record):
        """模拟事务拒绝覆盖损坏文件。"""
        raise ValueError("corrupt registry")
    env.manager.persist = fail
    with pytest.raises(ValueError, match="corrupt"):
        env.manager.submit(env.source, env.executable)
    assert not env.launches
    assert not env.manager.records


def test_monitor_and_persistence_errors(env):
    """后台等待或持久化错误必须显式可见，不能静默误报成功。"""
    record = env.manager.submit(env.source, env.executable)
    env.launches[0][2].wait_error = RuntimeError("wait failed")
    env.launches[0][2].exit()
    env.threads[0].join(5)
    result = env.manager.task("status", record["task_id"])
    assert result["status"] == "unknown"
    assert "wait failed" in result["message"]
    other = env.manager.submit(env.source, env.executable, "other")
    def fail(registry_path, record):
        """模拟完成时的磁盘写入失败。"""
        raise OSError("disk full")
    env.manager.persist = fail
    result = complete(env, other)
    assert result["status"] == "unknown"
    assert "disk full" in result["message"]


# ==========================================
# 分组、显式停止、历史与退出竞态
# ==========================================

def test_groups_projects_and_unique_logs(env):
    """空标签按源文件分组，显式标签按项目隔离，每次运行日志唯一。"""
    first = env.manager.submit(env.source, env.executable)
    assert env.manager.submit(env.source, env.executable)["task_id"] == first["task_id"]
    second_source = env.source.with_name("second.do")
    second_source.touch()
    second = env.manager.submit(second_source, env.executable)
    group = env.manager.submit(env.source, env.executable, "shared")
    assert env.manager.submit(second_source, env.executable, "shared")["task_id"] == group["task_id"]
    project = env.source.parent / "different" / "third.do"
    project.parent.mkdir()
    project.touch()
    different = env.manager.submit(project, env.executable, "shared")
    assert len({first["task_id"], second["task_id"], group["task_id"], different["task_id"]}) == 4
    complete(env, first)
    rerun = env.manager.submit(env.source, env.executable)
    assert rerun["log_path"] != first["log_path"]
    assert not Path(first["log_path"]).parent.exists()
    assert Path(second["log_path"]).parent.exists()
    assert Path(group["log_path"]).parent.exists()
    assert Path(different["log_path"]).parent.exists()
    assert env.manager.task("status", first["task_id"])["artifacts_cleaned"] is True
    assert len({r["log_path"] for r in env.manager.task("list")}) == 5


def test_stop_waits_for_exit_and_is_idempotent(env):
    """停止只调用持有的子进程，未退出前保持 stopping。"""
    record = env.manager.submit(env.source, env.executable)
    process = env.launches[0][2]
    result = env.manager.task("stop", record["task_id"])
    assert result["status"] == "stopping"
    assert result["finished_at"] is None
    env.manager.task("stop", record["task_id"])
    assert process.terminate_calls == 1
    process.exit(1)
    env.threads[0].join(5)
    result = env.manager.task("stop", record["task_id"])
    assert result["status"] == "stopped"
    assert not result["can_stop"]
    assert process.terminate_calls == 1


def test_stop_natural_exit_race(env):
    """进程已自然完成时，即使监控尚未取得锁也不覆盖真实结果。"""
    record = env.manager.submit(env.source, env.executable)
    log = Path(record["log_path"])
    log.write_text("completed output", encoding="utf-8")
    (log.parent / "completion.txt").write_text(f'{record["task_id"]}\n0\n', encoding="utf-8")
    with env.manager._lock:
        env.launches[0][2].exit()
        result = env.manager.task("stop", record["task_id"])
    assert result["status"] == "succeeded"
    assert env.launches[0][2].terminate_calls == 0


def test_stop_completion_race_preserves_evidence(env):
    """停止请求与真实完成竞争时优先保留完整的执行证据。"""
    record = env.manager.submit(env.source, env.executable)
    env.manager.task("stop", record["task_id"])
    assert complete(env, record)["status"] == "succeeded"


def test_stop_failure_and_exit_race(env):
    """停止失败不宣称停止，若句柄实际已退出则保存自然结果。"""
    record = env.manager.submit(env.source, env.executable)
    process = env.launches[0][2]
    process.terminate_error = OSError("denied")
    result = env.manager.task("stop", record["task_id"])
    assert result["status"] == "running"
    assert "denied" in result["message"]
    assert result["can_stop"]

    def exited_terminate():
        """模拟 poll 与 terminate 之间进程自然退出。"""
        process.exit(0)
        raise OSError("already exited")
    process.terminate = exited_terminate
    result = env.manager.task("stop", record["task_id"])
    assert result["status"] == "unknown"
    assert result["process_exit_code"] == 0


@pytest.mark.parametrize("status", ["running", "stopping", "succeeded", "failed", "stopped"])
def test_history_never_kills_pid(env, status):
    """历史活动任务无句柄即未知，终态原样保留，绝不按 PID 杀进程。"""
    own = env.manager.submit(env.source, env.executable)
    registry = Path(own["registry_path"])
    old = dict(own, task_id="old", pid=987654, status=status)
    env.storage[registry]["old"] = old
    other_manager = BatchManager(env.manager.persist, env.manager.load)
    result = other_manager.task("list", project_path=str(env.source.parent))
    assert len(result) == 2
    historical = other_manager.task("stop", "old")
    assert historical["status"] == ("unknown" if status in {"running", "stopping"} else status)
    assert not historical["can_stop"]
    assert not other_manager.processes
    assert env.launches[0][2].terminate_calls == 0
    # 同一 manager 合并历史不会替换自己持有的活动任务。
    env.manager.task("list", project_path=str(env.source.parent))
    assert env.manager.task("status", own["task_id"])["status"] == "running"


def test_shutdown_does_not_kill(env):
    """服务关闭只返回，不结束独立批处理。"""
    env.manager.submit(env.source, env.executable)
    assert env.manager.shutdown() is None
    assert env.launches[0][2].terminate_calls == 0
    assert env.launches[0][2].poll() is None


def test_invalid_requests(env):
    """未知操作与缺失任务明确报错，不触发进程操作。"""
    with pytest.raises(ValueError, match="action"):
        env.manager.task("restart")
    with pytest.raises(ValueError, match="未找到"):
        env.manager.task("status", "missing")


@pytest.mark.parametrize("character", ["$", "`"])
def test_stata_macro_path_rejected(env, character):
    """不允许路径中的宏字符被 Stata 在双引号内展开。"""
    source = env.source.with_name(f"unsafe{character}.do")
    source.touch()
    result = env.manager.submit(source, env.executable)
    assert result["status"] == "failed"
    assert "路径不能包含" in result["message"]
    assert not env.launches


def test_empty_log_is_not_success(env):
    """脚本截断或关闭日志后，空日志不能作为成功证据。"""
    record = env.manager.submit(env.source, env.executable)
    Path(record["log_path"]).touch()
    assert complete(env, record, log=False)["status"] == "unknown"


def test_duplicate_submit_after_exit_before_monitor(env):
    """同组进程已退出但监控尚未更新时，新提交不能复用旧任务。"""
    first = env.manager.submit(env.source, env.executable)
    with env.manager._lock:
        env.launches[0][2].exit(0)
        second = env.manager.submit(env.source, env.executable)
    assert first["task_id"] != second["task_id"]
    assert env.manager.task("status", first["task_id"])["status"] == "unknown"


def test_unreadable_completion_is_unknown(env):
    """完成路径不可读时明确给出凭据读取异常，不报告停止或成功。"""
    record = env.manager.submit(env.source, env.executable)
    completion = Path(record["log_path"]).parent / "completion.txt"
    completion.mkdir()
    env.launches[0][2].exit(0)
    env.threads[0].join(5)
    result = env.manager.task("status", record["task_id"])
    assert result["status"] == "unknown"
    assert "读取任务完成凭据失败" in result["message"]


def test_stopping_invalid_evidence_with_abnormal_exit(env):
    """停止竞争时损坏凭据不能证明成功，非零退出仍可确认失败。"""
    record = env.manager.submit(env.source, env.executable)
    env.manager.task("stop", record["task_id"])
    assert complete(env, record, proof="invalid", exit_code=1)["status"] == "failed"


@pytest.mark.parametrize("session_id", ["", "overnight"])
@pytest.mark.parametrize("query_first", [False, True])
def test_restart_blocks_same_group_with_unverified_process(env, session_id, query_first):
    """重启后旧任务是否运行未知时，不静默重复启动同组任务。"""
    original = env.manager.submit(env.source, env.executable, session_id)
    restarted = BatchManager(env.manager.persist, env.manager.load)
    if query_first:
        restarted.task("status", original["task_id"], str(env.source.parent))
    result = restarted.submit(env.source, env.executable, session_id)
    assert result["task_id"] == original["task_id"]
    assert result["status"] == "unknown"
    assert result["requires_manual_check"] is True
    assert not result["can_stop"]
    assert len(env.launches) == 1
    repeated = restarted.submit(env.source, env.executable, session_id)
    assert repeated["task_id"] == original["task_id"]
    assert len(env.launches) == 1
    restarted.task("stop", original["task_id"])
    assert env.launches[0][2].terminate_calls == 0
    replacement = restarted.submit(env.source, env.executable, "confirmed-new-run")
    assert replacement["task_id"] != original["task_id"]
    assert len(env.launches) == 2


def test_restart_allows_new_run_after_verified_completion(env):
    """旧任务已明确完成时，重启后可以正常提交下一次运行。"""
    original = env.manager.submit(env.source, env.executable, "overnight")
    complete(env, original)
    restarted = BatchManager(env.manager.persist, env.manager.load)
    replacement = restarted.submit(env.source, env.executable, "overnight")
    assert replacement["task_id"] != original["task_id"]
    assert replacement["status"] == "running"
    assert len(env.launches) == 2
    assert not Path(original["log_path"]).exists()
    historical = restarted.task("status", original["task_id"])
    assert historical["status"] == "succeeded"
    assert historical["artifacts_cleaned"] is True
    assert historical["replaced_by_task_id"] == replacement["task_id"]


@pytest.mark.parametrize("status", ["succeeded", "failed", "stopped"])
def test_new_run_cleans_old_terminal_artifacts_only(env, status):
    """同组新运行清理确定终态的四种产物，但保留用户结果和状态。"""
    original = env.manager.submit(env.source, env.executable, "shared")
    complete(env, original, rc=198 if status == "failed" else 0)
    previous = env.manager.records[original["task_id"]]
    previous["status"] = status
    folder = Path(original["log_path"]).parent
    (folder / "wrapper.log").write_text("batch log", encoding="utf-8")
    user_result = folder / "user-results.csv"
    user_result.write_text("keep me", encoding="utf-8")
    other_source = env.source.with_name("followup.do")
    other_source.touch()
    replacement = env.manager.submit(other_source, env.executable, "shared")
    for name in ("output.log", "wrapper.log", "wrapper.do", "completion.txt"):
        assert not (folder / name).exists()
    assert user_result.read_text(encoding="utf-8") == "keep me"
    historical = env.manager.task("status", original["task_id"])
    assert historical["status"] == status
    assert historical["artifacts_cleaned"] is True
    assert historical["replaced_by_task_id"] == replacement["task_id"]
    assert historical["log_path"] == original["log_path"]


@pytest.mark.parametrize("failure", ["invalid-executable", "popen", "pid-save"])
def test_unsuccessful_new_registration_preserves_old_log(env, monkeypatch, failure):
    """无效提交、启动失败和 PID 落盘失败均不能清理旧结果。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    executable = env.executable
    if failure == "invalid-executable":
        executable = None
    elif failure == "popen":
        def fail_popen(*args, **kwargs):
            """模拟新进程创建失败。"""
            raise OSError("cannot launch")
        monkeypatch.setattr(batch.subprocess, "Popen", fail_popen)
    else:
        original_persist = env.manager.persist

        def fail_pid_save(registry, record):
            """只拒绝新任务 PID 登记，预登记仍成功。"""
            if record["task_id"] != original["task_id"] and record["pid"] is not None:
                raise OSError("cannot persist PID")
            original_persist(registry, record)

        env.manager.persist = fail_pid_save
    env.manager.submit(env.source, executable)
    assert Path(original["log_path"]).is_file()
    assert not env.manager.records[original["task_id"]].get("artifacts_cleaned")


def test_unknown_finished_task_keeps_evidence(env):
    """即使进程已退出，unknown 任务也保留原始证据供排查。"""
    original = env.manager.submit(env.source, env.executable)
    result = complete(env, original, proof="invalid proof")
    assert result["status"] == "unknown"
    replacement = env.manager.submit(env.source, env.executable)
    assert replacement["task_id"] != original["task_id"]
    assert Path(original["log_path"]).is_file()
    assert not env.manager.records[original["task_id"]].get("artifacts_cleaned")


def test_cleanup_failure_is_reported_without_changing_execution_status(env, monkeypatch):
    """文件被占用时不宣称清理成功，也不改变旧任务执行终态。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    unlink = Path.unlink
    old_log = Path(original["log_path"])

    def fail_old_log(path, *args, **kwargs):
        """模拟旧日志仍被其他程序占用。"""
        if path == old_log:
            raise PermissionError("log is busy")
        return unlink(path, *args, **kwargs)

    monkeypatch.setattr(Path, "unlink", fail_old_log)
    replacement = env.manager.submit(env.source, env.executable)
    historical = env.manager.task("status", original["task_id"])
    assert historical["status"] == "succeeded"
    assert not historical.get("artifacts_cleaned")
    assert "log is busy" in historical["cleanup_error"]
    assert replacement["cleanup_warnings"]
    assert old_log.exists()


def test_cleanup_rejects_unmanaged_log_path(env):
    """历史日志路径被改成用户文件时，清理必须拒绝。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    user_file = env.source.parent / "user.log"
    user_file.write_text("keep", encoding="utf-8")
    env.manager.records[original["task_id"]]["log_path"] = str(user_file)
    replacement = env.manager.submit(env.source, env.executable)
    assert replacement["cleanup_warnings"]
    assert user_file.read_text(encoding="utf-8") == "keep"
    assert Path(original["log_path"]).exists()


def test_cleanup_rejects_resolved_path_redirect(env, monkeypatch):
    """目录解析到其他位置时，旧产物完全不删除。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    folder = Path(original["log_path"]).parent
    resolve = Path.resolve

    def redirect(path, *args, **kwargs):
        """模拟 symlink 或 junction 的解析结果。"""
        if path == folder:
            return folder.parent / "outside"
        return resolve(path, *args, **kwargs)

    monkeypatch.setattr(Path, "resolve", redirect)
    replacement = env.manager.submit(env.source, env.executable)
    assert replacement["cleanup_warnings"]
    assert (folder / "wrapper.do").exists()
    assert Path(original["log_path"]).exists()


@pytest.mark.parametrize("status", ["running", "stopping", "unknown"])
def test_cleanup_never_removes_protected_task_states(env, status):
    """运行中、停止中和未知状态都不因后续任务清理证据。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    previous = env.manager.records[original["task_id"]]
    previous["status"] = status
    current = dict(previous, task_id="f" * 32)
    env.manager._cleanup_previous(current)
    assert Path(original["log_path"]).is_file()
    assert not previous.get("artifacts_cleaned")


def test_cleanup_never_uses_invalid_task_id(env):
    """历史记录不能通过任务 ID 穿越到用户目录。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    forged = dict(original, task_id="../../user-folder")
    with pytest.raises(ValueError, match="任务 ID 非法"):
        env.manager._remove_managed_files(Path(original["registry_path"]), forged)
    assert env.source.read_text(encoding="utf-8") == 'display "hello"\n'
    assert Path(original["log_path"]).is_file()


def test_cleanup_metadata_failure_preserves_original_execution_result(env):
    """清理记录落盘失败只提示警告，不把原成功执行改成未知。"""
    original = env.manager.submit(env.source, env.executable)
    complete(env, original)
    persist = env.manager.persist

    def fail_cleanup_metadata(registry, record):
        """只拒绝旧任务的清理标记写入。"""
        if record["task_id"] == original["task_id"] and record.get("artifacts_cleaned"):
            raise OSError("cleanup metadata busy")
        persist(registry, record)

    env.manager.persist = fail_cleanup_metadata
    replacement = env.manager.submit(env.source, env.executable)
    assert "cleanup metadata busy" in replacement["cleanup_warnings"][0]
    previous = env.manager.task("status", original["task_id"])
    assert previous["status"] == "succeeded"
    assert previous["artifacts_cleaned"] is True
    assert not Path(original["log_path"]).exists()


def test_crlf_completion_is_valid(env):
    """Stata 在 Windows 写入的 CRLF 完成文件能够严格识别。"""
    record = env.manager.submit(env.source, env.executable)
    log = Path(record["log_path"])
    log.write_text("output", encoding="utf-8")
    (log.parent / "completion.txt").write_bytes(f'{record["task_id"]}\r\n0\r\n'.encode("utf-8"))
    env.launches[0][2].exit(0)
    env.threads[0].join(5)
    assert env.manager.task("status", record["task_id"])["status"] == "succeeded"
