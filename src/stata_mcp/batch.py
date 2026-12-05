"""管理 Windows 隐藏批处理任务；仅控制本服务持有的子进程，不使用 COM。

任务证据保存在源 do 目录的 .stata-mcp/cache 下，历史 PID 不恢复控制权。
进程先在任务目录启动以隔离 Stata 默认批处理日志，包装 do 再切回源目录。
"""

from collections.abc import Callable
from datetime import datetime, timezone
from pathlib import Path
import re
import subprocess
import sys
import threading
from uuid import uuid4


# ==========================================
# 独立任务生命周期与持久化
# ==========================================

class BatchManager:
    """通过窄回调管理独立 Stata 进程和项目任务记录。"""

    def __init__(self, persist: Callable, load: Callable):
        """保存单条写入及任务映射读取回调，初始化内存表和任务锁。"""
        self.persist = persist
        self.load = load
        self.records: dict[str, dict] = {}
        self.processes: dict[str, subprocess.Popen] = {}
        self._lock = threading.RLock()

    def _save(self, record: dict, *, strict: bool = False) -> bool:
        """写入单条记录并返回是否成功；后台写入失败明确保留错误。"""
        try:
            self.persist(Path(record["registry_path"]), dict(record))
            return True
        except Exception as exc:
            if strict:
                raise
            if record["status"] in {"succeeded", "failed", "stopped"}:
                record["status"] = "unknown"
            record["message"] = f"任务记录持久化失败：{exc}"
            return False

    @staticmethod
    def _same_group(record: dict, registry_path: Path, source_do: Path, session_id: str) -> bool:
        """按项目和会话标签分组，空标签时使用源 do 路径。"""
        if record["registry_path"] != str(registry_path):
            return False
        if session_id:
            return record["session_id"] == session_id
        return not record["session_id"] and record["source_do"] == str(source_do)

    def submit(
        self, source_do: Path, executable: Path | None, session_id: str = ""
    ) -> dict:
        """预登记并异步启动任务；同项目同分组活动任务直接复用。"""
        source_do = Path(source_do).resolve()
        registry_path = source_do.parent / ".stata-mcp" / "cache" / "task_registry.json"
        with self._lock:
            self._load_history(registry_path)
            for record in self.records.values():
                if not self._same_group(record, registry_path, source_do, session_id):
                    continue
                if record.get("requires_manual_check", False):
                    return dict(record)
                if (
                    record["status"] in {"running", "stopping"}
                    and record["task_id"] in self.processes
                ):
                    exit_code = self.processes[record["task_id"]].poll()
                    if exit_code is None:
                        return dict(record)
                    self._finish(record["task_id"], exit_code)

            task_id = uuid4().hex
            task_dir = registry_path.parent / "tasks" / task_id
            record = {
                "task_id": task_id,
                "status": "running",
                "pid": None,
                "source_do": str(source_do),
                "log_path": str(task_dir / "output.log"),
                "registry_path": str(registry_path),
                "session_id": session_id,
                "started_at": datetime.now(timezone.utc).isoformat(),
                "finished_at": None,
                "process_exit_code": None,
                "stata_rc": None,
                "can_stop": False,
            }
            # 必须先落盘；registry 损坏时由回调抛错，不启动也不覆盖旧记录。
            self._save(record, strict=True)
            self.records[task_id] = record
            try:
                if sys.platform != "win32":
                    raise RuntimeError("隐藏批处理仅支持 Windows")
                if executable is None or not Path(executable).is_file():
                    raise ValueError("隐藏批处理需要有效的 STATA_EXE")
                if not source_do.is_file():
                    raise ValueError("源 do 文件不存在")
                # Stata 双引号不阻止宏展开；拒绝会改变包装脚本语义的路径字符。
                if any(character in source_do.as_posix() for character in ('"', "\n", "\r", "$", "`")):
                    raise ValueError("源 do 路径不能包含双引号、换行、美元符或反引号")
                task_dir.mkdir(parents=True, exist_ok=True)
                wrapper = task_dir / "wrapper.do"
                wrapper.write_text(self._wrapper(record), encoding="utf-8")
                startupinfo = subprocess.STARTUPINFO()
                startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                startupinfo.wShowWindow = subprocess.SW_HIDE
                # 默认 wrapper.log 留在任务目录；源脚本的相对路径仍相对源目录。
                process = subprocess.Popen(
                    [str(Path(executable).resolve()), "/e", "do", str(wrapper)],
                    cwd=task_dir,
                    startupinfo=startupinfo,
                    shell=False,
                )
            except Exception as exc:
                record.update(
                    status="failed",
                    finished_at=datetime.now(timezone.utc).isoformat(),
                    message=f"批处理启动失败：{exc}",
                )
                self._save(record)
                return dict(record)

            self.processes[task_id] = process
            record.update(pid=process.pid, can_stop=True)
            registered = self._save(record)
            monitor = threading.Thread(target=self._monitor, args=(task_id, process), daemon=True)
            try:
                monitor.start()
            except Exception as exc:
                record["message"] = f"后台监控启动失败，可显式查询或停止任务：{exc}"
                self._save(record)
            # 新进程与 PID 已成功登记，才替换同组旧日志；启动失败保留旧结果。
            if registered:
                self._cleanup_previous(record)
            return dict(record)

    def _cleanup_previous(self, current: dict) -> None:
        """新运行接替同组旧终态日志，只清理受管文件并保留历史状态。"""
        registry_path = Path(current["registry_path"])
        source_do = Path(current["source_do"])
        warnings = []
        for previous in self.records.values():
            if previous["task_id"] == current["task_id"]:
                continue
            if not self._same_group(previous, registry_path, source_do, current["session_id"]):
                continue
            if previous["status"] not in {"succeeded", "failed", "stopped"}:
                continue
            if previous.get("requires_manual_check") or previous.get("artifacts_cleaned"):
                continue
            # 确定终态之外，还必须没有本服务仍持有的进程，避免误删运行证据。
            if previous["task_id"] in self.processes:
                continue
            try:
                self._remove_managed_files(registry_path, previous)
            except (OSError, ValueError, RuntimeError) as exc:
                previous["cleanup_error"] = str(exc)
                warnings.append(f'{previous["task_id"]}: {exc}')
            else:
                previous.update(
                    artifacts_cleaned=True,
                    replaced_by_task_id=current["task_id"],
                )
                previous.pop("cleanup_error", None)
            try:
                # 清理元数据保存失败不改变旧任务的真实执行终态。
                self.persist(registry_path, dict(previous))
            except Exception as exc:
                warnings.append(f'{previous["task_id"]}: 清理记录保存失败：{exc}')
        if warnings:
            current["cleanup_warnings"] = warnings
            self._save(current)

    @staticmethod
    def _remove_managed_files(registry_path: Path, record: dict) -> None:
        """检查真实路径后仅删除固定产物，保留目录中的用户结果文件。"""
        task_id = record["task_id"]
        if not re.fullmatch(r"[0-9a-f]{32}", task_id):
            raise ValueError("任务 ID 非法，未清理旧产物")
        task_dir = registry_path.parent / "tasks" / task_id
        targets = [task_dir / name for name in (
            "wrapper.do", "wrapper.log", "completion.txt", "output.log",
        )]
        if Path(record["log_path"]) != task_dir / "output.log":
            raise ValueError("日志不在预期受管路径，未清理旧产物")
        # resolve 会解析祖先和目标上的 symlink/junction；路径改变即不删除。
        for path in [task_dir, *targets]:
            if path.resolve() != path:
                raise ValueError("受管路径存在链接或重定向，未清理旧产物")
            if path in targets and path.exists() and not path.is_file():
                raise ValueError("受管产物不是普通文件，未清理旧产物")
        for path in targets:
            path.unlink(missing_ok=True)
        # 仅移除空目录，不递归删除用户额外保存的数据或结果。
        if task_dir.is_dir() and not any(task_dir.iterdir()):
            task_dir.rmdir()

    @staticmethod
    def _wrapper(record: dict) -> str:
        """生成独立日志和完成凭据，立即保存源脚本的 Stata 返回码。"""
        source = Path(record["source_do"])
        log = Path(record["log_path"])
        completion = log.parent / "completion.txt"
        return "\n".join([
            "set more off",
            "capture log close mcp_batch",
            f'log using "{log.as_posix()}", text replace name(mcp_batch)',
            f'cd "{source.parent.as_posix()}"',
            f'capture noisily do "{source.as_posix()}"',
            "local mcp_rc = _rc",
            # 先关闭日志，再写完成文件；失败或提前 exit 均不能冒充完整完成。
            "capture log close mcp_batch",
            f'confirm file "{log.as_posix()}"',
            "tempname mcp_done",
            f'file open `mcp_done\' using "{completion.as_posix()}", write text replace',
            f'file write `mcp_done\' "{record["task_id"]}" _n "`mcp_rc\'" _n',
            "file close `mcp_done'",
            "exit, clear",
            "",
        ])

    def _finish(self, task_id: str, exit_code: int) -> None:
        """在锁内根据退出码及严格匹配的完成凭据确定终态。"""
        record = self.records[task_id]
        if record["status"] not in {"running", "stopping"}:
            return
        stopping = record["status"] == "stopping"
        log_path = Path(record["log_path"])
        completion = log_path.parent / "completion.txt"
        rc = None
        message = "缺少有效的任务完成凭据，无法确认 Stata 执行结果"
        try:
            proof = completion.read_bytes().decode("utf-8")
            match = re.fullmatch(re.escape(task_id) + r"\r?\n(0|[1-9][0-9]*)\r?\n", proof)
            if match:
                rc = int(match.group(1))
            else:
                message = "任务完成凭据格式或任务编号不匹配"
        except FileNotFoundError:
            pass
        except (OSError, UnicodeError) as exc:
            message = f"读取任务完成凭据失败：{exc}"

        status = "unknown"
        if rc is not None:
            if rc != 0:
                status = "failed"
                message = f"Stata 返回错误码 {rc}"
            elif exit_code != 0:
                message = "Stata 成功凭据与进程异常退出冲突"
            elif not log_path.is_file() or log_path.stat().st_size == 0:
                message = "任务日志缺失或为空，无法确认成功"
            else:
                status = "succeeded"
                message = "独立批处理已完成；内存不与 GUI 会话共享"
        elif stopping and not completion.exists():
            status = "stopped"
            message = "已确认本服务持有的批处理子进程退出；不会回滚已写文件"
        elif exit_code != 0:
            status = "failed"
            message = f"进程以非零退出码 {exit_code} 结束；{message}"
        record.update(
            status=status,
            process_exit_code=exit_code,
            stata_rc=rc,
            finished_at=datetime.now(timezone.utc).isoformat(),
            can_stop=False,
            message=message,
        )
        self.processes.pop(task_id, None)
        self._save(record)

    def _monitor(self, task_id: str, process: subprocess.Popen) -> None:
        """后台等待进程并更新终态，监控异常必须显式报告为未知。"""
        try:
            exit_code = process.wait()
            with self._lock:
                self._finish(task_id, exit_code)
        except Exception as exc:
            with self._lock:
                record = self.records[task_id]
                record.update(status="unknown", can_stop=False, message=f"后台监控失败：{exc}")
                self._save(record)

    # ==========================================
    # 查询、显式停止及历史记录
    # ==========================================

    def _load_history(self, registry_path: Path) -> None:
        """载入历史任务，未知归属的活动记录必须人工确认后才能另组运行。"""
        for key, saved in self.load(registry_path).items():
            if key in self.records:
                continue
            historical = dict(saved)
            historical["can_stop"] = False
            potentially_running = historical["status"] in {"running", "stopping"}
            if historical["status"] == "unknown" and not historical.get("finished_at"):
                potentially_running = True
            if potentially_running:
                historical.update(
                    status="unknown",
                    requires_manual_check=True,
                    message=(
                        "历史任务无本服务进程句柄，无法确认是否仍在运行；已阻止同组重复提交。"
                        "请人工确认旧任务已结束后，使用新的 session_id 提交；不能按旧 PID 停止。"
                    ),
                )
            self.records[key] = historical

    def task(self, action: str, task_id: str = "", project_path: str = "") -> dict | list:
        """合并已知任务及指定源目录历史，仅允许停止本服务持有的活动进程。"""
        if action not in {"list", "status", "stop"}:
            raise ValueError("action 必须为 list、status 或 stop")
        with self._lock:
            if project_path:
                registry = Path(project_path).resolve() / ".stata-mcp" / "cache" / "task_registry.json"
                self._load_history(registry)

            # 查询也处理已退出进程，避免停止请求抢在监控线程前覆盖自然终态。
            for key, process in list(self.processes.items()):
                if self.records[key]["status"] in {"running", "stopping"}:
                    exit_code = process.poll()
                    if exit_code is not None:
                        self._finish(key, exit_code)
            if action == "list":
                return [dict(record) for record in self.records.values()]
            if task_id not in self.records:
                raise ValueError(f"未找到任务：{task_id}")
            record = self.records[task_id]
            process = self.processes.get(task_id)
            if action == "stop" and record["status"] == "running" and process is not None:
                try:
                    process.terminate()
                except OSError as exc:
                    exit_code = process.poll()
                    if exit_code is not None:
                        self._finish(task_id, exit_code)
                    else:
                        record["message"] = f"停止请求失败，进程仍未确认退出：{exc}"
                        self._save(record)
                else:
                    record.update(status="stopping", message="已请求停止，等待子进程确认退出")
                    self._save(record)
            return dict(record)

    def shutdown(self) -> None:
        """服务退出不终止批处理；后台等待线程不阻止服务退出。"""
        return None
