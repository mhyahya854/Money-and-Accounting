"""Concurrency-safe cross-process and cross-thread execution lock (`locking.py`).

Audit Round 2 fix (Sections 1, 3, 6, 8, 9):
- Replaces non-atomic check-then-replace locking with atomic `O_CREAT | O_EXCL` file
  creation so two concurrent OS processes can never acquire the lock simultaneously.
- Tracks lock ownership per `(resolved_lock_path, thread_id)` so two concurrent threads
  inside the same Python process properly mutually exclude each other while nested calls
  on the SAME thread remain safely re-entrant.
- Uses atomic rename-before-unlink when reclaiming stale locks left by crashed processes
  so racing contenders can never unlink a live lock created by another operator.
"""

from __future__ import annotations

import json
import os
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Dict, Optional, Tuple


class ConcurrencyLockError(RuntimeError):
    """Raised when another operator holds the execution lock."""


_PROCESS_LOCK = threading.Lock()
# Maps normalized lock_path -> (owner_thread_id, reentrant_depth, owner_token)
_HELD_LOCKS: Dict[str, Tuple[int, int, str]] = {}


def _parse_pid_safe(raw_pid: object) -> Optional[int]:
    """Parse a positive integer PID from lock JSON, returning None if malformed/non-numeric."""
    if isinstance(raw_pid, bool) or raw_pid is None:
        return None
    if isinstance(raw_pid, int):
        return raw_pid if raw_pid > 0 else None
    try:
        s = str(raw_pid).strip()
        if not s:
            return None
        val = int(s)
        return val if val > 0 else None
    except (ValueError, TypeError):
        return None


def _is_pid_running(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        try:
            import ctypes

            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            handle = ctypes.windll.kernel32.OpenProcess(
                PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid)
            )
            if not handle:
                # Access denied (error 5) means process exists under another privilege level
                err = ctypes.GetLastError()
                return err == 5
            try:
                exit_code = ctypes.c_ulong()
                if ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    return exit_code.value == STILL_ACTIVE
                return True
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
        except Exception:
            pass
    try:
        os.kill(pid, 0)
        return True
    except PermissionError:
        return True
    except OSError:
        return False


class ExecutionLock:
    """Atomic OS-file + thread-safe re-entrant mutual exclusion lock in `Z-Temporary/.execution.lock`."""

    def __init__(
        self,
        temp_dir: Path,
        owner_script: str,
        wait_timeout: float = 0.0,
        poll_interval: float = 0.05,
    ):
        self.temp_dir = temp_dir
        self.lock_path = temp_dir / ".execution.lock"
        self.owner_script = owner_script
        self.wait_timeout = max(0.0, float(wait_timeout))
        self.poll_interval = max(0.01, float(poll_interval))
        self._acquired = False
        self._lock_key: Optional[str] = None
        self._token = uuid.uuid4().hex

    def _read_lock_info(self) -> Optional[Dict[str, object]]:
        try:
            text = self.lock_path.read_text(encoding="utf-8")
            data = json.loads(text)
            return data if isinstance(data, dict) else None
        except Exception:
            return None

    def _try_reclaim_stale_lock(self) -> bool:
        """Atomically move aside a stale/corrupted lock ONLY under a serialized reclaim sentinel
        so concurrent contenders cannot reclaim a newly acquired live lock.
        """
        reclaim_sentinel = self.temp_dir / ".execution.lock.reclaim"
        try:
            rfd = os.open(str(reclaim_sentinel), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
            os.close(rfd)
        except FileExistsError:
            # Reclaim already in progress by another process; clean up only if abandoned > 10s
            try:
                if time.time() - reclaim_sentinel.stat().st_mtime > 10.0:
                    reclaim_sentinel.unlink(missing_ok=True)
            except OSError:
                pass
            return False
        except OSError:
            return False

        try:
            if not self.lock_path.exists():
                return True
            info = self._read_lock_info()
            if not info:
                # Could be mid-write by another process; check file age before touching
                try:
                    age = time.time() - self.lock_path.stat().st_mtime
                    if age < 2.0:
                        return False
                except OSError:
                    return True
                stale_tmp = self.temp_dir / f".execution.lock.stale.{uuid.uuid4().hex}"
                try:
                    os.replace(str(self.lock_path), str(stale_tmp))
                    stale_tmp.unlink(missing_ok=True)
                    return True
                except OSError:
                    return False

            old_pid = _parse_pid_safe(info.get("pid"))
            if old_pid is not None:
                if old_pid == os.getpid():
                    return False
                if _is_pid_running(old_pid):
                    return False
            # Complete JSON with invalid/non-numeric PID (old_pid is None) cannot belong
            # to any live ExecutionLock writer -> reclaim safely under reclaim sentinel.

            # Owner OS process is confirmed dead (or PID malformed past grace) -> atomic rename + unlink
            stale_tmp = self.temp_dir / f".execution.lock.stale.{uuid.uuid4().hex}"
            try:
                os.rename(str(self.lock_path), str(stale_tmp))
                stale_tmp.unlink(missing_ok=True)
                return True
            except OSError:
                return False
        finally:
            try:
                reclaim_sentinel.unlink(missing_ok=True)
            except OSError:
                pass

    def acquire(self) -> None:
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        lock_key = str(self.lock_path.resolve()).lower() if os.name == "nt" else str(self.lock_path.resolve())
        tid = threading.get_ident()
        deadline = time.monotonic() + self.wait_timeout

        while True:
            with _PROCESS_LOCK:
                existing = _HELD_LOCKS.get(lock_key)
                if existing is not None:
                    owner_tid, depth, owner_token = existing
                    if owner_tid == tid:
                        # Safe re-entrant lock within the same thread
                        _HELD_LOCKS[lock_key] = (owner_tid, depth + 1, owner_token)
                        self._acquired = True
                        self._lock_key = lock_key
                        self._token = owner_token
                        return
                    # Held by another thread in this same process
                    if time.monotonic() >= deadline:
                        raise ConcurrencyLockError(
                            f"Another operator thread (TID {owner_tid}) in PID {os.getpid()} "
                            f"currently holds the execution lock ({self.lock_path})."
                        )
                else:
                    # Attempt atomic OS-level exclusive lock file creation
                    try:
                        fd = os.open(
                            str(self.lock_path),
                            os.O_CREAT | os.O_EXCL | os.O_WRONLY,
                            0o600,
                        )
                    except FileExistsError:
                        # Lock file exists: try reclaiming if stale from a dead process
                        if self._try_reclaim_stale_lock():
                            continue
                        info = self._read_lock_info() or {}
                        if time.monotonic() >= deadline:
                            raise ConcurrencyLockError(
                                f"Another process ({info.get('script', 'unknown')} PID "
                                f"{info.get('pid', '?')}) is currently modifying Money and Accounting "
                                f"records (lock: {self.lock_path})."
                            )
                    else:
                        try:
                            payload = {
                                "pid": os.getpid(),
                                "thread_id": tid,
                                "script": self.owner_script,
                                "token": self._token,
                                "acquired_at": datetime.now().isoformat(timespec="seconds"),
                            }
                            raw = (json.dumps(payload, indent=2) + "\n").encode("utf-8")
                            os.write(fd, raw)
                            os.fsync(fd)
                        finally:
                            os.close(fd)
                        _HELD_LOCKS[lock_key] = (tid, 1, self._token)
                        self._acquired = True
                        self._lock_key = lock_key
                        return

            time.sleep(self.poll_interval)

    def release(self) -> None:
        if not self._acquired or self._lock_key is None:
            return
        tid = threading.get_ident()
        with _PROCESS_LOCK:
            entry = _HELD_LOCKS.get(self._lock_key)
            if entry is not None and entry[0] == tid:
                owner_tid, depth, owner_token = entry
                if depth > 1:
                    _HELD_LOCKS[self._lock_key] = (owner_tid, depth - 1, owner_token)
                else:
                    _HELD_LOCKS.pop(self._lock_key, None)
                    # Only unlink if the lock file is readable AND still belongs to our token
                    info = self._read_lock_info()
                    if info is not None and info.get("token") == owner_token:
                        try:
                            self.lock_path.unlink(missing_ok=True)
                        except OSError:
                            pass
            self._acquired = False
            self._lock_key = None

    def __enter__(self) -> "ExecutionLock":
        self.acquire()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.release()
