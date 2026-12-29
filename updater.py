"""Portable Windows launcher. The original shortcut target is never overwritten."""

import base64
from contextlib import suppress
import msvcrt
import os
from pathlib import Path
import re
import secrets
import socket
import stat
import subprocess
import sys
import tempfile
import threading
import time

from release_format import (EXE, LIMITS, MAX_JSON, VERSION, Source, UpToDate,
                            canonical, number, parse, require, unpack, verify_files)


def safe(path):
    try:
        attrs = path.lstat()
    except FileNotFoundError:
        return path
    require(not attrs.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT)
    require(path.is_dir() or (path.is_file() and attrs.st_nlink == 1))
    return path


def read_json(path):
    with safe(path).open("rb") as stream:
        raw = stream.read(MAX_JSON * 4 + 1)
    require(len(raw) <= MAX_JSON * 4)
    return parse(raw)


def replace_json(path, data):
    temp = path.with_name(secrets.token_hex(16) + ".tmp")
    try:
        with temp.open("xb") as stream:
            stream.write(canonical(data))
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp, safe(path))
    finally:
        temp.unlink(missing_ok=True)


def lease(path):
    handle = safe(path).open("a+b")
    handle.seek(0)
    try:
        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        handle.close()
        raise SystemExit(2)  # A live controller (including an orphaned child) owns it.
    return handle


def state(folder):
    try:
        data = read_json(folder / "state.json")
        require(set(data) == {"active", "backup", "pending", "enabled", "floor"})
        require(type(data["enabled"]) is bool)
        number(data["floor"])
        return data
    except FileNotFoundError:
        return dict(active=None, backup=None, pending=None, enabled=False, floor="0.0")


def stage(folder, source, manifest, cancelled):
    version = manifest["version"]
    slot = folder / ("v" + version + "-" + secrets.token_hex(12))
    slot.mkdir()
    try:
        with tempfile.TemporaryFile(dir=folder) as stream:
            source.download(manifest["url"], stream, manifest, cancelled)
            require(not cancelled())
            unpack(stream, slot, manifest, cancelled)
        return {"slot": slot.name, "manifest": manifest}
    except Exception:
        # Only remove files in the directory just created by this invocation.
        for name in LIMITS:
            (slot / name).unlink(missing_ok=True)
        slot.rmdir()
        raise


class Updates:
    def __init__(self, folder, version, source, rolled_back=False):
        self.folder, self.version, self.source = folder, version, source
        self.lock = threading.Lock()
        self.cancel = threading.Event()
        self.busy = self.paused = False
        self.players = {}
        self.message = ""
        self.rolled_back = rolled_back
        try:
            self.data = state(folder) if source else None
        except Exception:
            self.data = None

    def save(self, **changes):
        data = {**self.data, **changes}
        replace_json(self.folder / "state.json", data)
        self.data = data

    def presenting(self):
        with self.lock:
            now = time.monotonic()
            return any(deadline > now for deadline in self.players.values())

    def request(self, action):
        # A second controller tab may go idle while the first is still playing.
        action, sep, player = action.partition("/")
        if sep:
            require(action in ("live", "stopped") and re.fullmatch("[0-9a-f]{32}", player))
        require(action in ("status", "enable", "disable", "check", "presenting", "live", "stopped"))
        with self.lock:
            if action in ("presenting", "live"):
                self.paused = True
                self.cancel.set()
            if action == "live":
                now = time.monotonic()
                self.players = {p: t for p, t in self.players.items() if t > now}
                self.players[player] = now + 90
            elif action == "stopped":
                self.players.pop(player, None)
            if self.data is None:
                return dict(version=self.version, enabled=False, available=False, busy=False,
                            message="Chưa cấu hình nguồn hoặc không ghi được thư mục cập nhật.")
            if action == "disable":
                self.save(enabled=False, pending=None)
                self.cancel.set()
                self.message = ""
            if action == "enable":
                self.save(enabled=True)
            enabled = self.data["enabled"]
            if (enabled and action in ("enable", "check") and not self.busy
                    and not self.paused and not self.data["pending"]):
                self.cancel.clear()
                self.busy = True
                self.message = "Đang kiểm tra…"
                threading.Thread(target=self.check, daemon=True).start()
            message = self.message if enabled else "Đã tắt."
            if self.data["pending"]:
                message = "Đã tải và xác minh. Áp dụng ở lần mở tiếp theo."
            elif enabled and self.paused:
                message = "Tạm dừng trong phiên trình chiếu."
            if self.rolled_back:
                message = "Đã quay lại bản ổn định. " + message
            return dict(version=self.version, enabled=enabled, available=True,
                        busy=self.busy, message=message)

    def check(self):
        message = "Chưa cập nhật được. Vẫn dùng bản hiện tại."
        try:
            floor = max(self.version, self.data["floor"], key=number)
            manifest = self.source.latest(floor, self.cancel.is_set)
            with self.lock:
                require(not self.cancel.is_set())
                self.message = "Đang tải V" + manifest["version"] + "…"
            pending = stage(self.folder, self.source, manifest, self.cancel.is_set)
            with self.lock:
                if not self.cancel.is_set() and self.data["enabled"]:
                    self.save(pending=pending)
        except UpToDate:
            message = ("Đang dùng bản mới nhất." if floor == self.version
                       else "Đã bỏ qua bản lỗi. Chờ phiên bản mới hơn.")
        except Exception:
            # Network, disk, parser and verification failures are local to this job.
            pass
        finally:
            with self.lock:
                self.message, self.busy = message, False


def child_command(path):
    return [str(path), *sys.argv[1:]]


def launch(folder, source, entry, minimum, commit, rollback):
    """Validate again across the restart boundary. Only a healthy child gets GO."""
    process = None
    try:
        manifest = entry["manifest"]
        version = source.authenticate(manifest, minimum)
        require(re.fullmatch("v" + re.escape(version) + "-[0-9a-f]{24}", entry["slot"]))
        slot = safe(folder / entry["slot"])
        verify_files(slot, manifest)
        with socket.socket() as listener:
            listener.bind(("127.0.0.1", 0))
            listener.listen(1)
            listener.settimeout(0.2)
            token = secrets.token_hex(32)
            env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1",
                       HOINGHI_BOOT=f"{listener.getsockname()[1]}:{token}:{version}",
                       HOINGHI_SOURCE=source.url,
                       HOINGHI_PIN=base64.b64encode(source.public).decode(),
                       HOINGHI_ROLLBACK="1" if rollback else "0")
            process = subprocess.Popen(child_command(slot / EXE), env=env)
            deadline = time.monotonic() + 45
            while process.poll() is None and time.monotonic() < deadline:
                try:
                    conn, _ = listener.accept()
                except TimeoutError:
                    continue
                with conn:
                    conn.settimeout(5)
                    with conn.makefile("rb") as stream:
                        require(stream.readline(66) == (token + "\n").encode())
                    require(process.poll() is None)
                    commit()
                    conn.sendall(b"G")
                    break
            else:
                raise TimeoutError("Child did not reach the startup check")
    except Exception:
        if process is not None and process.poll() is None:
            process.kill()
            process.wait()
        return
    # Keep the launch lease for the child's lifetime. A failure immediately
    # after activation (e.g. listen/browser initialization) is also a bad launch.
    started = time.monotonic()
    code = process.wait()
    if code == 0 or time.monotonic() - started >= 30:
        raise SystemExit(code)


def supervise(folder, source, base):
    data = state(folder)
    path = folder / "state.json"
    floor = max(base, data["floor"], key=number)
    active, backup = data["active"], data["backup"]
    if active:
        with suppress(ValueError, KeyError, TypeError):
            floor = max(floor, source.authenticate(active["manifest"], base), key=number)
    rollback = False
    if data["enabled"] and data["pending"]:
        entry = data["pending"]
        # Consume once before spawning. A power loss leaves the old pointer intact.
        data["pending"] = None
        try:
            replace_json(path, data)
            version = source.authenticate(entry["manifest"], floor)
            data["floor"] = version
            new = dict(data, active=entry, backup=active)
            launch(folder, source, entry, floor, lambda: replace_json(path, new), False)
        except Exception:
            pass
        rollback = True
        with suppress(OSError):
            replace_json(path, data)
    for entry in (active, backup):
        if not entry:
            continue
        launch(folder, source, entry, base, lambda: None, rollback)
        rollback = True
        data.update(active=backup if entry == active else None, backup=None)
        with suppress(OSError):
            replace_json(path, data)
    return rollback


class Session:
    """Acquire the launch lock before starting data scans, HTTP or the browser."""
    def __init__(self, app, bundle):
        self.app = self.root = app
        self.boot = None
        self.folder = None
        version = read_json(bundle / VERSION)["version"]
        number(version)
        dev = not getattr(sys, "frozen", False) and "--update-dev" in sys.argv
        name = ".hoinghi-dev" if dev else ".hoinghi"
        child = app.parent.name == name
        if child:
            self.root = app.parent.parent
            self.boot = os.environ.pop("HOINGHI_BOOT", "").split(":")
            require(len(self.boot) == 3 and self.boot[2] == version)
        folder = self.root / name
        source = None
        rollback = False
        try:
            safe(folder).mkdir(exist_ok=True)
            if child:
                self.guard = lease(folder / "session.lock")
                rollback = os.environ.pop("HOINGHI_ROLLBACK", "") == "1"
            else:
                try:
                    self.guard = lease(folder / "launch.lock")
                    lease(folder / "session.lock").close()
                except SystemExit:
                    with suppress(ValueError, OSError):
                        replace_json(folder / "reopen", {})
                    raise
            self.folder = folder
            if dev or getattr(sys, "frozen", False):
                config = read_json(folder / "dev.json" if dev else bundle / "pin.json")
                source = Source(config["url"], base64.b64decode(config["public"], validate=True),
                                dev=dev)
                if child:
                    require(source.url == os.environ.pop("HOINGHI_SOURCE"))
                    require(config["public"] == os.environ.pop("HOINGHI_PIN"))
                else:
                    rollback = supervise(folder, source, version)
        except Exception:
            if child:
                raise
            source = None
        self.updates = Updates(folder, version, source, rollback)

    def ready(self, interface):
        if self.boot:
            port, token, version = self.boot
            require(f'id="version">V{version}</span>' in interface.read_text(encoding="utf8"))
            with socket.create_connection(("127.0.0.1", int(port)), timeout=10) as conn:
                conn.sendall((token + "\n").encode())
                require(conn.recv(1) == b"G")
            # The launcher has committed the active pointer.
            self.updates = Updates(self.folder, version, self.updates.source,
                                   self.updates.rolled_back)

    def watch(self, reopen):
        def watch_requests():
            while True:
                time.sleep(1)
                try:
                    safe(self.folder / "reopen").unlink()
                except FileNotFoundError:
                    continue
                except (ValueError, OSError):
                    return
                reopen()

        if self.folder:
            threading.Thread(target=watch_requests, daemon=True).start()
