"""Windows integration tests. All test installs, logs and HTTP endpoints are local."""

import contextlib
import http.client
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from urllib.parse import urlsplit
import zipfile

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import local_fixture
import release
import release_format as fmt
import updater


# Exercise the real .pyw and launcher with isolated Python instead of a frozen PE.
# Only the harness substitutes child_command and the system browser.
RUNNER = """
from pathlib import Path
import os, runpy, sys, webbrowser
home = Path(__file__).parent
sys.path.insert(0, str(home))
import updater
env_get = os.environ.get
os.environ.get = lambda key, default=None: str(home) if key == 'SystemRoot' else env_get(key, default)
webbrowser.open = lambda url: print(url, flush=True) or True
if '--simulate-bundle' in sys.argv:
    sys.frozen = True
    sys.executable = str(home / "HoiNghi.exe")
updater.child_command = lambda exe: [sys.executable, '-I', '-S', '-B', __file__, str(exe), *sys.argv[1:]]
sys.argv.pop(0)
runpy.run_path(sys.argv[0], run_name='__main__')
"""


def wait_for(test, timeout=12):
    start = time.monotonic()
    while time.monotonic() - start < timeout:
        result = test()
        if result:
            return result
        time.sleep(0.04)
    raise AssertionError("timeout waiting for synthetic controller")


class Install:
    def __init__(self, path, source):
        self.root = path
        self.folder = path / ".hoinghi-dev"
        self.folder.mkdir(parents=True)
        for name in ("HoiNghi.pyw", fmt.HTML, fmt.VERSION, "updater.py", "release_format.py",
                     "win_rsa.py", "backdrops.py", "windows_audio.py"):
            shutil.copyfile(ROOT / name, path / name)
        (path / "runner.py").write_text(RUNNER, encoding="utf8")
        (self.folder / "dev.json").write_bytes(release.pin(source))
        self.command = [sys.executable, "-I", "-S", "-B", str(path / "runner.py"),
                        str(path / "HoiNghi.pyw"), "--update-dev", "--event=Demo"]
        self.env = dict(os.environ, HOINGHI_DATA=str(path / "Du-lieu"))
        self.env.pop("HOINGHI_BOOT", None)
        self.saved = {}
        for name in ("Du-lieu/Su-kien/Demo/Slides/Thu-tu-trinh-chieu.json",
                     "Du-lieu/Su-kien/Demo/Slides/Nhac-va-video/test.mp4",
                     "Du-lieu/Su-kien/Demo/Slides/Chuong-trinh.json", "Du-lieu/Su-kien/Demo/MC/script.txt",
                     "Du-lieu/other/synthetic.pptx", "settings.ini", "unrelated.bin",
                     "media/waiting.m4a", "media/flowers.mp3",
                     "Tuyen-duong/1.jpg", "shortcut.lnk"):
            file = path / name
            file.parent.mkdir(parents=True, exist_ok=True)
            if file.name == "Chuong-trinh.json":
                file.write_bytes(fmt.canonical({"title": path.name, "openingOrder": list(range(11, -1, -1)),
                                                "notes": [{"title": "Demo", "lines": ["Synthetic"]}]}))
            elif file.name == "Thu-tu-trinh-chieu.json":
                file.write_bytes(b'["base:2","base:0"]')
            else:
                file.write_bytes(os.urandom(48))
            self.saved[file] = file.read_bytes()
        for name in ("HoiNghi.pyw", fmt.HTML, fmt.VERSION):
            self.saved[path / name] = (path / name).read_bytes()

    def preserved(self):
        return all(path.read_bytes() == before for path, before in self.saved.items())

    @contextlib.contextmanager
    def run(self, normal=False):
        log = self.root / "test.log"
        with log.open("wb") as output:
            proc = subprocess.Popen(self.command + ([] if normal else ["--check"]),
                                    env=self.env, cwd=self.root, stdout=output, stderr=output)
        try:
            def started():
                lines = log.read_bytes().decode(errors="replace").splitlines()
                if proc.poll() is not None:
                    raise AssertionError(lines)
                return next((x for x in lines if x.startswith("http://127.0.0.1:")), None)

            self.url = urlsplit(wait_for(started))
            yield self
        finally:
            if proc.poll() is None:
                try:
                    self.post("update/exit")
                    proc.wait(8)
                finally:
                    if proc.poll() is None:
                        proc.kill()
                        proc.wait()
            if proc.returncode:
                raise AssertionError(log.read_bytes().decode(errors="replace"))

    def request(self, method, action, origin=True):
        conn = http.client.HTTPConnection("127.0.0.1", self.url.port, timeout=4)
        try:
            headers = {"X-Hoi-Nghi": "1"}
            if origin:
                headers["Origin"] = "http://" + self.url.netloc
            conn.request(method, self.url.path + action, headers=headers)
            response = conn.getresponse()
            return response.status, response.read()
        finally:
            conn.close()

    def post(self, action):
        code, data = self.request("POST", action)
        if code != 200:
            raise AssertionError((action, code))
        return json.loads(data)

    def idle(self):
        def finished():
            status = self.post("update/status")
            return status if not status["busy"] else None
        return wait_for(finished)

    def state(self):
        return updater.state(self.folder)

    def staged(self):
        return wait_for(lambda: self.state()["pending"])


class Tests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = local_fixture.Fixture()
        cls.server.start()
        cls.source = cls.server.source
        cls.candidate = b"MZ = 1\n" + (ROOT / "HoiNghi.pyw").read_bytes()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def setUp(self):
        temp = tempfile.TemporaryDirectory(dir=ROOT, prefix=".v45-tests-")
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.server.requests.clear()
        self.server.truncate = 0
        self.manifest, self.zip = self.server.publish("4.6", self.candidate)

    def sign(self, **changes):
        obj = {**self.manifest, **changes}
        obj.pop("signature")
        obj["signature"] = release.sign(self.server.private, fmt.canonical(obj))
        return obj

    def test_two_portable_installs_and_stable_entry(self):
        a, b = (Install(self.root / x, self.source) for x in ("A", "B portable"))
        with a.run(normal=True), b.run():
            self.assertFalse(a.idle()["enabled"])
            self.assertFalse(b.idle()["enabled"])
            self.assertEqual(a.request("POST", "update/enable", origin=False)[0], 403)
            self.assertEqual(self.server.requests, [])
            a.post("update/enable")
            a.staged()
            self.assertFalse(b.idle()["enabled"])
            self.assertEqual(a.idle()["version"], "4.5")
            duplicate = subprocess.run(a.command + ["--check"], env=a.env, cwd=a.root,
                                       capture_output=True, timeout=5)
            self.assertEqual(duplicate.returncode, 2, duplicate.stderr)
            self.assertIsNone(a.state()["active"])
            b.post("update/enable")
            b.staged()
            self.assertEqual(a.request("GET", "")[0], 200)
        with a.run(), b.run(normal=True):
            for app in (a, b):
                self.assertEqual(app.idle()["version"], "4.6")
                self.assertIn(b'id="version">V4.6</span>', app.request("GET", "")[1])
                playlist = app.post("list")
                self.assertEqual(len(playlist["media"]), 3)
                self.assertEqual(playlist["order"], ["base:2", "base:0"])
                program = app.post("program/get")
                self.assertEqual(program["title"], app.root.name)
                self.assertEqual(program["notes"][0]["lines"], ["Synthetic"])
                self.assertEqual(program["openingOrder"], list(range(11, -1, -1)))
                self.assertTrue(app.state()["active"])
                self.assertTrue(app.preserved())
            a.post("update/disable")
        with a.run():
            self.assertEqual(a.idle()["version"], "4.6")
            self.assertFalse(a.idle()["enabled"])
            self.assertTrue(a.preserved())

    def test_bundle_fallback_ignores_dev_pin(self):
        app = Install(self.root / "bundle", self.source)
        bundle = app.root / "synthetic-bundle"
        bundle.mkdir()
        for name in ("HoiNghi.pyw", fmt.HTML, fmt.VERSION):
            shutil.move(app.root / name, bundle / name)
        # A loopback URL must stay disabled even with --update-dev and an embedded pin.
        (bundle / "pin.json").write_bytes(release.pin(self.source))
        app.command[5] = str(bundle / "HoiNghi.pyw")
        app.command.append("--simulate-bundle")
        with app.run(normal=True):
            self.assertFalse(app.post("update/enable")["available"])
            self.assertEqual(app.request("GET", "")[1], (bundle / fmt.HTML).read_bytes())
            self.assertEqual(self.server.requests, [])

    def test_cancel_pause_and_offline(self):
        app = Install(self.root / "local", self.source)
        with app.run():
            app.post("update/enable")
            app.staged()
            app.post("update/disable")
            first, second = "a" * 32, "b" * 32
            app.post("update/live/" + first)
            app.post("update/live/" + second)
            app.post("update/stopped/" + second)
            self.assertFalse(app.post("update/enable")["busy"])
            self.assertEqual(app.request("POST", "update/exit")[0], 409)
            app.post("update/stopped/" + first)
            self.assertIsNone(app.state()["pending"])
        with local_fixture.Fixture() as offline:
            config = release.pin(offline.source)
        (app.folder / "dev.json").write_bytes(config)
        with app.run():
            self.assertEqual(app.post("update/status")["version"], "4.5")
            self.assertEqual(app.request("GET", "")[0], 200)
            self.assertTrue(app.idle()["enabled"])
            self.assertIsNone(app.state()["pending"])
        self.assertTrue(app.preserved())

    def test_live_cancels_inflight_download_and_launch_is_nonblocking(self):
        app = Install(self.root / "pause", self.source)
        updater.replace_json(app.folder / "state.json", dict(app.state(), enabled=True))
        gate = self.server.gate = threading.Event()
        try:
            with app.run():
                wait_for(lambda: any(path.endswith(".zip") for path in self.server.requests))
                self.assertTrue(app.post("update/status")["busy"])
                self.assertEqual(app.request("GET", "")[0], 200)
                app.post("update/presenting")
                gate.set()
                self.assertEqual(app.idle()["version"], "4.5")
                self.assertIsNone(app.state()["pending"])
        finally:
            gate.set()
            self.server.gate = None
        self.assertTrue(app.preserved())

    def test_cancel_during_unpack_removes_only_new_slot(self):
        sentinel = self.root / "settings.ini"
        sentinel.write_bytes(b"keep")

        def extracting():
            return any(self.root.glob("v4.6-*/HoiNghi.exe"))

        with self.assertRaises(ValueError):
            updater.stage(self.root, self.source, self.manifest, extracting)
        self.assertEqual(list(self.root.iterdir()), [sentinel])
        self.assertEqual(sentinel.read_bytes(), b"keep")

    def test_v45_synthetic_release_roundtrip(self):
        version = release.version_now()
        self.assertEqual(version, "4.5")
        html = (ROOT / fmt.HTML).read_bytes()
        manifest, data = release.package(self.source, self.server.private, version,
                                         self.candidate, html)
        self.assertEqual(self.source.authenticate(manifest, "4.4"), version)
        self.assertEqual(release.describe(data), {k: manifest[k] for k in ("size", "sha256")})
        self.assertNotIn(self.server.private, data)
        self.assertNotIn(release.pin(self.source), data)
        fmt.unpack(io.BytesIO(data), self.root, manifest)
        self.assertEqual((self.root / fmt.HTML).read_bytes(), html)
        self.assertEqual((self.root / fmt.VERSION).read_bytes(), fmt.metadata(version))
        self.assertEqual((self.root / fmt.EXE).read_bytes(), self.candidate)

    def test_exit_after_ready_and_invalid_backup(self):
        app = Install(self.root / "post-ready", self.source)
        with app.run():
            app.post("update/enable")
            app.staged()
        crash = self.candidate.replace(b"server.server_activate()", b"os._exit(42)")
        self.assertNotEqual(self.candidate, crash)
        self.server.publish("4.7", crash)
        with app.run():
            app.staged()
        with app.run():
            self.assertEqual(app.idle()["version"], "4.6")
            self.assertEqual(app.state()["floor"], "4.7")
            self.server.publish("4.8", self.candidate)
            app.post("update/check")
            app.staged()
        with app.run():
            self.assertEqual(app.idle()["version"], "4.8")
        for entry in ("active", "backup"):
            (app.folder / app.state()[entry]["slot"] / "extra.dll").write_bytes(b"synthetic")
        with app.run():
            self.assertEqual(app.idle()["version"], "4.5")
            self.assertIsNone(app.state()["active"])
            self.assertIsNone(app.state()["backup"])
            self.assertIn("ổn định", app.idle()["message"])
            self.assertTrue(app.preserved())

    def test_rollback_failed_child_then_recover_and_rollback_active(self):
        app = Install(self.root / "rollback", self.source)
        with app.run():
            app.post("update/enable")
            app.staged()
        self.server.publish("4.7", b"MZ = 1\nraise SystemExit(33)")
        with app.run():
            self.assertEqual(app.post("update/status")["version"], "4.6")
            app.staged()
        with app.run():
            self.assertEqual(app.idle()["version"], "4.6")
            self.assertIn("ổn định", app.idle()["message"])
            self.assertIsNone(app.state()["pending"])
            self.assertEqual(app.state()["floor"], "4.7")
            self.server.publish("4.8", self.candidate)
            app.post("update/check")
            app.staged()
        with app.run():
            self.assertEqual(app.idle()["version"], "4.8")
        (app.folder / app.state()["active"]["slot"] / fmt.EXE).write_bytes(b"corrupt")
        with app.run():
            self.assertEqual(app.idle()["version"], "4.6")
            self.assertEqual(app.state()["active"]["manifest"]["version"], "4.6")
        self.assertTrue(app.preserved())

    def test_tampered_pending_and_interrupted_writes(self):
        app = Install(self.root / "tamper", self.source)
        with app.run():
            app.post("update/enable")
            slot = app.folder / app.staged()["slot"]
        (slot / fmt.HTML).write_bytes(b"tampered")
        (app.folder / "interrupted.tmp").write_bytes(b"{")
        with app.run():
            self.assertEqual(app.idle()["version"], "4.5")
            self.assertIsNone(app.state()["active"])
            self.assertTrue(app.preserved())

    def test_failed_download_does_not_publish_pending(self):
        url = urlsplit(self.manifest["url"]).path
        app = Install(self.root / "corrupt", self.source)
        with app.run():
            self.server.assets[url] = self.zip[:-1] + bytes([self.zip[-1] ^ 1])
            app.post("update/enable")
            app.idle()
            self.assertIsNone(app.state()["pending"])
            self.server.assets[url] = self.zip
            self.server.truncate = 4
            app.post("update/check")
            app.idle()
            self.assertEqual(self.server.requests[-1], url)
            self.assertIsNone(app.state()["pending"])
            self.server.truncate = 0
            self.server.assets[fmt.LATEST] = fmt.canonical(dict(self.manifest, version="9.0"))
            app.post("update/check")
            app.idle()
            self.assertIsNone(app.state()["pending"])
            self.assertEqual(app.request("GET", "")[0], 200)
        self.assertTrue(app.preserved())

    def test_authentication_scope_versions_and_limits(self):
        self.assertEqual(self.source.authenticate(self.manifest, "4.5"), "4.6")
        for current in ("4.6", "4.6.0", "4.10"):
            with self.assertRaises(ValueError):
                self.source.authenticate(self.manifest, current)
        for obj in (dict(self.manifest, version="5.0"), self.sign(size=True),
                    self.sign(size=fmt.MAX_ZIP + 1), self.sign(extra=True),
                    self.sign(url=self.manifest["url"] + "?x"),
                    self.sign(url=self.manifest["url"].replace("v4.6/", "v4.5/")),
                    self.sign(files={**self.manifest["files"], "other": {}})):
            with self.assertRaises(ValueError):
                self.source.authenticate(obj, "4.5")
        with self.assertRaises(ValueError):
            fmt.parse(b'{"a":1,"a":2}')
        with self.assertRaises(ValueError):
            fmt.Source(self.source.url, self.source.public)
        with self.assertRaises(ValueError):
            fmt.Source(self.source.url.replace("127.0.0.1", "0.0.0.0"), self.source.public, dev=True)
        with self.assertRaises(ValueError):
            self.source.redirect(self.source.url, self.manifest["url"])
        # Use placeholders only: no external requests or sample repository.
        test = object.__new__(fmt.Source)
        test.dev, test.base = False, "https://github.com/{owner}/{repo}"
        test.url = test.base + fmt.LATEST
        tagged = test.base + "/releases/download/v4.6/manifest.json"
        self.assertEqual(test.redirect(test.url, tagged), tagged)
        for target in (self.source.url, tagged+"?a", tagged+"/..", tagged.replace("https:", "http:"),
                       tagged.replace("{repo}", "{other}"), tagged.replace("github.com", "github.com@localhost")):
            with self.assertRaises(ValueError):
                test.redirect(test.url, target)

    def test_exact_package_and_hostile_archives(self):
        with zipfile.ZipFile(io.BytesIO(self.zip)) as archive:
            files = {name: archive.read(name) for name in archive.namelist()}
        self.assertEqual(list(files), list(fmt.LIMITS))
        self.assertNotIn(self.server.private, self.zip)
        self.assertEqual(files[fmt.VERSION], fmt.metadata("4.6"))
        for i, other in enumerate(({**files, "extra.mp3": b"data"},
                                   {"../escape": b"x", fmt.HTML: b"x", fmt.VERSION: b"x"},
                                   {**files, fmt.HTML: b"wrong size"},
                                   {**files, fmt.VERSION: fmt.metadata("4.5")})):
            path = self.root / str(i)
            path.mkdir()
            with self.assertRaises(ValueError):
                fmt.unpack(io.BytesIO(release.archive(other)), path, self.manifest)
        self.assertFalse((self.root / "escape").exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
