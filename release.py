"""Offline release tooling. This module is never imported by the controller."""

import argparse
import base64
import ctypes as c
import hashlib
import io
import os
from pathlib import Path
import re
import subprocess
import sys
import zipfile

from release_format import (EXE, HTML, LIMITS, VERSION, Source, canonical,
                            metadata, number, parse, require, unpack)
import win_rsa


ROOT = Path(__file__).resolve().parent
def private_path(value):
    path = Path(value)
    require(path.is_absolute() and not path.is_symlink())
    path = path.resolve()
    require(path != ROOT and ROOT not in path.parents and path.suffix == ".private")
    return path


def export(api, handle, kind):
    length = c.c_ulong()
    out = c.create_string_buffer(4096)
    win_rsa.check(api.BCryptExportKey(handle, None, kind, out, len(out), c.byref(length), 0))
    return out.raw[:length.value]


def generate():
    with win_rsa.key() as (api, handle):
        return export(api, handle, "RSAPRIVATEBLOB")


def public_key(private):
    with win_rsa.key(private, private=True) as (api, handle):
        return export(api, handle, "RSAPUBLICBLOB")


def sign(private, data):
    with win_rsa.key(private, private=True) as (api, handle):
        out = c.create_string_buffer(384)
        size = c.c_ulong()
        win_rsa.check(api.BCryptSignHash(handle, c.byref(win_rsa.Padding("SHA256")),
                                         hashlib.sha256(data).digest(), 32, out, len(out),
                                         c.byref(size), 2))
        require(size.value == 384)
        return base64.b64encode(out.raw).decode()


def pin(source):
    return canonical(dict(url=source.url, public=base64.b64encode(source.public).decode()))


def describe(data):
    return dict(size=len(data), sha256=hashlib.sha256(data).hexdigest())


def archive(files):
    result = io.BytesIO()
    with zipfile.ZipFile(result, "w", allowZip64=False) as package:
        for name, data in files.items():
            item = zipfile.ZipInfo(name)
            item.create_system = 3
            item.external_attr = 0o100644 << 16
            package.writestr(item, data)
    return result.getvalue()


def package(source, private, version, exe, html):
    files = {EXE: exe, HTML: html, VERSION: metadata(version)}
    require(files.keys() == LIMITS.keys())
    require(f'id="version">V{version}</span>'.encode() in html)
    require(exe.startswith(b"MZ"))
    data = archive(files)
    manifest = dict(schema=1, app="HoiNghi", version=version, url=source.asset(version),
                    files={name: describe(raw) for name, raw in files.items()}, **describe(data))
    manifest["signature"] = sign(private, canonical(manifest))
    source.authenticate(manifest, "0.0")
    return manifest, data


def version_now():
    raw = (ROOT / VERSION).read_bytes()
    obj = parse(raw)
    require(raw.replace(b"\r\n", b"\n") == metadata(obj["version"]))
    return obj["version"]


def set_version(version):
    number(version)
    path = ROOT / HTML
    html, count = re.subn(rb'id="version">V[0-9.]+</span>',
                          f'id="version">V{version}</span>'.encode(), path.read_bytes())
    require(count == 1)
    path.write_bytes(html)
    (ROOT / VERSION).write_bytes(metadata(version))


def build(url, key_file):
    private_file = private_path(key_file)
    version = version_now()
    require(re.fullmatch(r"https://github\.com/.+", url))
    if not private_file.is_file():
        raise SystemExit("Chưa có khóa phát hành. Chỉ chạy init-key một lần trên máy ký.")
    private = private_file.read_bytes()
    source = Source(url, public_key(private))
    html = (ROOT / HTML).read_bytes()
    require(f'id="version">V{version}</span>'.encode() in html)
    initial = re.findall(rb'<script id="initial" type="application/json">(.*?)</script>', html, re.S)
    require(len(initial) == 1 and parse(initial[0]) == {"qr": "", "slides": []})
    build_dir = ROOT / "build"
    build_dir.mkdir(exist_ok=True)
    (build_dir / "pin.json").write_bytes(pin(source))
    # Build and sign together: never accept a caller-supplied EXE, pin or data folder.
    subprocess.run([sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm",
                    "--distpath", str(build_dir / "bin"), "--workpath", str(build_dir / "work"),
                    "HoiNghi.spec"], cwd=ROOT, check=True,
                   env=dict(os.environ, PYINSTALLER_CONFIG_DIR=str(build_dir / "cache")))
    require((build_dir / "pin.json").read_bytes() == pin(source))
    require(version_now() == version and html == (ROOT / HTML).read_bytes())
    manifest, data = package(source, private, version, (build_dir / "bin" / EXE).read_bytes(), html)
    require(private not in data and base64.b64encode(private) not in data)
    audit = build_dir / ("audit-" + os.urandom(8).hex())
    audit.mkdir()
    unpack(io.BytesIO(data), audit, manifest)
    target = ROOT / "dist" / ("v" + version)
    target.mkdir(parents=True, exist_ok=False)
    (target / f"HoiNghi-v{version}.zip").write_bytes(data)
    (target / "manifest.json").write_bytes(canonical(manifest))
    (target / VERSION).write_bytes(metadata(version))
    # One-time first install preserves the previous Windows shortcut filename.
    bootstrap = target / f"Trinh-Chieu-TVT-v{version}-bootstrap.zip"
    with zipfile.ZipFile(bootstrap, "x", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("Trình Chiếu MTTQ.exe", (build_dir / "bin" / EXE).read_bytes())
        archive.writestr(HTML, html)
        archive.writestr(VERSION, metadata(version))
    print(target, manifest["sha256"])
    print("Bootstrap SHA-256:", hashlib.sha256(bootstrap.read_bytes()).hexdigest())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("init-key").add_argument("--key-file", required=True)
    commands.add_parser("version").add_argument("version")
    build_parser = commands.add_parser("build-sign")
    build_parser.add_argument("--manifest-url", required=True)
    build_parser.add_argument("--key-file", required=True)
    args = parser.parse_args()
    if args.command == "init-key":
        private_file = private_path(args.key_file)
        private_file.parent.mkdir(parents=True, exist_ok=True)
        with private_file.open("xb") as stream:
            private = generate()
            stream.write(private)
        print("RSA-3072 public key SHA-256:", hashlib.sha256(public_key(private)).hexdigest())
    elif args.command == "version":
        set_version(args.version)
    else:
        build(args.manifest_url, args.key_file)


if __name__ == "__main__":
    main()
