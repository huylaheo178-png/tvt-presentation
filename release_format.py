"""Wire format shared by the portable launcher and the offline release tool."""

import base64
import hashlib
import http.client
import io
import json
import re
import ssl
import stat
import struct
import time
from urllib.parse import urlsplit
import zipfile

import win_rsa


EXE = "HoiNghi.exe"
HTML = "MO TRINH CHIEU.html"
VERSION = "version.json"
LIMITS = {EXE: 128 << 20, HTML: 4 << 20, VERSION: 128}
MAX_ZIP = sum(LIMITS.values()) + 4096
MAX_JSON = 16384
LATEST = "/releases/latest/download/manifest.json"
GITHUB = r"https://github\.com/[A-Za-z0-9][A-Za-z0-9-]{0,38}/[A-Za-z0-9_][A-Za-z0-9_.-]{0,99}"
TAG = r"(?:0|[1-9][0-9]{0,4})(?:\.(?:0|[1-9][0-9]{0,4})){1,2}"
CDN = r"https://release-assets\.githubusercontent\.com/github-production-release-asset/[0-9]+/[a-fA-F0-9-]{36}\?[!-~]+"


class UpToDate(ValueError):
    pass


def require(condition):
    if not condition:
        raise ValueError("Invalid release")


def number(version):
    require(isinstance(version, str) and re.fullmatch(TAG, version))
    parts = tuple(map(int, version.split(".")))
    return parts + (0,) * (3 - len(parts))


def canonical(obj):
    return json.dumps(obj, sort_keys=True, ensure_ascii=True, allow_nan=False,
                      separators=(",", ":")).encode("ascii")


def parse(raw):
    def unique(pairs):
        result = dict(pairs)
        require(len(result) == len(pairs))
        return result

    obj = json.loads(raw.decode("utf8"), object_pairs_hook=unique)
    require(isinstance(obj, dict))
    return obj


def metadata(version):
    number(version)
    return canonical({"app": "HoiNghi", "version": version}) + b"\n"


def digest(stream, limit, cancelled=lambda: False):
    sha = hashlib.sha256()
    size = 0
    while chunk := stream.read(256 * 1024):
        size += len(chunk)
        require(not cancelled() and size <= limit)
        sha.update(chunk)
    return {"size": size, "sha256": sha.hexdigest()}


def validate_digest(obj, limit):
    require(type(obj["size"]) is int and 0 < obj["size"] <= limit)
    require(re.fullmatch("[0-9a-f]{64}", obj["sha256"]))


class Source:
    def __init__(self, url, public, *, dev=False):
        self.base = url.removesuffix(LATEST)
        require(url == self.base + LATEST)
        if dev:
            require(re.fullmatch(r"http://127\.0\.0\.1:[1-9][0-9]{0,4}", self.base))
            require(urlsplit(url).port)
        else:
            require(re.fullmatch(GITHUB, self.base))
        self.url, self.public, self.dev = url, public, dev

    def asset(self, version):
        number(version)
        return f"{self.base}/releases/download/v{version}/HoiNghi-v{version}.zip"

    def authenticate(self, manifest, current):
        signed = dict(manifest)
        signature = base64.b64decode(signed.pop("signature"), validate=True)
        win_rsa.verify(self.public, canonical(signed), signature)
        require(set(signed) == {"schema", "app", "version", "url", "size", "sha256", "files"})
        require(type(signed["schema"]) is int and signed["schema"] == 1)
        require(signed["app"] == "HoiNghi")
        version = signed["version"]
        require(number(version) >= number(current))
        require(signed["url"] == self.asset(version))
        validate_digest(signed, MAX_ZIP)
        require(isinstance(signed["files"], dict) and signed["files"].keys() == LIMITS.keys())
        for name, limit in LIMITS.items():
            item = signed["files"][name]
            require(set(item) == {"size", "sha256"})
            validate_digest(item, limit)
        if number(version) == number(current):
            raise UpToDate
        return version

    def redirect(self, origin, target):
        # The latest link can resolve to a tagged asset in this repository.
        # Only GitHub itself may issue the final, time-limited CDN URL.
        require(not self.dev and origin.startswith(self.base + "/releases/"))
        require(target and len(target) <= 8192 and "#" not in target and "\\" not in target)
        tagged = re.escape(self.base) + r"/releases/download/v" + TAG + r"/manifest\.json"
        require((origin == self.url and re.fullmatch(tagged, target))
                or re.fullmatch(CDN, target))
        return target

    def download(self, url, output, expected=None, cancelled=lambda: False):
        if expected is None:
            require(url == self.url)
        else:
            require(url == self.asset(expected["version"]))
        limit = MAX_JSON if expected is None else expected["size"]
        deadline = time.monotonic() + 180
        for _ in range(3):
            require(not cancelled())
            parts = urlsplit(url)
            if self.dev:
                connection = http.client.HTTPConnection("127.0.0.1", parts.port, timeout=8)
            else:
                require(parts.scheme == "https")
                connection = http.client.HTTPSConnection(parts.hostname, timeout=8,
                                                          context=ssl.create_default_context())
            try:
                path = parts.path + ("?" + parts.query if parts.query else "")
                connection.request("GET", path, headers={"User-Agent": "HoiNghi-Updater/1"})
                response = connection.getresponse()
                if response.status in (301, 302, 303, 307, 308):
                    url = self.redirect(url, response.getheader("Location"))
                    continue
                require(response.status == 200 and not response.getheader("Content-Encoding"))
                length = response.getheader("Content-Length")
                if length is not None:
                    require(length.isascii() and length.isdecimal() and int(length) <= limit)
                count = 0
                sha = hashlib.sha256()
                while chunk := response.read1(min(256 * 1024, limit - count + 1)):
                    count += len(chunk)
                    require(not cancelled() and count <= limit and time.monotonic() < deadline)
                    output.write(chunk)
                    sha.update(chunk)
                require(length is None or count == int(length))
                if expected is not None:
                    require(count == limit and sha.hexdigest() == expected["sha256"])
                return
            finally:
                connection.close()
        raise ValueError("Too many redirects")

    def latest(self, current, cancelled=lambda: False):
        buffer = io.BytesIO()
        self.download(self.url, buffer, cancelled=cancelled)
        manifest = parse(buffer.getvalue())
        self.authenticate(manifest, current)
        return manifest


def unpack(stream, folder, manifest, cancelled=lambda: False):
    """Read only the three stored, flat members emitted by release.py."""
    # Bound the central directory *before* zipfile allocates ZipInfo objects.
    stream.seek(-22, 2)
    end = stream.tell()
    magic, disk, start, here, total, size, offset, comment = struct.unpack(
        "<4s4H2LH", stream.read(22))
    require(magic == b"PK\x05\x06" and disk == start == comment == 0)
    require(here == total == len(LIMITS) and size < 1024 and offset + size == end)
    with zipfile.ZipFile(stream) as archive:
        require(archive.namelist() == list(LIMITS))
        next_offset = 0
        for info in archive.infolist():
            name = info.filename
            expected = manifest["files"][name]
            require(info.header_offset == next_offset and info.orig_filename == name)
            require(info.compress_type == zipfile.ZIP_STORED and not info.flag_bits)
            require(not info.extra and not info.comment and info.external_attr == 0o100644 << 16)
            require(info.compress_size == info.file_size == expected["size"] <= LIMITS[name])
            next_offset += 30 + len(name) + info.file_size
            with archive.open(info) as src, (folder / name).open("xb") as dst:
                while chunk := src.read(256 * 1024):
                    require(not cancelled())
                    dst.write(chunk)
        require(next_offset == offset)
    verify_files(folder, manifest, cancelled)


def verify_files(folder, manifest, cancelled=lambda: False):
    require({item.name for item in folder.iterdir()} == set(LIMITS))
    for name, limit in LIMITS.items():
        path = folder / name
        attrs = path.lstat()
        require(stat.S_ISREG(attrs.st_mode) and attrs.st_nlink == 1)
        require(not attrs.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT)
        with path.open("rb") as stream:
            require(digest(stream, limit, cancelled) == manifest["files"][name])
    require((folder / VERSION).read_bytes() == metadata(manifest["version"]))
