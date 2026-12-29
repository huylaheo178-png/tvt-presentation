"""RSA-3072 / SHA-256, PKCS#1 v1.5 via Windows CNG (no external runtime)."""

from contextlib import contextmanager
import ctypes as c
import hashlib


class Padding(c.Structure):
    _fields_ = [("pszAlgId", c.c_wchar_p)]


def check(status):
    if status:
        raise ValueError(f"CNG: {status & 0xffffffff:08x}")


@contextmanager
def key(blob=None, *, private=False):
    api = c.WinDLL("bcrypt.dll", winmode=0x800)  # LOAD_LIBRARY_SEARCH_SYSTEM32
    provider, handle = c.c_void_p(), c.c_void_p()
    check(api.BCryptOpenAlgorithmProvider(c.byref(provider), "RSA", None, 0))
    try:
        if blob is None:
            check(api.BCryptGenerateKeyPair(provider, c.byref(handle), 3072, 0))
            check(api.BCryptFinalizeKeyPair(handle, 0))
        else:
            kind = "RSAPRIVATEBLOB" if private else "RSAPUBLICBLOB"
            check(api.BCryptImportKeyPair(provider, None, kind, c.byref(handle),
                                          blob, len(blob), 0))
        yield api, handle
    finally:
        if handle:
            api.BCryptDestroyKey(handle)
        api.BCryptCloseAlgorithmProvider(provider, 0)


def verify(public, message, signature):
    if len(signature) != 384 or public[:8] != b"RSA1\x00\x0c\x00\x00":
        raise ValueError("Invalid RSA-3072 key or signature")
    with key(public) as (api, handle):
        check(api.BCryptVerifySignature(handle, c.byref(Padding("SHA256")),
                                        hashlib.sha256(message).digest(), 32,
                                        signature, len(signature), 2))
