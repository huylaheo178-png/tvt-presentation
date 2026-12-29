# Windows / PyInstaller 6.10+; invoke via release.py build-sign.
from pathlib import Path

root = Path(SPECPATH)
analysis = Analysis(
    [str(root / "HoiNghi.pyw")],
    pathex=[str(root)],
    binaries=[],
    datas=[(str(root / name), ".") for name in
           ("MO TRINH CHIEU.html", "version.json", "build/pin.json")],
    hiddenimports=["backdrops", "windows_audio"],
    hookspath=[],
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(analysis.pure)
exe = EXE(pyz, analysis.scripts, analysis.binaries, analysis.datas, [],
          name="HoiNghi", console=False, debug=False, strip=False, upx=False,
          uac_admin=False, disable_windowed_traceback=True)
