# PyInstaller spec — dùng cho cả Windows và macOS
# Build: python -m PyInstaller build.spec
# Output:
#   Windows: dist/SN-Converter.exe
#   macOS:   dist/SN Converter.app

import sys
from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = collect_all("openpyxl")

a = Analysis(
    ["sn_converter.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

if sys.platform == "darwin":
    exe = EXE(
        pyz, a.scripts, [], exclude_binaries=True,
        name="SN-Converter", debug=False, bootloader_ignore_signals=False,
        strip=False, upx=False, console=False, argv_emulation=False,
    )
    coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="SN-Converter")
    app = BUNDLE(
        coll,
        name="SN Converter.app",
        icon=None,
        bundle_identifier="com.bosch-smartlife.sn-converter",
        info_plist={
            "CFBundleName": "SN Converter",
            "CFBundleDisplayName": "SN Converter",
            "CFBundleVersion": "1.0.0",
            "CFBundleShortVersionString": "1.0.0",
            "NSHighResolutionCapable": True,
        },
    )
else:
    exe = EXE(
        pyz, a.scripts, a.binaries, a.datas, [],
        name="SN-Converter", debug=False, bootloader_ignore_signals=False,
        strip=False, upx=True, runtime_tmpdir=None, console=False,
    )
