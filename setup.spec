import os
from PyInstaller.building.build_main import Analysis, PYZ, EXE

app_source = os.environ.get("SKP_APP_SOURCE", "dist/Auto.exe")

a = Analysis(
    ["setup_app.py"],
    pathex=[],
    binaries=[],
    datas=[(app_source, "payload"), ("uninstall.ps1", "payload")],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=1,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Auto-Setup",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    icon="webui/assets/auto.ico",
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    uac_admin=True,
)
