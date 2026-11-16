# PyInstaller one-file Windows desktop executable.
from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = collect_all("playwright")
datas.append(("webui/index.html", "webui"))
datas.append(("webui/assets/skp-evening.svg", "webui/assets"))
datas.append(("webui/assets/auto-logo.png", "webui/assets"))
datas.append(("webui/assets/auto.ico", "webui/assets"))

a = Analysis(
    ["skp_otomatis.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "scipy", "IPython", "notebook"],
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
    name="Auto",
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
)
