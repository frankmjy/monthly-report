# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ["launcher.py"],
    pathex=[],
    binaries=[],
    datas=[("templates", "templates"), ("static", "static")],
    hiddenimports=[
        "pandas",
        "openpyxl",
        "PIL",
        "matplotlib",
        "flask",
        "requests",
        "yaml",
        "lark_oapi",
        "lark_oapi.ws.client",
        "lark_oapi.api.im.v1.model.p2_im_message_receive_v1",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="阿里月度报告邮件自动化同步_Web版",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
