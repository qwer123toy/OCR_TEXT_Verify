# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['OCR_Verify.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('songwol-ocr-d520280c08c5.json', '.'),
        ('.env.example', '.'),
    ],
    hiddenimports=[
        'grpc',
        'google.cloud.vision_v1',
        'google.api_core',
        'google.genai',
        'google.genai.types',
        'openpyxl',
        'order_automation',
        'ocr_core',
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
    name='OCR_Verify',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
