# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, copy_metadata

datas = [
    ('app_preciario.py', '.'),
    ('logo_M.png', '.'),
    ('.streamlit/config.toml', '.streamlit'),
    ('.streamlit/credentials.toml', '.streamlit'),
    ('BD', 'BD'),
    ('MAD/MAD.parquet', 'MAD'),
]
binaries = []
hiddenimports = [
    'procesador_bd',
    'procesador_mad',
    'generar_excel_profesional',
    'generar_pdf_profesional',
    'openpyxl',
    'reportlab',
    'pyarrow',
    'PIL',
]

for pkg in ('streamlit', 'altair', 'pydeck', 'narwhals'):
    try:
        d, b, h = collect_all(pkg)
        datas += d
        binaries += b
        hiddenimports += h
    except Exception:
        pass

for meta_pkg in ('streamlit', 'pandas', 'pyarrow', 'openpyxl', 'reportlab', 'pillow'):
    try:
        datas += copy_metadata(meta_pkg)
    except Exception:
        pass

a = Analysis(
    ['run_app.py'],
    pathex=['.'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pytest', 'tkinter', 'matplotlib', 'scipy'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='PreciarioToyota',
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
