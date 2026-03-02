# -*- mode: python ; coding: utf-8 -*-
# Spec file para PyInstaller - Sistema de Ventas e Inventario

a = Analysis(
    ['principal.py'],
    pathex=[],
    binaries=[],
    # Incluir ícono solamente (la BD se genera automáticamente)
    datas=[('ico.ico', '.')],
    # Hidden imports - módulos usados dinámicamente
    hiddenimports=[
        'PySide6', 
        'PySide6.QtCore', 
        'PySide6.QtGui', 
        'PySide6.QtWidgets',
        'pandas',
        'openpyxl',
        'numpy',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure, a.zipped_data)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Sistema_Paola',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # <-- Sin consola (ventana GUI pura)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='ico.ico',  # <-- Ruta al ícono
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Sistema_Paola'
)