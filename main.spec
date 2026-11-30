# -*- mode: python ; coding: utf-8 -*-
# Executável portátil em arquivo único: logo e papel timbrado ficam EMBUTIDOS.
# Gere com:  python build_exe.py   (cria o ícone e as informações de versão antes)

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('logo_crtrj.png', '.'),
        ('PAPEL TIMBRADO ATUALIZADO_09_2025.pdf', '.'),
    ],
    hiddenimports=['PySide6.QtSvg'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Pacotes presentes no ambiente mas não usados pelo app (reduz o tamanho).
    excludes=['tkinter', 'matplotlib', 'numpy', 'weasyprint', 'docx', 'PyPDF2',
              'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets', 'PySide6.QtQml',
              'PySide6.QtQuick', 'PySide6.Qt3DCore', 'PySide6.QtMultimedia', 'PySide6.QtPdf'],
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
    name='CRT_Assist',
    icon='build/recursos/crt_assist.ico',
    version='build/recursos/versao_info.txt',
    uac_admin=True,          # o Windows pede elevação ao abrir (rotinas administrativas)
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,               # UPX aumenta falsos positivos de antivírus
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,           # aplicativo gráfico, sem janela de console
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
