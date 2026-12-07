# -*- mode: python ; coding: utf-8 -*-
# PyInstaller: gera a pasta dist/PD7Lab_ExtractorPDF/ (PD7Lab_ExtractorPDF.exe + _internal/).
# O instalador (installer.iss) empacota essa pasta.
#
# Gerar em pasta (onedir) em vez de arquivo único evita que o programa se
# descompacte a cada abertura, o que dispara alertas de antivírus e deixa a
# abertura e a leitura paralela dos PDFs mais lentas.

import os
import re

from PyInstaller.utils.hooks import collect_all

NOME = 'PD7Lab_ExtractorPDF'

# Versão única do programa: extrator/config.py
with open(os.path.join(SPECPATH, 'extrator', 'config.py'), encoding='utf-8') as f:
    VERSAO = re.search(r'^VERSAO = "([\d.]+)"', f.read(), re.M).group(1)
numeros = tuple(int(n) for n in (VERSAO.split('.') + ['0', '0', '0'])[:4])

# Propriedades do .exe (aba "Detalhes"): um .exe sem elas parece mais suspeito para antivírus.
arquivo_versao = os.path.join(workpath, 'versao_windows.txt')
os.makedirs(workpath, exist_ok=True)
with open(arquivo_versao, 'w', encoding='utf-8') as f:
    f.write(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={numeros}, prodvers={numeros}, mask=0x3f, flags=0x0,
                    OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('041604B0', [
      StringStruct('CompanyName', 'PD7Lab'),
      StringStruct('FileDescription', 'Extrator de Comprovantes PDF'),
      StringStruct('FileVersion', '{VERSAO}'),
      StringStruct('InternalName', '{NOME}'),
      StringStruct('LegalCopyright', 'PD7Lab'),
      StringStruct('OriginalFilename', '{NOME}.exe'),
      StringStruct('ProductName', 'PD7Lab Extrator de Comprovantes'),
      StringStruct('ProductVersion', '{VERSAO}')])]),
    VarFileInfo([VarStruct('Translation', [0x0416, 1200])])
  ]
)
""")

# Assets do customtkinter (temas, fontes, imagens) e do pdfplumber/pdfminer (charsets)
ctk_datas, ctk_binaries, ctk_hiddenimports = collect_all('customtkinter')
plumber_datas, plumber_binaries, plumber_hiddenimports = collect_all('pdfplumber')

added_files = [
    ('pd7.png', '.'),              # logo do tema escuro
    ('pd7lab-dark.jpeg', '.'),     # logo do tema claro
    ('pd7-escudo.ico', '.'),       # ícone
] + ctk_datas + plumber_datas

a = Analysis(
    ['get_proof.py'],
    pathex=[],
    binaries=ctk_binaries + plumber_binaries,
    datas=added_files,
    hiddenimports=[
        'PIL._tkinter_finder',
        'PIL.Image',
        'PIL.ImageTk',
        'customtkinter',
        'darkdetect',
        'pypdf',
        'extrator.ui.app',
    ] + ctk_hiddenimports + plumber_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name=NOME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                      # UPX desativado para evitar falsos positivos de antivírus
    console=False,                  # Sem janela de console (GUI apenas)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch='x86_64',
    codesign_identity=None,
    entitlements_file=None,
    icon='pd7-escudo.ico',
    version=arquivo_versao,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name=NOME,
)
