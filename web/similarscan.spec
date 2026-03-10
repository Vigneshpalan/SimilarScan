# similarscan.spec
# Run with: pyinstaller similarscan.spec

import os
import streamlit
import sys
from pathlib import Path

streamlit_path = Path(streamlit.__file__).parent

a = Analysis(
    ['launcher.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('app.py', '.'),
        (str(streamlit_path), 'streamlit'),
    ],
    hiddenimports=[
        'streamlit',
        'streamlit.web.cli',
        'streamlit.runtime.scriptrunner',
        'pandas',
        'rapidfuzz',
        'rapidfuzz.fuzz',
        'openpyxl',
        'xlrd',
        'altair',
        'pyarrow',
        'click',
        'packaging',
        'importlib_metadata',
        'attr',
        'attrs',
        'tornado',
        'PIL',
        'pydeck',
        'validators',
        'gitpython',
    ],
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
    a.binaries,
    a.datas,
    [],
    name='SimilarScan',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,       # set False to hide the terminal window (can make debugging harder)
    icon=None,          # add an .ico file path here if you have one
)
