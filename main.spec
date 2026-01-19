# -*- mode: python -*-
from pathlib import Path
block_cipher = None

spec_file = globals().get('__file__')
project_dir = Path(spec_file).resolve().parent if spec_file else Path.cwd()

a = Analysis(
    ['main.py'],
    datas=[(str(project_dir / 'templates.json'), '.')],
    hiddenimports=[],
    excludes=['PyQt5', 'PyQt5.QtWidgets'],
    base=None,
)
pyz = PYZ(a.pure, a.zipped_data,
             cipher=block_cipher)
exe = EXE(pyz,
          a.scripts,
          [],
          exclude_binaries=True,
          name='main',
          debug=False,
          bootloader_ignore_signals=False,
          strip=False,
          upx=True,
          console=False)
coll = COLLECT(exe,
               a.binaries,
               a.zipfiles,
               a.datas,
               strip=False,
               upx=True,
               name='main')
