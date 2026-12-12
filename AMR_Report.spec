# -*- mode: python ; coding: utf-8 -*-
# สร้าง exe:  pyinstaller AMR_Report.spec   (บน Windows)
import os
datas = [('web', 'web'), ('assets', 'assets')]
if os.path.isdir('fonts'):
    datas.append(('fonts', 'fonts'))
a = Analysis(['app.py'], pathex=['.'], datas=datas,
             hiddenimports=['tkinter', 'tkinter.filedialog', 'docx', 'openpyxl', 'xlrd', 'pypdf', 'pypdfium2', 'reportlab', 'PIL', 'docx2pdf', 'win32com', 'win32com.client', 'pythoncom', 'pywintypes', 'tqdm'],
             excludes=['IPython', 'pytest'])
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='AMR_Report', console=False,
          icon='assets/app.ico', upx=False, runtime_tmpdir=None)
