# -*- mode: python ; coding: utf-8 -*-
a = Analysis(['kpi_portable.py'], pathex=[], binaries=[], datas=[], hiddenimports=['reportlab','PIL'], hookspath=[], hooksconfig={}, runtime_hooks=[], excludes=[], noarchive=False, optimize=0)
pyz = PYZ(a.pure)
exe = EXE(pyz,a.scripts,a.binaries,a.datas,[],name='MGA_KPI_Portable',debug=False,bootloader_ignore_signals=False,strip=False,upx=False,console=False,disable_windowed_traceback=False,icon=['assets\\logo_mga.ico'])
