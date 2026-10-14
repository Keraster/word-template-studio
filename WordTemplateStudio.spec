# Build with: python -m PyInstaller --clean --noconfirm WordTemplateStudio.spec
a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[('examples', 'examples')],
    hiddenimports=['win32com.client', 'pythoncom', 'pywintypes', 'pymupdf'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['numpy', 'pandas', 'scipy', 'matplotlib', 'IPython', 'pytest',
              'PyQt5', 'PyQt6', 'PySide6', 'sqlalchemy', 'sympy', 'cv2'],
    noarchive=False,
    optimize=1,
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='WordTemplateStudio',
    debug=False, bootloader_ignore_signals=False, strip=False, upx=False,
    console=False, disable_windowed_traceback=False)
