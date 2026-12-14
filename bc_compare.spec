# PyInstaller spec: one windowed .exe named "BC Compare".
# Build with: pyinstaller bc_compare.spec
a = Analysis(
    ["run_bc_compare.py"],
    pathex=["."],
    datas=[("bc_compare/ui", "bc_compare/ui")],
    hiddenimports=[],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="BC Compare",
    debug=False,
    strip=False,
    upx=False,
    console=False,
)
