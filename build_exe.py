"""
一键打包脚本 v2 (优化版)
用法: python build_exe.py

依赖: pip install pyinstaller
"""
import shutil, subprocess, sys, tempfile
from pathlib import Path

ROOT = Path(__file__).parent
DIST = ROOT / "dist"
VERSION = "1.1.0"
ICON = ROOT / "icon.ico"
PYINSTALLER_VENV = str(ROOT / ".venv" / "Scripts" / "pyinstaller.exe")
# System Python pyinstaller (has proper PyQt5 Qt5 plugins with non-ASCII path)
PYINSTALLER_SYS = str(Path.home() / "AppData" / "Local" / "Packages" /
    "PythonSoftwareFoundation.Python.3.13_qbz5n2kfra8p0" / "LocalCache" /
    "local-packages" / "Python313" / "Scripts" / "pyinstaller.exe")
# Use short path (no Chinese chars) to avoid PyInstaller Qt hook encoding bug
BUILD_TEMP = Path(tempfile.mkdtemp(prefix="dedup_build_"))

# ── 生成 exe 版本信息文件 ────────────────────────────────
_VERSION_RC_TEMPLATE = """\
VSVersionInfo(
  ffi=FixedFileInfo(
    filevers=({ver_major},{ver_minor},{ver_patch},0),
    prodvers=({ver_major},{ver_minor},{ver_patch},0),
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0,0)
  ),
  kids=[
    StringFileInfo(
      [
      StringTable(
        u'080404B0',
        [StringStruct(u'CompanyName', u''),
         StringStruct(u'FileDescription', u'DOCX 查重工具'),
         StringStruct(u'FileVersion', u'{version}'),
         StringStruct(u'InternalName', u'{name}'),
         StringStruct(u'LegalCopyright', u''),
         StringStruct(u'OriginalFilename', u'{name}.exe'),
         StringStruct(u'ProductName', u'Dedup'),
         StringStruct(u'ProductVersion', u'{version}')])
      ]),
    VarFileInfo([VarStruct(u'Translation', [2052, 1200])])
  ]
)
"""

def _write_version_rc(name: str) -> str:
    parts = VERSION.split(".")
    d = dict(version=VERSION, name=name, ver_major=parts[0], ver_minor=parts[1], ver_patch=parts[2] if len(parts) > 2 else "0")
    content = _VERSION_RC_TEMPLATE.format(**d)
    rc = ROOT / f"version_{name}.rc"
    rc.write_text(content, encoding="utf-8")
    return str(rc)


# ── 构建配置 ─────────────────────────────────────────────
SPECS = [
    {
        "name": "dedup",
        "console": True,
        "entry_src": "src.cli",
        "pyinstaller": "PYINSTALLER_VENV",
        "exclusions": [
            "PyQt5", "PyQt5.QtCore", "PyQt5.QtGui", "PyQt5.QtWidgets",
            "matplotlib", "pandas", "cryptography", "zmq", "notebook", "ipython",
            "scipy", "PIL.ImageQt",
        ],
    },
    {
        "name": "dedup-gui",
        "console": False,
        "entry_src": "src.gui.main_window",
        "pyinstaller": "PYINSTALLER_SYS",
        "exclusions": [
            "scipy", "matplotlib", "pandas", "cryptography", "zmq",
            "notebook", "ipython", "PIL.ImageQt",
        ],
    },
]


def build() -> None:
    # Clean previous dist only (build handled by temp dir)
    if DIST.exists():
        shutil.rmtree(DIST)
    DIST.mkdir(parents=True)

    # Write temporary bootstrap files
    for spec in SPECS:
        mod = spec["entry_src"]
        entry = ROOT / f"{spec['name']}_bootstrap.py"
        entry.write_text(
            f"import sys\nsys.path.insert(0, r'{ROOT}')\n"
            f"from {mod} import main\nsys.exit(main())\n",
            encoding="utf-8",
        )

    for spec in SPECS:
        name = spec["name"]
        entry = ROOT / f"{name}_bootstrap.py"
        is_console = spec["console"]
        exclusions = spec["exclusions"]
        version_rc = _write_version_rc(name)

        pyinstaller_var = spec["pyinstaller"]
        PYINSTALLER = globals()[pyinstaller_var]

        cmd = [
            PYINSTALLER, "--onefile",
            "--windowed" if not is_console else "--console",
            "--name", name,
            "--distpath", str(DIST),
            "--workpath", str(BUILD_TEMP),
            "--specpath", str(BUILD_TEMP),
            "--noconfirm",
            "--clean",
            # 版本信息
            "--version-file", version_rc,
            # 路径
            "--paths", str(ROOT),
        ]

        # 图标
        if ICON.exists():
            cmd += ["--icon", str(ICON)]

        # 排除模块
        for mod in exclusions:
            cmd += ["--exclude-module", mod]

        cmd += [str(entry)]

        print(f"[BUILD] {name} ...")
        subprocess.run(cmd, check=True)
        print(f"[OK] {name} built")

    # 生成 README.txt
    (DIST / "README.txt").write_text(
        f"DOCX 查重工具 v{VERSION}\n"
        f"{'=' * 30}\n\n"
        f"CLI:   dedup.exe --help\n"
        f"GUI:   双击 dedup-gui.exe\n\n"
        f"系统要求: Windows 7+\n"
        f"无需安装 Python\n"
    )

    # 生成 zip 分发包
    zip_name = ROOT / f"dedup-{VERSION}.zip"
    if zip_name.exists(): zip_name.unlink()
    shutil.make_archive(str(zip_name.with_suffix("")), "zip", DIST)
    print(f"[ZIP] {zip_name}")

    # 清理临时文件
    for f in ROOT.glob("*_bootstrap.py"): f.unlink()
    for f in ROOT.glob("version_*.rc"): f.unlink()
    # 清理临时构建目录
    if BUILD_TEMP.exists(): shutil.rmtree(BUILD_TEMP)

    # 结果
    print(f"\n{'=' * 40}")
    print(f"打包完成! 输出目录: {DIST}")
    for f in sorted(DIST.iterdir()):
        sz = f.stat().st_size
        print(f"  {f.name:20s}  {sz/1024/1024:.0f} MB")
    print(f"分发包: {zip_name}  ({zip_name.stat().st_size/1024/1024:.0f} MB)")


if __name__ == "__main__":
    build()
