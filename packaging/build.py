"""Build dist\\Pinginator.exe and dist\\Pinginator-<version>.zip.

Run through build_exe.bat (it prepares build\\venv first), or directly:
    build\\venv\\Scripts\\python packaging\\build.py
"""

from __future__ import annotations

import re
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PACKAGING = ROOT / "packaging"
BUILD = ROOT / "build"
DIST = ROOT / "dist"


def version() -> str:
    text = (ROOT / "pinginator" / "__init__.py").read_text(encoding="utf-8")
    return re.search(r'__version__\s*=\s*"([^"]+)"', text).group(1)


def write_version_file(ver: str) -> Path:
    """Windows file details (right-click > Properties > Details)."""
    parts = [int(p) for p in re.findall(r"\d+", ver)[:4]]
    parts += [0] * (4 - len(parts))
    nums = ", ".join(str(p) for p in parts)
    text = f"""# UTF-8
VSVersionInfo(
  ffi=FixedFileInfo(filevers=({nums}), prodvers=({nums}), mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040904B0', [
      StringStruct('FileDescription', 'Pinginator - sequential ping checker'),
      StringStruct('FileVersion', '{ver}'),
      StringStruct('InternalName', 'Pinginator'),
      StringStruct('OriginalFilename', 'Pinginator.exe'),
      StringStruct('ProductName', 'Pinginator'),
      StringStruct('ProductVersion', '{ver}'),
      StringStruct('LegalCopyright', 'CC0 1.0 - public domain')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
"""
    path = BUILD / "version_info.txt"
    path.parent.mkdir(exist_ok=True)
    path.write_text(text, encoding="utf-8")
    return path


def build_exe(ver: str) -> Path:
    import PyInstaller.__main__

    icon = PACKAGING / "pinginator.ico"
    PyInstaller.__main__.run([
        str(PACKAGING / "pinginator_launcher.py"),
        "--name", "Pinginator",
        "--onefile",
        "--windowed",
        "--noconfirm",
        "--clean",
        "--icon", str(icon),
        "--add-data", f"{icon};.",                      # window icon at runtime
        "--version-file", str(write_version_file(ver)),
        "--paths", str(ROOT),
        "--distpath", str(DIST),
        "--workpath", str(BUILD / "pyinstaller"),
        "--specpath", str(BUILD),
        # Not used by Pinginator; keeps the .exe smaller.
        "--exclude-module", "PIL",
        "--exclude-module", "numpy",
        "--exclude-module", "pandas",
    ])
    exe = DIST / "Pinginator.exe"
    if not exe.is_file():
        sys.exit("Build failed: dist\\Pinginator.exe was not created.")
    return exe


def make_zip(exe: Path, ver: str) -> Path:
    out = DIST / f"Pinginator-{ver}.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(exe, "Pinginator.exe")
        z.write(PACKAGING / "Quick Start.txt", "Quick Start.txt")
        z.write(ROOT / "samples" / "example_targets.txt", "example_targets.txt")
    return out


def main() -> None:
    ver = version()
    if DIST.exists():
        shutil.rmtree(DIST)
    exe = build_exe(ver)
    archive = make_zip(exe, ver)
    mb = lambda p: p.stat().st_size / 1_048_576
    print(f"\nPinginator {ver}")
    print(f"  {exe}  ({mb(exe):.1f} MB)")
    print(f"  {archive}  ({mb(archive):.1f} MB)  <- give this to co-workers")


if __name__ == "__main__":
    main()
