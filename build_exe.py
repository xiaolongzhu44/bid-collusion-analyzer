"""Build standalone Windows executable for 围串标风险智能分析系统 using PyInstaller."""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path


DEFAULT_APP_NAME = "围串标风险分析工具"
ASCII_APP_NAME = "BidCollusionAnalyzer"


def build_executable(app_name: str = DEFAULT_APP_NAME, clean: bool = True) -> Path:
    """Package main.py into a standalone --onefile --windowed Windows .exe."""
    project_root = Path(__file__).resolve().parent
    entry_script = project_root / "main.py"
    if not entry_script.is_file():
        raise FileNotFoundError(f"Entry script not found: {entry_script}")

    dist_dir = project_root / "dist"
    build_dir = project_root / "build"

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--onefile",
        "--windowed",
        "--name",
        app_name,
        "--paths",
        str(project_root),
        "--distpath",
        str(dist_dir),
        "--workpath",
        str(build_dir),
        "--specpath",
        str(project_root),
        "--hidden-import",
        "openpyxl",
        "--hidden-import",
        "et_xmlfile",
        "--hidden-import",
        "numpy",
        "--hidden-import",
        "tkinter",
        "--hidden-import",
        "tkinter.ttk",
        "--hidden-import",
        "tkinter.filedialog",
        "--hidden-import",
        "tkinter.messagebox",
        # Exclude unused heavy scientific/ML libraries installed in host Python
        "--exclude-module",
        "matplotlib",
        "--exclude-module",
        "scipy",
        "--exclude-module",
        "pandas",
        "--exclude-module",
        "tensorflow",
        "--exclude-module",
        "keras",
        "--exclude-module",
        "cv2",
        "--exclude-module",
        "IPython",
        "--exclude-module",
        "pytest",
    ]
    if clean:
        cmd.append("--clean")
    cmd.append(str(entry_script))

    print("Running PyInstaller command:")
    print(" ".join(cmd))
    subprocess.run(cmd, cwd=str(project_root), check=True)

    exe_path = dist_dir / f"{app_name}.exe"
    if not exe_path.is_file():
        raise FileNotFoundError(f"Expected executable not found after build: {exe_path}")

    size_bytes = exe_path.stat().st_size
    size_mb = size_bytes / (1024 * 1024)
    print(f"Build succeeded: {exe_path} ({size_bytes:,} bytes / {size_mb:.2f} MB)")
    return exe_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Build standalone .exe for Bid Collusion Analyzer.")
    parser.add_argument("--ascii", action="store_true", help="Use ASCII executable name BidCollusionAnalyzer.exe")
    parser.add_argument("--name", default=None, help="Custom executable name (without .exe)")
    parser.add_argument("--no-clean", action="store_true", help="Skip PyInstaller --clean")
    args = parser.parse_args()

    target_name = args.name or (ASCII_APP_NAME if args.ascii else DEFAULT_APP_NAME)
    build_executable(app_name=target_name, clean=not args.no_clean)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())