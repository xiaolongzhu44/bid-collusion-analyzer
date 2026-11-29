"""Application entry point for 围串标风险智能分析系统."""

from __future__ import annotations

import io
import os
import sys
from pathlib import Path


def _configure_runtime_paths() -> Path:
    """Configure sys.path and std streams safely for both source and frozen PyInstaller runs."""
    if getattr(sys, "frozen", False):
        base_dir = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    else:
        base_dir = Path(__file__).resolve().parent

    base_str = str(base_dir)
    if base_str not in sys.path:
        sys.path.insert(0, base_str)

    # PyInstaller --windowed builds on Windows leave sys.stdout/stderr as None
    if sys.stdout is None:
        sys.stdout = io.StringIO()
    if sys.stderr is None:
        sys.stderr = io.StringIO()

    return base_dir


def _run_self_test() -> int:
    """Run an automated headless smoke test of demo generation, analysis, and export."""
    import tempfile

    from src.analyzer import analyze_quotes
    from src.demo_generator import generate_demo_quotes
    from src.excel_reader import load_quotes
    from src.exporter import export_excel_report, export_html_report

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        demo_files = generate_demo_quotes(tmp_path / "demo")
        quotes = load_quotes(demo_files, mode="auto")
        report = analyze_quotes(quotes)
        xlsx_out = export_excel_report(report, str(tmp_path / "report.xlsx"))
        html_out = export_html_report(report, str(tmp_path / "report.html"))
        if not Path(xlsx_out).exists() or not Path(html_out).exists():
            return 1
        if report.total_suppliers < 2 or not report.findings:
            return 2
    return 0


def main() -> None:
    _configure_runtime_paths()

    if "--self-test" in sys.argv[1:]:
        raise SystemExit(_run_self_test())

    from src.gui import launch_gui

    launch_gui()


if __name__ == "__main__":
    main()