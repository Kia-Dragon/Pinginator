"""Entry script for the PyInstaller build (PyInstaller needs a plain script, not a package __main__).

Hidden build check:  Pinginator.exe --self-test <folder> [<workbook.xlsx>]
runs the real ping / report / workbook code inside the .exe without showing the window, and
writes <folder>\\self_test.txt (the .exe has no console to print to).
"""

import sys


def self_test(folder: str, workbook: str | None) -> int:
    import shutil
    import traceback
    from datetime import datetime
    from pathlib import Path

    out = Path(folder)
    out.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    ok = True

    def step(name, func):
        nonlocal ok
        try:
            lines.append(f"PASS  {name}: {func()}")
        except Exception:
            ok = False
            lines.append(f"FAIL  {name}:\n{traceback.format_exc()}")

    from pinginator import __version__
    from pinginator.models import PingResult, RunInfo
    from pinginator.pinger import check_target
    from pinginator.report import EXPORT_FORMATS, export_report
    from pinginator.settings import is_frozen, reports_dir, settings_path

    lines.append(f"Pinginator {__version__}  frozen={is_frozen()}  python={sys.version.split()[0]}")
    lines.append(f"settings: {settings_path()}")
    lines.append(f"reports:  {reports_dir()}")

    results: list[PingResult] = []

    def pings():
        started = datetime.now()
        for i, target in enumerate(["127.0.0.1", "192.0.2.1", "nonexistent-host.invalid"], start=1):
            o = check_target(target, 500, retry_delay=0.2)
            results.append(PingResult(1, i, target, o.resolved_ip, o.reachable, o.status, o.attempts,
                                      o.response_ms, datetime.now(), o.detail))
        took = (datetime.now() - started).total_seconds()
        return ", ".join(f"{r.target}={r.status}" for r in results) + f" ({took:.1f} s)"

    step("ping", pings)
    info = RunInfo(started=datetime.now(), timeout_ms=500, loop_enabled=False, max_loops=1, retries=1,
                   retry_delay_s=0.2, target_count=len(results), delays_used=[0], ended=datetime.now(),
                   stop_reason="completed")
    for fmt, spec in EXPORT_FORMATS.items():
        path = out / f"self_test_report{spec.extension}"
        step(f"export {fmt}", lambda f=fmt, p=path: (export_report(f, p, results, info), f"{p.stat().st_size} bytes")[1])

    if workbook:
        def colors():
            from pinginator.workbook_colorizer import apply_color_plan, plan_color_update
            src = out / "self_test_workbook.xlsx"
            shutil.copy2(workbook, src)
            plan = plan_color_update(src, results)
            res = apply_color_plan(plan, out / "self_test_workbook_out.xlsx", overwrite=False)
            return f"{len(plan.changes)} change(s), legend tabs {res.legend_sheets}, log {res.log_row}"
        step("workbook update", colors)

    def window():
        import tkinter as tk
        from pinginator.gui import PinginatorApp
        root = tk.Tk()
        root.withdraw()
        app = PinginatorApp(root)
        root.update()
        title, columns = root.title(), len(app.tree["columns"])
        root.destroy()
        return f"window '{title}' with {columns} columns"

    step("window", window)
    lines.append("RESULT: " + ("ALL PASSED" if ok else "FAILED"))
    (out / "self_test.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return 0 if ok else 1


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--self-test":
        sys.exit(self_test(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None))
    from pinginator.gui import main
    main()
