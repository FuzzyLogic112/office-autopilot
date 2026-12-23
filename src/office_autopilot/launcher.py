from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path

import uvicorn

from office_autopilot import __version__, runtime
from office_autopilot.config import get_config
from office_autopilot.core.converter import get_capabilities
from office_autopilot.web.app import create_app


def _redirect_windowed_stdio(log_dir: Path) -> None:
    """In PyInstaller --windowed mode, sys.stdout/stderr are None; redirect safely to a log file."""
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / "officeautopilot.log"
    if sys.stdout is None:
        sys.stdout = open(log_path, "a", encoding="utf-8", buffering=1)  # noqa: SIM115
    elif hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if sys.stderr is None:
        sys.stderr = open(log_path, "a", encoding="utf-8", buffering=1)  # noqa: SIM115
    elif hasattr(sys.stderr, "reconfigure"):
        try:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _open_folder(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def _run_tk_control_panel(url: str, runs_dir: Path, caps: dict, on_quit) -> None:
    import tkinter as tk

    win = tk.Tk()
    win.title(f"办公自动驾驶 · OfficeAutoPilot v{__version__}")
    win.geometry("460x285")
    win.resizable(False, False)
    win.configure(bg="#EBF1F8")

    # Center window on screen
    win.update_idletasks()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry(f"460x285+{(sw - 460) // 2}+{(sh - 285) // 2}")

    ui_font = "Microsoft YaHei UI" if sys.platform.startswith("win") else ("PingFang SC" if sys.platform == "darwin" else "DejaVu Sans")
    mono_font = "Consolas" if sys.platform.startswith("win") else ("Menlo" if sys.platform == "darwin" else "DejaVu Sans Mono")

    # Optional icon if bundled (Windows .ico)
    if sys.platform.startswith("win"):
        for ico_cand in (
            runtime.get_bundle_dir() / "packaging" / "app.ico",
            runtime.get_app_dir() / "app.ico",
        ):
            if ico_cand.is_file():
                try:
                    win.iconbitmap(str(ico_cand))
                except Exception:
                    pass
                break

    card = tk.Frame(win, bg="#FFFFFF", bd=0, highlightthickness=1, highlightbackground="#D4DFEC")
    card.pack(fill="both", expand=True, padx=18, pady=18)

    header = tk.Frame(card, bg="#FFFFFF")
    header.pack(fill="x", padx=20, pady=(18, 6))

    badge = tk.Label(
        header,
        text=" 运行中 ",
        bg="#E6F4EC",
        fg="#157347",
        font=(ui_font, 9, "bold"),
        padx=6,
        pady=2,
    )
    badge.pack(side="right")

    tk.Label(
        header,
        text="办公自动驾驶 · OfficeAutoPilot",
        bg="#FFFFFF",
        fg="#111C2A",
        font=(ui_font, 13, "bold"),
    ).pack(side="left")

    lo_status = (
        "已集成内置便携 LibreOffice"
        if caps.get("libreoffice_bundled")
        else ("已检测到系统 LibreOffice" if caps.get("libreoffice_available") else "未安装 LibreOffice（核心三件套正常）")
    )
    tk.Label(
        card,
        text=f"纯本地离线 · 零 AI · 原文件只读保护\n{lo_status}",
        bg="#FFFFFF",
        fg="#44546A",
        justify="left",
        font=(ui_font, 9),
    ).pack(anchor="w", padx=20, pady=(2, 10))

    url_box = tk.Frame(card, bg="#F3F7FC", highlightthickness=1, highlightbackground="#DCE6F2")
    url_box.pack(fill="x", padx=20, pady=(0, 14))
    tk.Label(
        url_box,
        text=f"访问地址：{url}",
        bg="#F3F7FC",
        fg="#0071E3",
        font=(mono_font, 10, "bold"),
        padx=10,
        pady=7,
    ).pack(anchor="w")

    btn_row = tk.Frame(card, bg="#FFFFFF")
    btn_row.pack(fill="x", padx=20, pady=(2, 12))

    tk.Button(
        btn_row,
        text="在浏览器中打开工作台",
        command=lambda: webbrowser.open(url),
        bg="#0071E3",
        fg="#FFFFFF",
        activebackground="#005EC0",
        activeforeground="#FFFFFF",
        relief="flat",
        font=(ui_font, 10, "bold"),
        padx=14,
        pady=8,
        cursor="hand2",
    ).pack(side="left", fill="x", expand=True, padx=(0, 8))

    tk.Button(
        btn_row,
        text="打开输出目录",
        command=lambda: _open_folder(runs_dir),
        bg="#EDF2F8",
        fg="#111C2A",
        activebackground="#DDE7F2",
        relief="flat",
        font=(ui_font, 9),
        padx=12,
        pady=8,
        cursor="hand2",
    ).pack(side="left")

    foot = tk.Frame(card, bg="#FFFFFF")
    foot.pack(fill="x", padx=20, pady=(0, 10))
    tk.Label(
        foot,
        text="关闭此窗口将自动安全停止本地服务",
        bg="#FFFFFF",
        fg="#6B7C93",
        font=(ui_font, 9),
    ).pack(side="left")
    tk.Button(
        foot,
        text="安全退出",
        command=lambda: _handle_close(),
        bg="#FEECEB",
        fg="#B42318",
        activebackground="#FAD7D4",
        relief="flat",
        font=(ui_font, 9),
        padx=10,
        pady=3,
        cursor="hand2",
    ).pack(side="right")

    def _handle_close() -> None:
        on_quit()
        win.destroy()

    win.protocol("WM_DELETE_WINDOW", _handle_close)
    win.mainloop()


CLI_COMMANDS = {
    "doctor",
    "init-samples",
    "serve",
    "excel",
    "template",
    "docs",
    "pdf",
    "ppt",
    "pipeline",
    "watch",
}


def _run_cli_passthrough(argv: list[str]) -> int:
    import click

    from office_autopilot.cli.main import _ensure_utf8_stdio, cli as cli_group

    # Frozen Windows builds ignore PYTHONIOENCODING; make CJK CLI output safe before Click runs.
    _ensure_utf8_stdio()
    try:
        rv = cli_group.main(args=argv, prog_name="OfficeAutoPilot", standalone_mode=False)
        return int(rv or 0)
    except click.exceptions.Exit as exc:
        return int(exc.exit_code)
    except click.ClickException as exc:
        exc.show()
        return int(exc.exit_code)
    except SystemExit as exc:
        code = exc.code
        return int(code) if isinstance(code, int) else (0 if code is None else 1)


def main(argv: list[str] | None = None) -> int:
    raw_args = list(sys.argv[1:] if argv is None else argv)

    # 1) CLI subcommands pass straight through to the Click CLI (works in frozen exe too)
    if raw_args and raw_args[0] in CLI_COMMANDS:
        return _run_cli_passthrough(raw_args)

    parser = argparse.ArgumentParser(description="OfficeAutoPilot（办公自动驾驶）免安装图形启动器")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--no-gui", action="store_true", help="不弹出图形控制窗口，仅后台运行本地服务")
    parser.add_argument("--data-dir", default=None, help="数据目录（运行记录 / 自定义配方 / 监控数据）")
    parser.add_argument("--headless-check", action="store_true", help="启动服务自检后自动退出（用于打包验收）")
    parser.add_argument("--check-file", default=None, help="将 --headless-check 自检 JSON 写入指定文件路径")
    parser.add_argument("--version", action="version", version=f"OfficeAutoPilot {__version__}")
    args = parser.parse_args(raw_args)

    if args.data_dir:
        base = Path(args.data_dir).expanduser().resolve()
        os.environ.setdefault("OFFICEAUTOPILOT_RUNS_DIR", str(base / "runs"))
        os.environ.setdefault("OFFICEAUTOPILOT_USER_RECIPES_DIR", str(base / "user_recipes"))
        os.environ.setdefault("OFFICEAUTOPILOT_WATCHER_DIR", str(base / "watcher_data"))

    cfg = get_config()
    _redirect_windowed_stdio(cfg.runs_dir.parent)

    # Single-instance friendly: if already running, open browser tab directly instead of crashing
    if not args.headless_check and not args.no_gui:
        existing_url = runtime.detect_running_workbench(args.host, start_port=args.port)
        if existing_url:
            if not args.no_browser:
                webbrowser.open(existing_url)
            return 0

    port = runtime.find_free_port(args.host, preferred_port=args.port)
    url = f"http://{args.host}:{port}"
    app = create_app(cfg)
    caps = get_capabilities(cfg)

    uvi_config = uvicorn.Config(app, host=args.host, port=port, log_config=None, access_log=False)
    server = uvicorn.Server(uvi_config)
    server.install_signal_handlers = lambda: None  # safe inside background thread

    thread = threading.Thread(target=server.run, daemon=True)
    thread.start()

    ready = runtime.wait_until_ready(url, timeout_seconds=20.0)
    if not ready:
        server.should_exit = True
        return 1

    if args.headless_check:
        payload = {
            "ok": True,
            "version": __version__,
            "url": url,
            "standalone_bundle": caps["standalone_bundle"],
            "libreoffice_available": caps["libreoffice_available"],
            "libreoffice_bundled": caps["libreoffice_bundled"],
            "libreoffice_path": caps["libreoffice_path"],
            "cjk_font": caps["cjk_font"],
            "cjk_font_bundled": caps.get("cjk_font_bundled", False),
            "pdf_toolbox": caps.get("pdf_toolbox", True),
            "python_version": caps["python_version"],
        }
        print(f"HEADLESS_CHECK_OK {json.dumps(payload, ensure_ascii=False)}")
        if args.check_file:
            cf = Path(args.check_file)
            cf.parent.mkdir(parents=True, exist_ok=True)
            cf.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        server.should_exit = True
        thread.join(timeout=5.0)
        return 0

    if not args.no_browser:
        webbrowser.open(url)

    def _stop_server() -> None:
        server.should_exit = True
        thread.join(timeout=3.0)

    if args.no_gui:
        try:
            thread.join()
        except KeyboardInterrupt:
            _stop_server()
        return 0

    try:
        _run_tk_control_panel(url, cfg.runs_dir, caps, _stop_server)
    except Exception:
        # Fallback if tkinter display unavailable
        try:
            thread.join()
        except KeyboardInterrupt:
            _stop_server()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
