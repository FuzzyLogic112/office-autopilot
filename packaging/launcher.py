#!/usr/bin/env python3
"""OfficeAutoPilot 独立可执行文件启动器（PyInstaller 入口）。

两种使用方式：

1. **桌面模式（默认，不带子命令）**::

       OfficeAutoPilot                 # 自动挑选 8765 起的一个空闲本地端口，并打开默认浏览器
       OfficeAutoPilot --no-browser    # 不自动打开浏览器（适合服务器 / 自动化测试）
       OfficeAutoPilot --port 9000     # 指定端口
       OfficeAutoPilot --data-dir DIR  # 指定数据目录（上传 / 输出 / 配方 / 日志）

2. **命令行透传**: 第一个参数是已知 CLI 子命令时，直接交给 ``cli.py``::

       OfficeAutoPilot doctor --json
       OfficeAutoPilot inspect 文件.docx
       OfficeAutoPilot batch-fill -t 模板.docx -d 数据.xlsx -o out/
       OfficeAutoPilot excel merge -i a.xlsx b.xlsx -o 合并.xlsx
       OfficeAutoPilot word replace -i a.docx --find 2025 --replace 2026
       OfficeAutoPilot ppt blueprint 蓝图.json -o deck.pptx
       OfficeAutoPilot ppt from-excel 数据.xlsx -o chart.pptx
       OfficeAutoPilot pdf merge -i a.pdf b.pdf -o merged.pdf
       OfficeAutoPilot watch list --json
       OfficeAutoPilot workflow run 配方.json --base-dir sample_data
       OfficeAutoPilot make-samples --out 示例目录
       OfficeAutoPilot convert-pdf -i a.docx -o pdf/
       OfficeAutoPilot serve --port 8765

程序 100% 本地运行、零 AI、零外部 CDN，仅监听 127.0.0.1 回环地址。
"""
from __future__ import annotations

import argparse
import os
import socket
import sys
import threading
import webbrowser
from pathlib import Path
from typing import List, Optional

APP_NAME = "OfficeAutoPilot"
APP_NAME_CN = "办公自动驾驶"

# 已知 CLI 子命令：第一个参数命中时直接透传给 cli.py（含 serve）
CLI_COMMANDS = {
    "inspect",
    "batch-fill",
    "excel",
    "word",
    "ppt",
    "pdf",
    "watch",
    "convert-pdf",
    "workflow",
    "doctor",
    "make-samples",
    "serve",
}

FROZEN = bool(getattr(sys, "frozen", False))


def _resource_dir() -> Path:
    """打包运行时资源解压目录；源码运行时为项目根目录。"""
    if FROZEN and hasattr(sys, "_MEIPASS"):
        return Path(getattr(sys, "_MEIPASS"))  # type: ignore[arg-type]
    return Path(__file__).resolve().parent.parent


def _ensure_import_path() -> Path:
    root = _resource_dir()
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    return root


def _default_data_dir() -> Path:
    """独立可执行文件默认的持久化用户数据目录（跨平台）。"""
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or os.path.join(
            os.path.expanduser("~"), "AppData", "Local"
        )
        return Path(base) / APP_NAME / "data"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / APP_NAME / "data"
    base = os.environ.get("XDG_DATA_HOME") or os.path.join(
        os.path.expanduser("~"), ".local", "share"
    )
    return Path(base) / "office-autopilot" / "data"


def _prepare_runtime_env() -> None:
    """冻结运行时：设置持久化数据目录、统一 UTF-8 输出。"""
    # Windows 控制台重定向时默认可能是本地代码页，统一为 UTF-8 便于 JSON / 中文输出
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
        except Exception:
            pass
    if FROZEN and not os.environ.get("OAP_DATA_DIR"):
        os.environ["OAP_DATA_DIR"] = str(_default_data_dir())


def _port_is_free(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind((host, port))
            return True
        except OSError:
            return False


def _find_free_port(host: str, start: int = 8765, attempts: int = 100) -> int:
    for port in range(start, start + attempts):
        if port > 65535:
            break
        if _port_is_free(host, port):
            return port
    raise RuntimeError(f"在 {host} 上从 {start} 起尝试了 {attempts} 个端口，均被占用")


def _version() -> str:
    try:
        from engine import __version__  # noqa: WPS433

        return __version__
    except Exception:
        return "1.0.0"


def _launcher_parser() -> argparse.ArgumentParser:
    epilog = (
        "CLI 子命令（直接透传给 cli.py，均支持 --json）：\n"
        "  doctor, inspect, batch-fill, excel, word, ppt, workflow,\n"
        "  make-samples, convert-pdf, serve\n\n"
        "示例：\n"
        f"  {APP_NAME}                     启动本地 Web 工作台（自动找空闲端口并打开浏览器）\n"
        f"  {APP_NAME} --no-browser        启动但不自动打开浏览器\n"
        f"  {APP_NAME} doctor --json       环境自检（JSON 输出）\n"
        f"  {APP_NAME} make-samples --out 目录\n"
    )
    p = argparse.ArgumentParser(
        prog=APP_NAME,
        description=f"{APP_NAME}（{APP_NAME_CN}）· 100% 本地运行 · 零 AI · 离线可用的 Office 自动化套件",
        epilog=epilog,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("--host", default="127.0.0.1", help="监听地址（默认 127.0.0.1，仅本机回环）")
    p.add_argument("--port", type=int, default=None, help="监听端口（默认从 8765 起自动寻找空闲端口）")
    p.add_argument("--no-browser", action="store_true", help="不自动打开默认浏览器")
    p.add_argument("--data-dir", default=None, help="数据目录（默认用户数据目录或 ./data）")
    p.add_argument("--version", action="version", version=f"{APP_NAME} {_version()}")
    return p


def _run_desktop(args: argparse.Namespace) -> int:
    """启动本地 Web 工作台（Flask + werkzeug），支持干净的 Ctrl+C 退出。"""
    _ensure_import_path()
    host = args.host or "127.0.0.1"
    if args.port is not None:
        port = int(args.port)
        if not (1 <= port <= 65535):
            print(f"✗ 无效端口：{port}（应为 1-65535）", file=sys.stderr)
            return 2
        if not _port_is_free(host, port):
            print(f"✗ 端口 {port} 已被占用；请换一个 --port，或不传 --port 让程序自动寻找空闲端口。",
                  file=sys.stderr)
            return 1
    else:
        try:
            port = _find_free_port(host, 8765)
        except RuntimeError as exc:
            print(f"✗ 无法找到空闲端口：{exc}", file=sys.stderr)
            return 1

    import server  # noqa: WPS433  （延迟导入，避免 CLI 子命令多加载 Flask）

    if FROZEN:
        web_dir = _resource_dir() / "web"
        if web_dir.exists():
            server.WEB_DIR = web_dir

    try:
        app = server.create_app(data_dir=args.data_dir)
        from werkzeug.serving import make_server

        httpd = make_server(host, port, app, threaded=True)
    except Exception as exc:  # noqa: BLE001
        print(f"✗ 启动本地服务失败：{exc}", file=sys.stderr)
        return 1

    url = f"http://{host}:{port}/"
    data_dir = os.environ.get("OAP_DATA_DIR") if args.data_dir is None else args.data_dir
    print("=" * 64, flush=True)
    print(f"  {APP_NAME}（{APP_NAME_CN}）v{_version()} · 本地工作台", flush=True)
    print(f"  访问地址：{url}", flush=True)
    if data_dir:
        print(f"  数据目录：{data_dir}", flush=True)
    print("  · 100% 本地运行 · 零 AI · 零外部 CDN · 仅监听本机回环地址", flush=True)
    print("  · 按 Ctrl+C 停止服务", flush=True)
    print("=" * 64, flush=True)

    if not args.no_browser:
        timer = threading.Timer(0.9, lambda: webbrowser.open(url))
        timer.daemon = True
        timer.start()

    # 让 SIGINT / SIGTERM 都走与 Ctrl+C 相同的清理路径
    # （后台启动的进程可能继承 SIGINT=忽略，这里显式注册以确保能干净退出）
    try:
        import signal

        def _handle_stop(signum, frame):  # noqa: ANN001
            raise KeyboardInterrupt

        for _sig_name in ("SIGINT", "SIGTERM"):
            _sig = getattr(signal, _sig_name, None)
            if _sig is not None:
                try:
                    signal.signal(_sig, _handle_stop)
                except Exception:
                    pass
    except Exception:
        pass

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            httpd.server_close()
        except Exception:
            pass
        print("\n已停止本地服务，感谢使用 OfficeAutoPilot。", flush=True)
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    _prepare_runtime_env()
    raw = list(sys.argv[1:] if argv is None else argv)

    # 1) CLI 子命令透传：与非冻结版 python cli.py <子命令> 完全一致
    if raw and raw[0] in CLI_COMMANDS:
        _ensure_import_path()
        import cli  # noqa: WPS433

        return int(cli.main(raw))

    # 2) 桌面模式 / 启动器自身参数
    parser = _launcher_parser()
    args = parser.parse_args(raw)
    return _run_desktop(args)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except KeyboardInterrupt:
        print("\n已取消", file=sys.stderr)
        sys.exit(130)
