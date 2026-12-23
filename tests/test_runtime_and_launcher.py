from __future__ import annotations

import socket
import subprocess
from pathlib import Path

from office_autopilot import runtime
from office_autopilot.config import AppConfig
from office_autopilot.core import converter


def test_bundled_libreoffice_takes_priority_over_system_install(tmp_path: Path, monkeypatch):
    fake_lo = tmp_path / "runtime" / "LibreOffice" / "program" / "soffice.com"
    fake_lo.parent.mkdir(parents=True, exist_ok=True)
    fake_lo.write_text("fake", encoding="utf-8")

    monkeypatch.delenv("OFFICEAUTOPILOT_SOFFICE_PATH", raising=False)
    monkeypatch.setattr(runtime, "get_app_dir", lambda: tmp_path)
    monkeypatch.setattr(runtime, "get_bundle_dir", lambda: tmp_path)

    detected = converter.detect_libreoffice()
    assert detected == fake_lo

    caps = converter.get_capabilities(AppConfig(base_dir=tmp_path))
    assert caps["libreoffice_available"] is True
    assert caps["libreoffice_bundled"] is True


def test_libreoffice_subprocess_uses_create_no_window_on_windows(tmp_path: Path, monkeypatch):
    import docx

    src = tmp_path / "a.docx"
    d = docx.Document()
    d.add_paragraph("silent test")
    d.save(src)

    captured_kwargs = {}

    def fake_run(cmd, **kwargs):
        captured_kwargs.update(kwargs)
        out_dir = Path(cmd[cmd.index("--outdir") + 1])
        (out_dir / "a.pdf").write_bytes(b"%PDF-1.4")
        return subprocess.CompletedProcess(cmd, 0, stdout="", stderr="")

    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: Path("C:/Fake/soffice.com"))
    monkeypatch.setattr(subprocess, "run", fake_run)

    converter.convert_to_pdf_via_libreoffice(src, tmp_path / "out")
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        assert captured_kwargs.get("creationflags") == subprocess.CREATE_NO_WINDOW


def test_find_free_port_skips_occupied_port():
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.bind(("127.0.0.1", 0))
    sock.listen(1)
    busy_port = sock.getsockname()[1]
    try:
        chosen = runtime.find_free_port("127.0.0.1", preferred_port=busy_port, max_tries=20)
        assert chosen != busy_port
        assert chosen > busy_port
    finally:
        sock.close()


def test_get_writable_data_dir_returns_app_dir_when_writable(tmp_path: Path):
    data_dir = runtime.get_writable_data_dir(tmp_path)
    assert data_dir == tmp_path.resolve()


def test_frozen_config_separates_bundle_recipes_and_writable_runs(tmp_path: Path, monkeypatch):
    bundle_dir = tmp_path / "bundle_internal"
    app_dir = tmp_path / "portable_root"
    (bundle_dir / "recipes").mkdir(parents=True)
    app_dir.mkdir(parents=True)

    monkeypatch.setattr(runtime, "is_frozen", lambda: True)
    monkeypatch.setattr(runtime, "get_bundle_dir", lambda: bundle_dir)
    monkeypatch.setattr(runtime, "get_app_dir", lambda: app_dir)
    monkeypatch.delenv("OFFICEAUTOPILOT_RUNS_DIR", raising=False)
    monkeypatch.delenv("OFFICEAUTOPILOT_USER_RECIPES_DIR", raising=False)

    cfg = AppConfig()
    assert cfg.recipes_dir == (bundle_dir / "recipes").resolve()
    assert cfg.runs_dir == (app_dir / "runs").resolve()
    assert cfg.user_recipes_dir == (app_dir / "user_recipes").resolve()


def test_launcher_headless_check_writes_json_report(tmp_path: Path, monkeypatch):
    import json
    from office_autopilot import launcher

    monkeypatch.setenv("OFFICEAUTOPILOT_RUNS_DIR", str(tmp_path / "runs"))
    monkeypatch.setenv("OFFICEAUTOPILOT_USER_RECIPES_DIR", str(tmp_path / "user_recipes"))
    check_file = tmp_path / "check.json"
    rc = launcher.main(["--headless-check", "--port", "8792", "--check-file", str(check_file)])
    assert rc == 0
    assert check_file.is_file()
    data = json.loads(check_file.read_text(encoding="utf-8"))
    assert data["ok"] is True
    assert data["url"].startswith("http://127.0.0.1:")
    assert "libreoffice_available" in data
