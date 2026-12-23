import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


@pytest.fixture(scope="session")
def samples(tmp_path_factory):
    """生成一份完整的示例文件目录（整个测试会话复用）。"""
    from engine.samples import make_all_samples

    d = tmp_path_factory.mktemp("samples")
    make_all_samples(d)
    return d


@pytest.fixture()
def app_env(tmp_path):
    from server import create_app

    app = create_app(data_dir=tmp_path / "data", downloads_dir=tmp_path / "downloads", testing=True)
    app.config["PROPAGATE_EXCEPTIONS"] = False
    client = app.test_client()
    return {"app": app, "client": client, "tmp": tmp_path,
            "data": tmp_path / "data", "downloads": tmp_path / "downloads"}


@pytest.fixture()
def sample_job(app_env):
    """在当前测试应用里生成示例文件，返回 (job_id, files)。"""
    r = app_env["client"].post("/api/samples/generate")
    assert r.status_code == 200
    data = r.get_json()["data"]
    return data["job_id"], data["files"]
