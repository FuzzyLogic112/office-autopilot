from __future__ import annotations

from contextlib import asynccontextmanager
from pathlib import Path
from urllib.parse import urlparse

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from office_autopilot import __version__, runtime
from office_autopilot.config import AppConfig, get_config
from office_autopilot.core.action_registry import get_action_schemas
from office_autopilot.core.converter import get_capabilities
from office_autopilot.core.pipeline_engine import load_builtin_recipe, run_pipeline
from office_autopilot.core.util import EngineError
from office_autopilot.core.watcher import WatchManager
from office_autopilot.samples import generate_all_samples
from office_autopilot.web import (
    api_docs,
    api_excel,
    api_pdf,
    api_pipeline,
    api_ppt,
    api_runs,
    api_template,
    api_watch,
)
from office_autopilot.web.jobs import JobManager

_SAMPLE_RECIPE_IDS = {"monthly_report_flow", "hr_batch_docs_flow", "form_collect_flow"}


def create_app(config: AppConfig | None = None) -> FastAPI:
    cfg = config or get_config()
    jm = JobManager(cfg)
    watch_manager = WatchManager(cfg.watcher_dir, config=cfg)

    @asynccontextmanager
    async def lifespan(app: FastAPI):
        service_file = cfg.watcher_dir / "watch_service.json"
        watch_state: dict = {}
        try:
            if service_file.exists():
                import json

                watch_state = json.loads(service_file.read_text(encoding="utf-8"))
        except Exception:
            watch_state = {}
        if watch_state.get("running"):
            try:
                watch_manager.start(watch_state.get("only_rule") or None)
            except Exception:
                pass
        try:
            yield
        finally:
            try:
                watch_manager.stop(timeout=2.0)
            except Exception:
                pass

    app = FastAPI(
        title="OfficeAutoPilot（办公自动驾驶）",
        version=__version__,
        description="纯本地、零 AI、确定性的 Office（Word / PPT / Excel / PDF）自动化工作台",
        lifespan=lifespan,
    )
    app.state.config = cfg
    app.state.jobs = jm
    app.state.watch_manager = watch_manager

    # ------------------------------------------------------------------
    # Local-only safety guard: block cross-site form posts / DNS rebinding
    # against mutating API endpoints (Origin / Host / Sec-Fetch-Site checks).
    # ------------------------------------------------------------------
    allowed_hosts = {h.strip("[]").lower() for h in cfg.trusted_hosts}

    @app.middleware("http")
    async def local_safety_middleware(request: Request, call_next):
        req_host = (request.url.hostname or "").lower()
        if req_host and req_host not in allowed_hosts:
            return JSONResponse(status_code=403, content={"detail": f"拒绝访问非本地 Host：{req_host}"})
        if request.method not in {"GET", "HEAD", "OPTIONS"}:
            origin = request.headers.get("origin")
            if origin:
                origin_host = (urlparse(origin).hostname or "").lower()
                if origin_host not in allowed_hosts:
                    return JSONResponse(status_code=403, content={"detail": f"拒绝跨站请求来源：{origin}"})
            if (request.headers.get("sec-fetch-site") or "").lower() == "cross-site":
                return JSONResponse(status_code=403, content={"detail": "拒绝跨站表单提交"})
        return await call_next(request)

    @app.exception_handler(EngineError)
    async def _engine_error_handler(_request: Request, exc: EngineError):
        return JSONResponse(status_code=400, content={"detail": exc.message, "code": exc.code})

    app.include_router(api_excel.router)
    app.include_router(api_template.router)
    app.include_router(api_docs.router)
    app.include_router(api_pdf.router)
    app.include_router(api_ppt.router)
    app.include_router(api_pipeline.router)
    app.include_router(api_runs.router)
    app.include_router(api_watch.router)

    @app.get("/api/system/capabilities")
    def api_capabilities():
        return get_capabilities(cfg)

    @app.get("/api/actions/schema")
    def api_actions_schema():
        return {"actions": get_action_schemas()}

    @app.post("/api/samples/run/{recipe_id}")
    def api_run_sample(recipe_id: str):
        # Validate the recipe id BEFORE creating a sandbox or generating sample files
        if recipe_id not in _SAMPLE_RECIPE_IDS:
            raise HTTPException(status_code=400, detail="仅支持一键试跑内置 3 套示例配方")
        spec = load_builtin_recipe(recipe_id, cfg)
        if spec is None:
            raise HTTPException(status_code=404, detail=f"未找到内置示例配方：{recipe_id}")
        sb = jm.create_sandbox(f"demo.{recipe_id}")
        sample_dir = sb.inputs_dir / "demo_samples"
        samples = generate_all_samples(sample_dir)

        if recipe_id == "monthly_report_flow":
            inputs = {
                "dept_excels": [str(p) for p in samples["monthly_dept_excels"]],
                "word_template": str(samples["monthly_word_template"][0]),
                "ppt_template": str(samples["monthly_ppt_template"][0]),
                "report_month": "2026年12月",
            }
            assets = None
        elif recipe_id == "hr_batch_docs_flow":
            inputs = {
                "roster_excel": str(samples["hr_roster"][0]),
                "notice_template": str(samples["hr_notice_template"][0]),
                "cert_template": str(samples["hr_cert_template"][0]),
            }
            assets = samples["hr_assets_dir"][0]
        else:
            inputs = {"word_forms": [str(p) for p in samples["form_word_files"]]}
            assets = None

        return jm.submit(
            sb,
            f"pipeline.{recipe_id}",
            lambda: run_pipeline(
                spec,
                inputs,
                sb,
                assets_dir=assets,
                allow_local_image_paths=False,
                restrict_paths_to_sandbox=True,
            ),
        ).model_dump()

    static_dir = runtime.get_static_dir()
    if static_dir.is_dir():
        app.mount("/static", StaticFiles(directory=str(static_dir)), name="static")

        @app.get("/")
        def serve_index():
            return FileResponse(str(static_dir / "index.html"))

    return app
