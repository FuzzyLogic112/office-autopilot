from __future__ import annotations

from fastapi import APIRouter, Body, HTTPException, Request

from office_autopilot.core.util import EngineError, write_json
from office_autopilot.core.watcher import WATCH_ACTIONS, WatchManager

router = APIRouter(prefix="/api/watch", tags=["watch"])


def _wm(request: Request) -> WatchManager:
    return request.app.state.watch_manager


def _handle_err(exc: Exception) -> HTTPException:
    if isinstance(exc, EngineError):
        return HTTPException(status_code=400, detail=exc.message)
    return HTTPException(status_code=400, detail=str(exc))


@router.get("")
def api_watch_get(request: Request):
    wm = _wm(request)
    return {
        "rules": wm.list_rules(),
        "status": wm.status(),
        "history": wm.history(limit=50),
        "actions": [
            {"value": k, "label": v["label"], "accept": v["accept"]} for k, v in WATCH_ACTIONS.items()
        ],
        "demo_dir": str(wm.data_dir / "watch_demo"),
    }


@router.post("/rules")
def api_watch_add_rule(request: Request, payload: dict = Body(...)):
    try:
        rule = _wm(request).add_rule(payload)
    except Exception as exc:  # noqa: BLE001
        raise _handle_err(exc) from exc
    return {"rule": rule}


@router.put("/rules/{rule_id}")
def api_watch_update_rule(request: Request, rule_id: str, payload: dict = Body(...)):
    try:
        rule = _wm(request).update_rule(rule_id, payload)
    except Exception as exc:  # noqa: BLE001
        raise _handle_err(exc) from exc
    return {"rule": rule}


@router.delete("/rules/{rule_id}")
def api_watch_delete_rule(request: Request, rule_id: str):
    try:
        res = _wm(request).remove_rule(rule_id)
    except Exception as exc:  # noqa: BLE001
        raise _handle_err(exc) from exc
    return res


@router.post("/scan")
def api_watch_scan(request: Request, payload: dict = Body(default={})):
    try:
        res = _wm(request).scan_once(payload.get("id") or None, force=bool(payload.get("force", False)))
    except Exception as exc:  # noqa: BLE001
        raise _handle_err(exc) from exc
    return res


@router.post("/start")
def api_watch_start(request: Request, payload: dict = Body(default={})):
    wm = _wm(request)
    st = wm.start(payload.get("id") or None)
    try:
        write_json(wm.data_dir / "watch_service.json", {"running": True, "only_rule": payload.get("id") or None})
    except Exception:
        pass
    return st


@router.post("/stop")
def api_watch_stop(request: Request):
    wm = _wm(request)
    st = wm.stop()
    try:
        write_json(wm.data_dir / "watch_service.json", {"running": False})
    except Exception:
        pass
    return st


@router.post("/preset")
def api_watch_preset(request: Request):
    try:
        res = _wm(request).create_demo_preset()
    except Exception as exc:  # noqa: BLE001
        raise _handle_err(exc) from exc
    return res


@router.delete("/history")
def api_watch_clear_history(request: Request):
    return _wm(request).clear_history()
