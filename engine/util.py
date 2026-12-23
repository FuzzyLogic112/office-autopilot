"""通用工具：错误类型、取值格式化、文件名清洗、原子暂存与 ZIP 打包。"""
from __future__ import annotations

import datetime as _dt
import json
import os
import re
import shutil
import tempfile
import unicodedata
import uuid
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple


class EngineError(Exception):
    """可预期的业务错误（参数、输入文件、格式等问题），带稳定错误码。"""

    def __init__(self, code: str, message: str, details: Any = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.details = details

    def to_dict(self) -> Dict[str, Any]:
        out: Dict[str, Any] = {"code": self.code, "message": self.message}
        if self.details is not None:
            out["details"] = self.details
        return out


class ValidationError(EngineError):
    def __init__(self, message: str, code: str = "validation_error", details: Any = None):
        super().__init__(code, message, details)


# ---------------------------------------------------------------------------
# 取值格式化
# ---------------------------------------------------------------------------
def format_value(value: Any) -> str:
    """把单元格/数据源中的任意值转成适合写入文档的文本。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, _dt.datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, _dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        if value.is_integer():
            return str(int(value))
        return ("%f" % value).rstrip("0").rstrip(".")
    if isinstance(value, int):
        return str(value)
    if isinstance(value, str):
        return value.strip()
    return str(value)


_NUM_CLEAN_RE = re.compile(r"[\s,，¥￥$€£]")


def to_number(value: Any) -> Optional[float]:
    """尽力把单元格值解析为数字；无法解析返回 None。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        try:
            if value != value:
                return None
        except Exception:
            pass
        return float(value)
    if isinstance(value, _dt.datetime) or isinstance(value, _dt.date):
        return None
    s = str(value).strip()
    if not s:
        return None
    s = unicodedata.normalize("NFKC", s)
    pct = s.endswith("%")
    if pct:
        s = s[:-1].strip()
    s = _NUM_CLEAN_RE.sub("", s)
    try:
        num = float(s)
    except ValueError:
        return None
    if pct:
        num = num / 100.0
    return num


# ---------------------------------------------------------------------------
# 文件名与文本宽度
# ---------------------------------------------------------------------------
_ILLEGAL_FILENAME_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f\x7f]')


def safe_filename(name: str, fallback: str = "未命名") -> str:
    """清除文件名中的非法字符与控制字符，限制长度并去掉首尾点/空格。"""
    if name is None:
        name = ""
    s = str(name).replace("\u3000", " ")
    s = _ILLEGAL_FILENAME_RE.sub("_", s)
    s = re.sub(r"\s+", " ", s).strip().strip(".").strip()
    if not s:
        s = fallback
    if len(s) > 120:
        root, dot, ext = s.rpartition(".")
        if dot and len(ext) <= 8 and root:
            s = root[: 120 - len(ext) - 1] + "." + ext
        else:
            s = s[:120]
    return s


def safe_stem(name: str, fallback: str = "未命名", max_len: int = 60) -> str:
    stem = safe_filename(name, fallback)
    if len(stem) > max_len:
        stem = stem[:max_len].rstrip(" ._") or fallback
    return stem


def display_width(text: str) -> int:
    """估算字符串在表格里的显示宽度（东亚宽字符按 2 计）。"""
    w = 0
    for ch in str(text):
        if unicodedata.combining(ch):
            continue
        w += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return w


def unique_name(used: Iterable[str], name: str) -> str:
    """在已用名字集合中生成不冲突的文件名（追加 _2、_3 …）。"""
    used_set = set(used)
    if name not in used_set:
        return name
    p = Path(name)
    stem, suffix = p.stem, p.suffix
    i = 2
    while True:
        cand = f"{stem}_{i}{suffix}"
        if cand not in used_set:
            return cand
        i += 1


def new_id(prefix: str = "job") -> str:
    stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{prefix}_{stamp}_{uuid.uuid4().hex[:6]}"


def now_iso() -> str:
    return _dt.datetime.now().astimezone().isoformat(timespec="seconds")


def human_size(num: int) -> str:
    n = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            if unit == "B":
                return f"{int(n)} B"
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


def read_json(path: "str | Path") -> Any:
    p = Path(path)
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        raise ValidationError(f"JSON 解析失败：{p.name} 第 {exc.lineno} 行第 {exc.colno} 列 —— {exc.msg}")
    except FileNotFoundError:
        raise ValidationError(f"文件不存在：{p}")


def write_json(path: "str | Path", data: Any, indent: int = 2) -> Path:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=indent), encoding="utf-8")
    os.replace(tmp, p)
    return p


# ---------------------------------------------------------------------------
# ZIP 打包
# ---------------------------------------------------------------------------
def zip_files(files: Sequence["str | Path"], zip_path: "str | Path",
              arcnames: Optional[Sequence[str]] = None) -> Path:
    """把若干文件打包成 zip（不含目录层级，文件名扁平存放）。"""
    files = [Path(f) for f in files]
    if arcnames is None:
        arcnames = [f.name for f in files]
    if len(arcnames) != len(files):
        raise ValueError("arcnames 与 files 数量不一致")
    zp = Path(zip_path)
    zp.parent.mkdir(parents=True, exist_ok=True)
    tmp = zp.with_name(zp.name + ".part")
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for f, arc in zip(files, arcnames):
            zf.write(f, arcname=arc)
    os.replace(tmp, zp)
    return zp


# ---------------------------------------------------------------------------
# 原子暂存：输出目录暂存 / 原地批处理回滚
# ---------------------------------------------------------------------------
class AtomicDir:
    """输出暂存目录：全部产物先写进临时目录，commit 时才移入目标目录。

    任一步骤抛出异常，调用方只需不 commit（或显式 abort），目标目录不会出现
    半成品，更不会覆盖原有文件。
    """

    def __init__(self, parent: Optional["str | Path"] = None):
        os.makedirs(parent, exist_ok=True) if parent else None
        self.root = Path(tempfile.mkdtemp(prefix="oap_stage_", dir=str(parent) if parent else None))
        self._committed = False

    def path(self, *parts: str) -> Path:
        p = self.root.joinpath(*parts)
        p.parent.mkdir(parents=True, exist_ok=True)
        return p

    def abort(self) -> None:
        if not self._committed:
            shutil.rmtree(self.root, ignore_errors=True)

    def commit(self, dest_dir: "str | Path") -> List[Path]:
        """把暂存目录里的所有文件移动到 dest_dir（保留相对路径）。"""
        dest = Path(dest_dir)
        dest.mkdir(parents=True, exist_ok=True)
        moved: List[Path] = []
        for src in sorted(self.root.rglob("*")):
            if src.is_file():
                rel = src.relative_to(self.root)
                target = dest / rel
                target.parent.mkdir(parents=True, exist_ok=True)
                try:
                    os.replace(src, target)
                except OSError:
                    shutil.copy2(src, target)
                    src.unlink(missing_ok=True)
                moved.append(target)
        self._committed = True
        shutil.rmtree(self.root, ignore_errors=True)
        return moved

    def __enter__(self) -> "AtomicDir":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if exc_type is not None:
            self.abort()
        elif not self._committed:
            self.abort()


class AtomicBatch:
    """原地批处理的原子执行器。

    用法::

        with AtomicBatch() as batch:
            staged = batch.stage(original)
            ... 修改 staged ...
            batch.commit()

    所有文件先复制到临时目录里修改；commit 时逐个用临时文件 + os.replace 原子
    替换，并在替换前保留备份；任何一个替换失败都会用备份恢复所有已替换文件。
    异常发生时原始文件保持原样。
    """

    def __init__(self):
        self.root = Path(tempfile.mkdtemp(prefix="oap_batch_"))
        self._items: List[Tuple[Path, Path]] = []  # (staged, original)
        self._committed = False

    def stage(self, original: "str | Path") -> Path:
        original = Path(original)
        if not original.exists():
            raise ValidationError(f"文件不存在：{original}")
        idx = len(self._items) + 1
        staged = self.root / f"{idx:04d}_{safe_filename(original.name)}"
        shutil.copy2(original, staged)
        self._items.append((staged, original))
        return staged

    def abort(self) -> None:
        shutil.rmtree(self.root, ignore_errors=True)

    def commit(self) -> List[Path]:
        backups: List[Tuple[Path, Path]] = []  # (backup, original)
        replaced: List[Path] = []
        try:
            for staged, original in self._items:
                original.parent.mkdir(parents=True, exist_ok=True)
                backup = self.root / f"bak_{len(backups):04d}_{original.name}"
                if original.exists():
                    shutil.copy2(original, backup)
                    backups.append((backup, original))
                tmp = original.with_name(f".{original.name}.oap_tmp_{uuid.uuid4().hex[:6]}")
                shutil.copy2(staged, tmp)
                os.replace(tmp, original)
                replaced.append(original)
        except Exception:
            # 回滚：用备份恢复已替换文件；新增文件则删除
            backup_map = {orig: bak for bak, orig in backups}
            for orig in replaced:
                bak = backup_map.get(orig)
                try:
                    if bak and bak.exists():
                        shutil.copy2(bak, orig)
                except Exception:
                    pass
            raise
        self._committed = True
        shutil.rmtree(self.root, ignore_errors=True)
        return [orig for _, orig in self._items]

    def __enter__(self) -> "AtomicBatch":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if exc_type is not None:
            self.abort()
        elif not self._committed:
            self.abort()


def ensure_within(base: "str | Path", target: "str | Path") -> Path:
    """确保 target 位于 base 目录内部（防路径穿越）。"""
    base_p = Path(base).resolve()
    target_p = Path(target).resolve()
    if base_p != target_p and base_p not in target_p.parents:
        raise EngineError("forbidden_path", "非法的文件路径")
    return target_p


def action_dir(outputs_root: "str | Path", job_id: str, action: str) -> Path:
    """为一个动作分配输出目录（自动追加序号避免覆盖）。"""
    parent = Path(outputs_root) / safe_filename(job_id, "job")
    parent.mkdir(parents=True, exist_ok=True)
    base = safe_filename(action, "output")
    cand = parent / base
    i = 2
    while cand.exists():
        cand = parent / f"{base}_{i}"
        i += 1
    cand.mkdir(parents=True, exist_ok=False)
    return cand
