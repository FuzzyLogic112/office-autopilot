from __future__ import annotations

import os
import re
import uuid
import zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath, PureWindowsPath
from typing import Any

from office_autopilot.config import ALLOWED_EXTENSIONS, IMAGE_EXTENSIONS
from office_autopilot.models.common import RunReport, WarningItem

_ILLEGAL_WIN_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)


class RunSandbox:
    """Isolated per-run filesystem sandbox; source user files are never modified."""

    def __init__(self, run_dir: Path, run_id: str, action: str) -> None:
        self.run_dir = run_dir.resolve()
        self.run_id = run_id
        self.action = action
        self.inputs_dir = self.run_dir / "inputs"
        self.assets_dir = self.inputs_dir / "assets"
        self.outputs_dir = self.run_dir / "outputs"
        self.temp_dir = self.run_dir / "tmp"
        for d in (self.inputs_dir, self.assets_dir, self.outputs_dir, self.temp_dir):
            d.mkdir(parents=True, exist_ok=True)

    @classmethod
    def create(cls, base_runs_dir: Path, action: str, run_id: str | None = None) -> RunSandbox:
        base_runs_dir = Path(base_runs_dir).resolve()
        base_runs_dir.mkdir(parents=True, exist_ok=True)
        if run_id is None:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            short = uuid.uuid4().hex[:8]
            run_id = f"{stamp}_{short}"
        else:
            run_id = cls.sanitize_filename(run_id, default=uuid.uuid4().hex[:8])
        run_dir = base_runs_dir / run_id
        return cls(run_dir=run_dir, run_id=run_id, action=action)

    @staticmethod
    def sanitize_filename(name: str, default: str = "unnamed", max_length: int = 120) -> str:
        raw = str(name or "").strip()
        # Extract pure basename handling both POSIX and Windows separators
        if "/" in raw or "\\" in raw:
            # Handle traversal prefixes like ../../foo:bar/baz.xlsx cleanly:
            # Take last path component only if no colon/illegal chars inside a fake dir,
            # EXCEPT preserve user-intended names containing slashes/colons like "销售:2026/12*汇报?.xlsx"
            # when only leading ../ or drive prefix exists!
            # First strip drive letters like C:\ or leading ../ / ..\ segments
            cleaned_path = re.sub(r"^[A-Za-z]:[\\/]+", "", raw)
            # Strip explicit parent-directory traversal prefixes (../ or ..\)
            while True:
                next_p = re.sub(r"^(?:\.\.[\\/]+|\.[\\/]+)+", "", cleaned_path)
                if next_p == cleaned_path:
                    break
                cleaned_path = next_p
            # If it still looks like a real multi-segment filesystem path containing '..' or backslash dirs
            if ".." in cleaned_path or "\\" in cleaned_path:
                cleaned_path = PureWindowsPath(cleaned_path).name
                cleaned_path = PurePosixPath(cleaned_path).name
            raw = cleaned_path

        sanitized = _ILLEGAL_WIN_CHARS.sub("_", raw).strip(" .")
        if not sanitized or sanitized in {".", ".."}:
            return default

        stem = Path(sanitized).stem
        suffix = Path(sanitized).suffix
        first_part = stem.split(".")[0].upper()
        if stem.upper() in _WINDOWS_RESERVED_NAMES or first_part in _WINDOWS_RESERVED_NAMES:
            stem = f"_{stem}"

        if len(stem) + len(suffix) > max_length:
            keep = max(1, max_length - len(suffix))
            stem = stem[:keep].rstrip(" .")
        result = f"{stem}{suffix}"
        return result if result and result not in {".", ".."} else default

    @staticmethod
    def safe_format_template(pattern: str, context: dict[str, Any]) -> str:
        """Safe {key} substitution without format_map attribute traversal or crash on stray braces."""
        def _sub(m: re.Match[str]) -> str:
            key = m.group(1).strip()
            if "." in key or "[" in key:
                return ""
            val = context.get(key)
            return "" if val is None else str(val)

        return re.sub(r"\{([^{}]+)\}", _sub, str(pattern or ""))

    @staticmethod
    def validate_extension(filename: str, allowed: frozenset[str] = ALLOWED_EXTENSIONS) -> str:
        ext = Path(filename).suffix.lower()
        if ext not in allowed:
            raise ValueError(f"不支持的文件类型：{ext or '(无扩展名)'}（文件名：{filename}）")
        return ext

    def unique_output_path(self, filename: str, subdir: str = "") -> Path:
        safe_name = self.sanitize_filename(filename)
        target_dir = self.outputs_dir
        if subdir:
            safe_sub = self.sanitize_filename(subdir, default="sub")
            target_dir = (self.outputs_dir / safe_sub).resolve()
            if not target_dir.is_relative_to(self.outputs_dir):
                raise ValueError("非法子目录路径")
            target_dir.mkdir(parents=True, exist_ok=True)

        candidate = target_dir / safe_name
        if not candidate.exists():
            return candidate

        stem = candidate.stem
        suffix = candidate.suffix
        idx = 2
        while True:
            alt = target_dir / f"{stem}_{idx}{suffix}"
            if not alt.exists():
                return alt
            idx += 1

    def stage_upload(
        self,
        filename: str,
        data: bytes,
        *,
        subdir: str = "",
        max_bytes: int = 100 * 1024 * 1024,
        allowed_extensions: frozenset[str] = ALLOWED_EXTENSIONS,
    ) -> Path:
        if len(data) > max_bytes:
            raise ValueError(f"文件 {filename} 超出大小限制（最大 {max_bytes // (1024 * 1024)} MB）")
        safe_name = self.sanitize_filename(filename)
        self.validate_extension(safe_name, allowed=allowed_extensions)

        target_dir = self.inputs_dir
        if subdir:
            safe_sub = self.sanitize_filename(subdir, default="sub")
            target_dir = (self.inputs_dir / safe_sub).resolve()
            if not target_dir.is_relative_to(self.inputs_dir):
                raise ValueError("非法上传子目录")
            target_dir.mkdir(parents=True, exist_ok=True)

        dest = target_dir / safe_name
        if dest.exists():
            stem, suffix = dest.stem, dest.suffix
            idx = 2
            while (target_dir / f"{stem}_{idx}{suffix}").exists():
                idx += 1
            dest = target_dir / f"{stem}_{idx}{suffix}"
        dest.write_bytes(data)
        return dest

    def extract_assets_zip(
        self,
        zip_path: Path,
        *,
        max_files: int = 500,
        max_unpacked_bytes: int = 200 * 1024 * 1024,
    ) -> tuple[list[Path], list[WarningItem]]:
        extracted: list[Path] = []
        warnings: list[WarningItem] = []
        total_bytes = 0
        count = 0

        with zipfile.ZipFile(zip_path, "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                raw_member = info.filename.replace("\\", "/")
                parts = PurePosixPath(raw_member).parts
                if raw_member.startswith("/") or ".." in parts or re.match(r"^[A-Za-z]:", raw_member):
                    warnings.append(
                        WarningItem(
                            code="ZIP_SLIP_BLOCKED",
                            message=f"已拦截不安全压缩包路径：{info.filename}",
                            file=zip_path.name,
                        )
                    )
                    continue

                base = PurePosixPath(raw_member).name
                ext = Path(base).suffix.lower()
                if ext not in IMAGE_EXTENSIONS:
                    continue

                count += 1
                if count > max_files:
                    warnings.append(
                        WarningItem(
                            code="ZIP_FILE_LIMIT",
                            message=f"图片包文件数超出上限 {max_files}，后续文件已忽略",
                            file=zip_path.name,
                        )
                    )
                    break

                safe_base = self.sanitize_filename(base)
                dest = (self.assets_dir / safe_base).resolve()
                if not dest.is_relative_to(self.assets_dir):
                    warnings.append(
                        WarningItem(
                            code="ZIP_SLIP_BLOCKED",
                            message=f"已拦截越界图片路径：{info.filename}",
                            file=zip_path.name,
                        )
                    )
                    continue

                # Stream in 64 KB chunks counting actual decompressed bytes (defeats forged zip headers)
                chunks: list[bytes] = []
                exceeded = False
                with zf.open(info, "r") as src_stream:
                    while True:
                        chunk = src_stream.read(65536)
                        if not chunk:
                            break
                        total_bytes += len(chunk)
                        if total_bytes > max_unpacked_bytes:
                            exceeded = True
                            break
                        chunks.append(chunk)
                if exceeded:
                    warnings.append(
                        WarningItem(
                            code="ZIP_SIZE_LIMIT",
                            message="图片包实际解压体积超出安全上限，已停止解压",
                            file=zip_path.name,
                        )
                    )
                    break
                dest.write_bytes(b"".join(chunks))
                extracted.append(dest)

        return extracted, warnings

    def resolve_asset_image(
        self,
        cell_value: str | None,
        *,
        assets_dir: Path | None = None,
        allow_local_image_paths: bool = False,
    ) -> Path | None:
        raw = str(cell_value or "").strip()
        if not raw:
            return None

        # Check explicit traversal or absolute path patterns
        has_path_sep = ("/" in raw) or ("\\" in raw) or bool(re.match(r"^[A-Za-z]:", raw))
        has_traversal = ".." in PurePosixPath(raw.replace("\\", "/")).parts

        if not allow_local_image_paths:
            if has_path_sep or has_traversal:
                return None
            safe_name = self.sanitize_filename(raw)
            if Path(safe_name).suffix.lower() not in IMAGE_EXTENSIONS:
                return None
            search_dirs = [d.resolve() for d in (assets_dir, self.assets_dir) if d is not None]
            for sdir in search_dirs:
                candidate = (sdir / safe_name).resolve()
                if candidate.is_relative_to(sdir) and candidate.is_file():
                    return candidate
            return None

        # CLI explicit local mode: if assets_dir was specified, strictly stay inside assets_dir (no host fallthrough)
        if assets_dir is not None:
            if has_path_sep or has_traversal:
                return None
            sdir = assets_dir.resolve()
            safe_name = self.sanitize_filename(raw)
            candidate = (sdir / safe_name).resolve()
            if candidate.is_relative_to(sdir) and candidate.is_file() and candidate.suffix.lower() in IMAGE_EXTENSIONS:
                return candidate
            return None

        direct = Path(raw).expanduser().resolve()
        if direct.is_file() and direct.suffix.lower() in IMAGE_EXTENSIONS:
            return direct
        return None

    def create_zip_bundle(self, files: list[Path], zip_name: str = "outputs.zip") -> Path:
        zip_path = self.unique_output_path(zip_name)
        seen: dict[str, int] = {}
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in files:
                p = Path(f)
                if not p.is_file() or p.resolve() == zip_path.resolve():
                    continue
                arcname = p.name
                if arcname in seen:
                    seen[arcname] += 1
                    arcname = f"{p.stem}_{seen[arcname]}{p.suffix}"
                else:
                    seen[arcname] = 1
                zf.write(p, arcname=arcname)
        return zip_path

    def save_report(self, report: RunReport) -> Path:
        report_path = self.run_dir / "run_report.json"
        tmp_path = self.run_dir / f".run_report_{uuid.uuid4().hex[:8]}.tmp"
        tmp_path.write_text(
            report.model_dump_json(indent=2),
            encoding="utf-8",
        )
        os.replace(tmp_path, report_path)
        return report_path
