#!/usr/bin/env python3
"""PGY 老年醫學 Orientation 9:16 影片產生器 — 本地 Web 伺服器。"""

from __future__ import annotations

import argparse
import base64
import hmac
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import uuid
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from generate_video import (  # noqa: E402
    THEMES,
    build_storyboard,
    build_video,
    get_default_orientation,
    load_pronunciation,
    parse_orientation_docx,
    parse_outreach_docx,
    parse_schedule_docx,
    render_slide_bytes,
)

CLOUD_MODE = bool(
    os.environ.get("RENDER")
    or os.environ.get("SPACE_ID")
    or os.environ.get("CLOUD_MODE") == "1"
)
APP_PASSWORD = os.environ.get("APP_PASSWORD", "").strip()

DEFAULT_OUTPUT_DIR = (
    Path(os.environ.get("OUTPUT_DIR", str(Path(tempfile.gettempdir()) / "geri_video_output")))
    if CLOUD_MODE
    else (BASE_DIR / "output")
)
CONFIG_PATH = BASE_DIR / "config.json"
WEB_UI_PATH = BASE_DIR / "web_ui.html"
PRONUNCIATION_PATH = BASE_DIR / "pronunciation.json"

VOICES = [
    {"id": "zh-TW-HsiaoChenNeural", "label": "曉臻（親切女聲 · 推薦）"},
    {"id": "zh-TW-YunJheNeural", "label": "雲哲（沉穩男聲）"},
    {"id": "zh-TW-HsiaoYuNeural", "label": "曉雨（柔和女聲）"},
]

CONFIG_LOCK = threading.Lock()
JOBS_LOCK = threading.Lock()
JOBS: dict[str, dict[str, Any]] = {}


def get_output_dir() -> Path:
    with CONFIG_LOCK:
        target = DEFAULT_OUTPUT_DIR
        if not CLOUD_MODE and CONFIG_PATH.is_file():
            try:
                cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                raw = (cfg.get("outputDir") or "").strip()
                if raw:
                    target = Path(raw).expanduser().resolve()
            except Exception:  # noqa: BLE001
                target = DEFAULT_OUTPUT_DIR
        target.mkdir(parents=True, exist_ok=True)
        return target


def set_output_dir(raw_path: str) -> Path:
    cleaned = (raw_path or "").strip()
    if not cleaned:
        raise ValueError("輸出資料夾路徑不可為空")
    target = Path(cleaned).expanduser().resolve()
    if target.exists() and not target.is_dir():
        raise ValueError("指定的路徑是檔案，不是資料夾")
    target.mkdir(parents=True, exist_ok=True)
    probe = target / f".geri_write_test_{uuid.uuid4().hex[:6]}"
    try:
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"無法寫入資料夾 {target}：{exc}") from exc

    with CONFIG_LOCK:
        CONFIG_PATH.write_text(
            json.dumps({"outputDir": str(target)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    return target


def _open_native_folder_dialog(initial_dir: Path) -> str:
    script = (
        "import sys, tkinter as tk; from tkinter import filedialog; "
        "r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True); "
        "d = filedialog.askdirectory(initialdir=sys.argv[1], title='選擇影片輸出資料夾'); "
        "print(d or '', end='')"
    )
    proc = subprocess.run(
        [sys.executable, "-c", script, str(initial_dir)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=180,
    )
    if proc.returncode != 0:
        raise RuntimeError(proc.stderr.strip() or "無法開啟資料夾選擇視窗")
    return proc.stdout.strip()


def _sanitize_filename(name: str, fallback: str = "PGY_老年醫學_Orientation_9x16") -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", (name or "").strip()).strip(". ")
    if cleaned.lower().endswith(".mp4"):
        cleaned = cleaned[:-4]
    return cleaned or fallback


def _decode_b64_to_temp(b64_str: str, suffix: str = ".docx") -> Path:
    if "," in b64_str and b64_str.startswith("data:"):
        b64_str = b64_str.split(",", 1)[1]
    raw = base64.b64decode(b64_str)
    fd, tmp_path = tempfile.mkstemp(prefix="geri_upload_", suffix=suffix)
    os.close(fd)
    p = Path(tmp_path)
    p.write_bytes(raw)
    return p


def _render_thumbs(slides: list[dict[str, Any]], theme_key: str) -> list[str]:
    theme = THEMES.get(theme_key, THEMES["coral"])
    total = len(slides)
    thumbs: list[str] = []
    for idx, slide in enumerate(slides, 1):
        png_bytes = render_slide_bytes(slide, theme, idx, total, thumb_width=360)
        b64 = base64.b64encode(png_bytes).decode("ascii")
        thumbs.append(f"data:image/png;base64,{b64}")
    return thumbs


def _build_output_record(label: str, res: dict[str, Any]) -> dict[str, Any]:
    mp4_name = Path(res["mp4"]).name
    srt_name = Path(res["srt"]).name
    sb_name = Path(res["storyboard"]).name
    return {
        "label": label,
        "mp4Name": mp4_name,
        "mp4Url": f"/api/output/{urllib.parse.quote(mp4_name)}",
        "srtName": srt_name,
        "srtUrl": f"/api/output/{urllib.parse.quote(srt_name)}",
        "storyboardName": sb_name,
        "storyboardUrl": f"/api/output/{urllib.parse.quote(sb_name)}",
        "durationSec": res["duration"],
        "sizeBytes": res["size_bytes"],
    }


def _update_job(job_id: str, **kwargs: Any) -> None:
    with JOBS_LOCK:
        if job_id in JOBS:
            JOBS[job_id].update(kwargs)


def _run_generate_job(
    job_id: str,
    included_slides: list[dict[str, Any]],
    meta: dict[str, Any],
    voice: str,
    rate: str,
    theme_key: str,
    split_parts: bool,
    filename_base: str,
    target_output_dir: Path,
) -> None:
    try:
        pron_rules = load_pronunciation(PRONUNCIATION_PATH)
        target_output_dir.mkdir(parents=True, exist_ok=True)

        part1 = [s for s in included_slides if str(s.get("id", "")).startswith("ori-")]
        part2 = [s for s in included_slides if not str(s.get("id", "")).startswith("ori-")]
        can_split = split_parts and bool(part1) and bool(part2)

        outputs: list[dict[str, Any]] = []
        if can_split:
            parts = [
                ("Part 1 · 固定須知與 SOP", f"{filename_base}_Part1_固定須知.mp4", part1, 0, 50),
                ("Part 2 · 本月活動與門診", f"{filename_base}_Part2_本月活動.mp4", part2, 50, 100),
            ]
            for label, fname, p_slides, pct_start, pct_end in parts:
                sb = {"meta": {**meta, "slideCount": len(p_slides)}, "slides": p_slides}

                def _cb(p: int, msg: str, s: int = pct_start, e: int = pct_end, lb: str = label) -> None:
                    scaled = int(s + (p / 100.0) * (e - s))
                    _update_job(job_id, progress=scaled, message=f"[{lb}] {msg}")

                res = build_video(
                    storyboard=sb,
                    output_mp4=target_output_dir / fname,
                    voice=voice,
                    rate=rate,
                    theme_key=theme_key,
                    pron_rules=pron_rules,
                    progress_cb=_cb,
                )
                outputs.append(_build_output_record(label, res))
        else:
            sb = {"meta": {**meta, "slideCount": len(included_slides)}, "slides": included_slides}

            def _cb_single(p: int, msg: str) -> None:
                _update_job(job_id, progress=p, message=msg)

            res = build_video(
                storyboard=sb,
                output_mp4=target_output_dir / f"{filename_base}.mp4",
                voice=voice,
                rate=rate,
                theme_key=theme_key,
                pron_rules=pron_rules,
                progress_cb=_cb_single,
            )
            outputs.append(_build_output_record("完整 Orientation 影片", res))

        _update_job(job_id, status="done", progress=100, message="所有影片製作完成！", outputs=outputs)
    except Exception as exc:  # noqa: BLE001
        _update_job(job_id, status="error", error=str(exc), message=f"製作失敗：{exc}")


class VideoServerHandler(BaseHTTPRequestHandler):
    server_version = "GeriVideoServer/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        # 簡潔輸出 API 請求紀錄
        sys.stdout.write(f"[{time.strftime('%H:%M:%S')}] {format % args}\n")
        sys.stdout.flush()

    def _send_json(self, data: Any, status: int = HTTPStatus.OK) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return {}
        if length > 64 * 1024 * 1024:
            raise ValueError("上傳資料過大（上限 64MB）")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def _check_auth(self) -> bool:
        """若環境變數 APP_PASSWORD 有設定，強制要求 HTTP Basic Auth（帳號任意，密碼需相符）。"""
        if not APP_PASSWORD:
            return True
        auth_header = self.headers.get("Authorization", "")
        if auth_header.startswith("Basic "):
            try:
                decoded = base64.b64decode(auth_header[6:].strip()).decode("utf-8", errors="replace")
                _, _, provided_pw = decoded.partition(":")
                if hmac.compare_digest(provided_pw, APP_PASSWORD):
                    return True
            except Exception:  # noqa: BLE001
                pass
        body = json.dumps({"error": "需要輸入存取密碼"}, ensure_ascii=False).encode("utf-8")
        self.send_response(HTTPStatus.UNAUTHORIZED)
        self.send_header("WWW-Authenticate", 'Basic realm="Geri Video Generator", charset="UTF-8"')
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
        return False

    def do_GET(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/healthz":
            self._send_json({"ok": True})
            return

        if not self._check_auth():
            return

        if path == "/":
            if not WEB_UI_PATH.exists():
                self._send_json({"error": "找不到 web_ui.html"}, status=HTTPStatus.NOT_FOUND)
                return
            html_bytes = WEB_UI_PATH.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html_bytes)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(html_bytes)
            return

        if path == "/api/health":
            themes_info = {
                k: {"name": v["name"], "primary": v["primary"], "secondary": v["secondary"]}
                for k, v in THEMES.items()
            }
            self._send_json({
                "ok": True,
                "cloudMode": CLOUD_MODE,
                "themes": themes_info,
                "voices": VOICES,
                "outputDir": str(get_output_dir()),
                "defaultOutputDir": str(DEFAULT_OUTPUT_DIR),
            })
            return

        if path == "/api/config":
            self._send_json({
                "outputDir": str(get_output_dir()),
                "defaultOutputDir": str(DEFAULT_OUTPUT_DIR),
            })
            return

        if path == "/api/outputs":
            active_dir = get_output_dir()
            mp4s = sorted(active_dir.glob("*.mp4"), key=lambda p: p.stat().st_mtime, reverse=True)
            items: list[dict[str, Any]] = []
            for p in mp4s:
                stat = p.stat()
                srt_p = p.with_suffix(".srt")
                sb_p = active_dir / f"{p.stem}_storyboard.json"
                items.append({
                    "name": p.name,
                    "sizeBytes": stat.st_size,
                    "mtime": int(stat.st_mtime),
                    "mp4Url": f"/api/output/{urllib.parse.quote(p.name)}",
                    "srtUrl": f"/api/output/{urllib.parse.quote(srt_p.name)}" if srt_p.exists() else None,
                    "storyboardUrl": f"/api/output/{urllib.parse.quote(sb_p.name)}" if sb_p.exists() else None,
                })
            self._send_json({
                "outputs": items,
                "outputDir": str(active_dir),
                "defaultOutputDir": str(DEFAULT_OUTPUT_DIR),
            })
            return

        if path.startswith("/api/jobs/"):
            job_id = path[len("/api/jobs/") :].strip("/")
            with JOBS_LOCK:
                job = JOBS.get(job_id)
                snapshot = dict(job) if job else None
            if snapshot is None:
                self._send_json({"error": "找不到此任務"}, status=HTTPStatus.NOT_FOUND)
                return
            self._send_json(snapshot)
            return

        if path.startswith("/api/output/"):
            raw_name = path[len("/api/output/") :]
            filename = urllib.parse.unquote(raw_name)
            if not filename or ".." in filename or "/" in filename or "\\" in filename:
                self._send_json({"error": "無效的檔案名稱"}, status=HTTPStatus.BAD_REQUEST)
                return
            active_dir = get_output_dir().resolve()
            target = (active_dir / filename).resolve()
            if target.parent != active_dir:
                self._send_json({"error": "無權存取此路徑"}, status=HTTPStatus.BAD_REQUEST)
                return
            if not target.is_file():
                self._send_json({"error": "找不到檔案"}, status=HTTPStatus.NOT_FOUND)
                return

            qs = urllib.parse.parse_qs(parsed.query)
            force_download = qs.get("download", ["0"])[0] == "1"
            self._serve_file_with_range(target, force_download)
            return

        self._send_json({"error": "找不到此 API 路徑"}, status=HTTPStatus.NOT_FOUND)

    def _serve_file_with_range(self, target: Path, force_download: bool) -> None:
        ext = target.suffix.lower()
        ctype_map = {
            ".mp4": "video/mp4",
            ".srt": "text/plain; charset=utf-8",
            ".json": "application/json; charset=utf-8",
        }
        ctype = ctype_map.get(ext, "application/octet-stream")
        file_size = target.stat().st_size
        range_header = self.headers.get("Range")

        start = 0
        end = file_size - 1
        status = HTTPStatus.OK

        if range_header and range_header.startswith("bytes="):
            spec = range_header[6:].strip()
            if "," not in spec and "-" in spec:
                s_str, e_str = spec.split("-", 1)
                if s_str == "" and e_str.isdigit():
                    suffix_len = int(e_str)
                    start = max(0, file_size - suffix_len)
                elif s_str.isdigit():
                    start = int(s_str)
                    if e_str.isdigit():
                        end = min(file_size - 1, int(e_str))
                if start >= file_size or start > end:
                    self.send_response(HTTPStatus.REQUESTED_RANGE_NOT_SATISFIABLE)
                    self.send_header("Content-Range", f"bytes */{file_size}")
                    self.end_headers()
                    return
                status = HTTPStatus.PARTIAL_CONTENT

        length = end - start + 1
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Accept-Ranges", "bytes")
        self.send_header("Content-Length", str(length))
        if status == HTTPStatus.PARTIAL_CONTENT:
            self.send_header("Content-Range", f"bytes {start}-{end}/{file_size}")
        if force_download:
            quoted = urllib.parse.quote(target.name)
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
        self.end_headers()

        with target.open("rb") as f:
            f.seek(start)
            remaining = length
            chunk_size = 256 * 1024
            while remaining > 0:
                chunk = f.read(min(chunk_size, remaining))
                if not chunk:
                    break
                try:
                    self.wfile.write(chunk)
                except BrokenPipeError:
                    break
                remaining -= len(chunk)

    def do_POST(self) -> None:  # noqa: N802
        if not self._check_auth():
            return
        path = urllib.parse.urlparse(self.path).path
        try:
            payload = self._read_json_body()
        except Exception as exc:  # noqa: BLE001
            self._send_json({"error": f"請求格式錯誤：{exc}"}, status=HTTPStatus.BAD_REQUEST)
            return

        if path == "/api/parse":
            self._handle_parse(payload)
            return
        if path == "/api/preview":
            self._handle_preview(payload)
            return
        if path == "/api/generate":
            self._handle_generate(payload)
            return
        if path == "/api/config":
            if CLOUD_MODE:
                self._send_json({"error": "雲端模式不支援變更伺服器資料夾路徑，請直接下載產出檔案。"}, status=HTTPStatus.FORBIDDEN)
                return
            try:
                if payload.get("reset"):
                    new_dir = set_output_dir(str(DEFAULT_OUTPUT_DIR))
                else:
                    new_dir = set_output_dir(payload.get("outputDir") or "")
                self._send_json({"ok": True, "outputDir": str(new_dir)})
            except Exception as exc:  # noqa: BLE001
                self._send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)
            return
        if path == "/api/choose-folder":
            if CLOUD_MODE:
                self._send_json({"error": "雲端模式不支援開啟本機資料夾選擇視窗。"}, status=HTTPStatus.FORBIDDEN)
                return
            try:
                chosen = _open_native_folder_dialog(get_output_dir())
                if chosen:
                    new_dir = set_output_dir(chosen)
                    self._send_json({"ok": True, "cancelled": False, "outputDir": str(new_dir)})
                else:
                    self._send_json({"ok": True, "cancelled": True, "outputDir": str(get_output_dir())})
            except Exception as exc:  # noqa: BLE001
                self._send_json({"error": f"選擇資料夾失敗：{exc}"}, status=HTTPStatus.BAD_REQUEST)
            return
        if path == "/api/open-folder":
            if CLOUD_MODE:
                self._send_json({"error": "雲端模式不支援開啟本機資料夾。"}, status=HTTPStatus.FORBIDDEN)
                return
            try:
                active_dir = get_output_dir()
                os.startfile(str(active_dir))
                self._send_json({"ok": True, "outputDir": str(active_dir)})
            except Exception as exc:  # noqa: BLE001
                self._send_json({"error": f"開啟資料夾失敗：{exc}"}, status=HTTPStatus.BAD_REQUEST)
            return

        self._send_json({"error": "找不到此 API 路徑"}, status=HTTPStatus.NOT_FOUND)

    def do_DELETE(self) -> None:  # noqa: N802
        if not self._check_auth():
            return
        path = urllib.parse.urlparse(self.path).path
        if not path.startswith("/api/output/"):
            self._send_json({"error": "找不到此 API 路徑"}, status=HTTPStatus.NOT_FOUND)
            return

        raw_name = path[len("/api/output/") :]
        filename = urllib.parse.unquote(raw_name)
        if not filename or ".." in filename or "/" in filename or "\\" in filename or not filename.lower().endswith(".mp4"):
            self._send_json({"error": "無效的影片檔名"}, status=HTTPStatus.BAD_REQUEST)
            return

        active_dir = get_output_dir().resolve()
        target = (active_dir / filename).resolve()
        if target.parent != active_dir:
            self._send_json({"error": "無權刪除此路徑"}, status=HTTPStatus.BAD_REQUEST)
            return
        if not target.is_file():
            self._send_json({"error": "找不到要刪除的影片"}, status=HTTPStatus.NOT_FOUND)
            return

        deleted: list[str] = []
        companions = [
            target,
            target.with_suffix(".srt"),
            active_dir / f"{target.stem}_storyboard.json",
        ]
        try:
            for item in companions:
                if item.is_file() and item.resolve().parent == active_dir:
                    item.unlink()
                    deleted.append(item.name)
            self._send_json({"ok": True, "deleted": deleted})
        except Exception as exc:  # noqa: BLE001
            self._send_json({"error": f"刪除失敗：{exc}"}, status=HTTPStatus.INTERNAL_SERVER_ERROR)

    def _handle_parse(self, payload: dict[str, Any]) -> None:
        tmp_files: list[Path] = []
        try:
            ori_b64 = payload.get("orientationB64") or ""
            sch_b64 = payload.get("scheduleB64") or ""
            out_b64 = payload.get("outreachB64") or ""
            include_default = bool(payload.get("includeDefaultOrientation", True))
            theme_key = payload.get("theme", "coral")
            if theme_key not in THEMES:
                theme_key = "coral"

            schedule_data = None
            if sch_b64:
                p = _decode_b64_to_temp(sch_b64)
                tmp_files.append(p)
                schedule_data = parse_schedule_docx(p)

            outreach_data = None
            if out_b64:
                p = _decode_b64_to_temp(out_b64)
                tmp_files.append(p)
                outreach_data = parse_outreach_docx(p)

            orientation_data = None
            if ori_b64:
                p = _decode_b64_to_temp(ori_b64)
                tmp_files.append(p)
                orientation_data = parse_orientation_docx(p)
            elif include_default:
                yr = schedule_data["year"] if schedule_data else "115"
                mo = schedule_data["month"] if schedule_data else "11"
                has_out = bool(outreach_data) or True
                if schedule_data and not outreach_data:
                    has_out = any(e.get("kind") == "outreach" for e in schedule_data.get("specialEvents", [])) or True
                orientation_data = get_default_orientation(year=yr, month=mo, has_outreach=has_out)

            if not any([orientation_data, schedule_data, outreach_data]):
                self._send_json(
                    {"error": "請至少上傳一份 .docx，或勾選使用內建 Orientation 內容。"},
                    status=HTTPStatus.BAD_REQUEST,
                )
                return

            storyboard = build_storyboard(orientation_data, schedule_data, outreach_data)
            for s in storyboard["slides"]:
                s["included"] = True

            thumbs = _render_thumbs(storyboard["slides"], theme_key)

            yr = (schedule_data or orientation_data or {}).get("year", "")
            mo = (schedule_data or orientation_data or {}).get("month", "")
            prefix = f"{yr}年{mo}月_" if yr and mo else ""
            default_filename = f"{prefix}PGY_Orientation_9x16"

            self._send_json({
                "storyboard": storyboard,
                "thumbs": thumbs,
                "defaultFilename": default_filename,
            })
        except Exception as exc:  # noqa: BLE001
            self._send_json({"error": f"解析失敗：{exc}"}, status=HTTPStatus.BAD_REQUEST)
        finally:
            for p in tmp_files:
                p.unlink(missing_ok=True)

    def _handle_preview(self, payload: dict[str, Any]) -> None:
        try:
            storyboard = payload.get("storyboard") or {}
            slides = storyboard.get("slides") or []
            theme_key = payload.get("theme", "coral")
            if theme_key not in THEMES:
                theme_key = "coral"
            thumbs = _render_thumbs(slides, theme_key)
            self._send_json({"thumbs": thumbs})
        except Exception as exc:  # noqa: BLE001
            self._send_json({"error": f"預覽渲染失敗：{exc}"}, status=HTTPStatus.BAD_REQUEST)

    def _handle_generate(self, payload: dict[str, Any]) -> None:
        storyboard = payload.get("storyboard") or {}
        all_slides = storyboard.get("slides") or []
        included = [dict(s) for s in all_slides if s.get("included", True)]
        if not included:
            self._send_json({"error": "請至少勾選 1 頁投影片再開始產生影片。"}, status=HTTPStatus.BAD_REQUEST)
            return

        voice = payload.get("voice") or "zh-TW-HsiaoChenNeural"
        rate = payload.get("rate") or "+5%"
        theme_key = payload.get("theme") or "coral"
        if theme_key not in THEMES:
            theme_key = "coral"
        split_parts = bool(payload.get("splitParts", False))
        filename_base = _sanitize_filename(payload.get("filenameBase") or "PGY_老年醫學_Orientation_9x16")

        job_id = uuid.uuid4().hex[:12]
        with JOBS_LOCK:
            JOBS[job_id] = {
                "jobId": job_id,
                "status": "running",
                "progress": 0,
                "message": "已排入製作佇列...",
                "outputs": [],
                "error": None,
            }

        target_output_dir = get_output_dir()
        t = threading.Thread(
            target=_run_generate_job,
            args=(
                job_id,
                included,
                storyboard.get("meta") or {},
                voice,
                rate,
                theme_key,
                split_parts,
                filename_base,
                target_output_dir,
            ),
            daemon=True,
        )
        t.start()
        self._send_json({"jobId": job_id})


def create_server(host: str, port: int) -> tuple[ThreadingHTTPServer, int]:
    for offset in range(11):
        candidate = port + offset
        try:
            httpd = ThreadingHTTPServer((host, candidate), VideoServerHandler)
            return httpd, candidate
        except OSError:
            if offset == 10:
                raise
    raise RuntimeError("無法綁定伺服器連接埠")


def main() -> None:
    default_host = os.environ.get("HOST") or ("0.0.0.0" if CLOUD_MODE else "127.0.0.1")
    default_port = int(os.environ.get("PORT") or ("7860" if CLOUD_MODE else "8765"))

    parser = argparse.ArgumentParser(description="PGY 老年醫學 Orientation 9:16 影片產生器網頁伺服器")
    parser.add_argument("--host", default=default_host)
    parser.add_argument("--port", type=int, default=default_port)
    parser.add_argument("--no-browser", action="store_true", help="啟動後不自動開啟瀏覽器")
    args = parser.parse_args()

    httpd, actual_port = create_server(args.host, args.port)
    url = f"http://{args.host}:{actual_port}/"
    print("=" * 60)
    print("  新光醫院 老年醫學科 · PGY Orientation 9:16 影片產生器")
    print(f"  執行模式：{'雲端模式 (Cloud)' if CLOUD_MODE else '本機模式 (Local)'}")
    print(f"  密碼保護：{'已啟用 (APP_PASSWORD)' if APP_PASSWORD else '未啟用'}")
    print(f"  網頁介面位址：{url}")
    print(f"  影片輸出目錄：{get_output_dir()}")
    print("  按 Ctrl+C 可停止伺服器")
    print("=" * 60)

    if not args.no_browser and not CLOUD_MODE:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n伺服器已停止。")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
