#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Excel 表格多条件筛选求和 Web UI。"""

from __future__ import annotations

import atexit
import os
import secrets
import shutil
import tempfile
import time
import uuid
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, session

from sum_bill import (
    SUPPORTED_EXTENSIONS,
    build_filter_spec,
    compute_sum,
    get_column_values,
    get_headers,
)

BASE_DIR = Path(__file__).resolve().parent
# 使用系统临时目录（Windows 存储感知 / 磁盘清理会识别并清理）
TEMP_ROOT = Path(tempfile.gettempdir()) / "excel_sum_web"
# 工作目录空闲超过该秒数后会被自动删除（可通过环境变量 EXCEL_SUM_TEMP_TTL 调整，单位：秒）
TEMP_TTL_SECONDS = int(os.environ.get("EXCEL_SUM_TEMP_TTL", 2 * 3600))
_CLEANUP_INTERVAL = 300
_last_cleanup_at = 0.0

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"))
app.secret_key = os.environ.get("FLASK_SECRET", secrets.token_hex(32))
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200MB


def safe_filename(name: str) -> str:
    name = Path(name).name.replace("\x00", "").strip()
    return name or "upload.csv"


def ensure_temp_root() -> None:
    TEMP_ROOT.mkdir(parents=True, exist_ok=True)


def touch_path(path: Path) -> None:
    """更新访问时间，用于判断目录是否仍在使用。"""
    now = time.time()
    try:
        os.utime(path, (now, now))
    except OSError:
        pass


def remove_work_dir(path: Path | None) -> None:
    if path and path.is_dir():
        shutil.rmtree(path, ignore_errors=True)


def cleanup_stale_workdirs() -> int:
    """清理系统临时目录下过期的会话工作目录。"""
    global _last_cleanup_at
    if not TEMP_ROOT.is_dir():
        return 0
    now = time.time()
    removed = 0
    for entry in TEMP_ROOT.iterdir():
        if not entry.is_dir() or not entry.name.startswith("excel_sum_"):
            continue
        try:
            idle_seconds = now - entry.stat().st_mtime
            if idle_seconds >= TEMP_TTL_SECONDS:
                shutil.rmtree(entry, ignore_errors=True)
                removed += 1
        except OSError:
            pass
    _last_cleanup_at = now
    return removed


def maybe_cleanup_stale() -> None:
    global _last_cleanup_at
    now = time.time()
    if now - _last_cleanup_at < _CLEANUP_INTERVAL:
        return
    cleanup_stale_workdirs()


def migrate_legacy_upload_dir() -> None:
    """迁移并删除项目目录下的旧上传文件夹。"""
    legacy = BASE_DIR / ".uploads"
    if legacy.is_dir():
        shutil.rmtree(legacy, ignore_errors=True)


def get_session_files() -> list[dict]:
    return session.setdefault("files", [])


def set_session_files(files: list[dict]) -> None:
    session["files"] = files
    session.modified = True


def get_work_dir() -> Path | None:
    raw = session.get("work_dir")
    if not raw:
        return None
    path = Path(raw)
    return path if path.is_dir() else None


def clear_session_uploads() -> None:
    remove_work_dir(get_work_dir())
    session.pop("work_dir", None)
    set_session_files([])


def get_or_create_work_dir() -> Path:
    work_dir = get_work_dir()
    if work_dir:
        touch_path(work_dir)
        return work_dir

    ensure_temp_root()
    cleanup_stale_workdirs()
    work_dir = Path(tempfile.mkdtemp(prefix="excel_sum_", dir=TEMP_ROOT))
    session["work_dir"] = str(work_dir.resolve())
    session.modified = True
    return work_dir


def touch_session_work_dir() -> None:
    work_dir = get_work_dir()
    if work_dir:
        touch_path(work_dir)


def delete_uploaded_files(paths: list[Path]) -> None:
    work_dir = get_work_dir()
    for path in paths:
        try:
            if path.is_file():
                path.unlink()
        except OSError:
            pass
    if work_dir and work_dir.is_dir() and not any(work_dir.iterdir()):
        clear_session_uploads()


def resolve_selected_files(file_ids: list[str]) -> list[Path]:
    touch_session_work_dir()
    store = {item["id"]: item for item in get_session_files()}
    ids = file_ids or list(store.keys())
    if not ids:
        raise FileNotFoundError("请先选择并上传 CSV 文件")

    paths: list[Path] = []
    for fid in ids:
        item = store.get(fid)
        if not item:
            raise FileNotFoundError(f"文件不存在或已失效: {fid}")
        path = Path(item["path"])
        if not path.is_file():
            raise FileNotFoundError(f"文件不存在或已失效: {item['name']}")
        paths.append(path.resolve())
    return paths


@app.before_request
def before_request_cleanup():
    maybe_cleanup_stale()
    if request.path.startswith("/api/"):
        touch_session_work_dir()


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/upload", methods=["POST"])
def api_upload():
    incoming = request.files.getlist("files")
    if not incoming:
        return jsonify({"error": "未选择任何文件"}), 400

    append = request.args.get("append") == "1"
    if not append:
        clear_session_uploads()
        uploaded: list[dict] = []
    else:
        uploaded = list(get_session_files())

    work_dir = get_or_create_work_dir()

    for fs in incoming:
        if not fs.filename:
            continue
        name = safe_filename(fs.filename)
        if Path(name).suffix.lower() not in SUPPORTED_EXTENSIONS:
            exts = ", ".join(sorted(SUPPORTED_EXTENSIONS))
            return jsonify({"error": f"不支持的文件格式: {name}，支持: {exts}"}), 400

        fid = uuid.uuid4().hex[:12]
        dest_path = work_dir / f"{fid}_{name}"
        fs.save(dest_path)
        uploaded.append({
            "id": fid,
            "name": name,
            "path": str(dest_path.resolve()),
        })

    if not uploaded:
        return jsonify({"error": "未选择任何有效的 CSV 文件"}), 400

    touch_path(work_dir)
    set_session_files(uploaded)
    return jsonify({
        "files": [{"id": f["id"], "name": f["name"]} for f in uploaded],
    })


@app.route("/api/upload", methods=["DELETE"])
def api_clear_upload():
    clear_session_uploads()
    return jsonify({"ok": True})


@app.route("/api/files")
def api_files():
    work_dir = get_work_dir()
    if not work_dir:
        return jsonify({"files": []})
    touch_path(work_dir)
    return jsonify({
        "files": [
            {"id": f["id"], "name": f["name"]}
            for f in get_session_files()
        ],
    })


@app.route("/api/headers")
def api_headers():
    try:
        files = resolve_selected_files(request.args.getlist("file"))
        return jsonify({"headers": get_headers(files)})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/values")
def api_values():
    column = request.args.get("column", "").strip()
    if not column:
        return jsonify({"error": "请指定 column 参数"}), 400
    try:
        files = resolve_selected_files(request.args.getlist("file"))
        values = get_column_values(files, column)
        return jsonify({"column": column, "values": values})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/sum", methods=["POST"])
def api_sum():
    data = request.get_json(silent=True) or {}
    files_sel = data.get("files") or []
    filters_in = data.get("filters") or []
    sum_column = (data.get("sum_column") or "").strip()

    if not sum_column:
        return jsonify({"error": "请选择求和列"}), 400
    if not filters_in:
        return jsonify({"error": "请至少添加一条筛选条件"}), 400

    try:
        files = resolve_selected_files(files_sel)
        filter_specs = [
            f"{item['column']}={item['value']}"
            for item in filters_in
            if item.get("column") and item.get("value")
        ]
        if not filter_specs:
            return jsonify({"error": "筛选条件不完整"}), 400

        filters = build_filter_spec(filter_specs, None, [])
        result = compute_sum(files, filters, sum_column)
        return jsonify(result)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


def init_temp_storage() -> None:
    migrate_legacy_upload_dir()
    ensure_temp_root()
    removed = cleanup_stale_workdirs()
    if removed:
        print(f"已清理 {removed} 个过期的临时工作目录")


def main() -> None:
    init_temp_storage()
    atexit.register(cleanup_stale_workdirs)

    port = 8765
    url = f"http://127.0.0.1:{port}"
    ttl_hours = TEMP_TTL_SECONDS / 3600
    print(f"表格筛选求和 Web UI: {url}")
    print(f"临时文件目录: {TEMP_ROOT}")
    print(f"空闲 {ttl_hours:g} 小时后自动清理（环境变量 EXCEL_SUM_TEMP_TTL=秒数 可调整）")
    print("按 Ctrl+C 停止服务")
    webbrowser.open(url)
    app.run(host="127.0.0.1", port=port, debug=False)


if __name__ == "__main__":
    main()
