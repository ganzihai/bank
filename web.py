#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""消费账单整理工具 —— 网页版。

浏览器上传账单文件 → 确认后开始处理 → 完成后下载整理好的工作簿。
"""

from __future__ import annotations

import os
import shutil
import threading
import time
import uuid
from datetime import date
from pathlib import Path

from flask import Flask, abort, redirect, render_template, request, send_file, url_for

from main import process

DATA_DIR = Path(os.environ.get("DATA_DIR", "/data"))
OUTPUT_DIR = Path(os.environ.get("OUTPUT_DIR", str(DATA_DIR / "output")))
UPLOAD_ROOT = Path(os.environ.get("UPLOAD_DIR", str(DATA_DIR / "work")))
ALLOWED_SUFFIX = {".xlsx", ".xlsm", ".csv"}
MAX_MB = 200
RESULT_TTL = 6 * 3600        # 处理结果保留 6 小时
UPLOAD_TTL = 2 * 3600        # 上传的原始账单保留 2 小时

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_MB * 1024 * 1024

RESULTS: dict[str, dict] = {}
LOCK = threading.Lock()


def _defaults() -> tuple[str, str]:
    today = date.today()
    return today.replace(day=1).isoformat(), today.isoformat()


def _cleanup() -> None:
    """清理过期的结果文件与残留的上传目录。"""
    now = time.time()
    with LOCK:
        for token, item in list(RESULTS.items()):
            if now - item["created"] > RESULT_TTL:
                Path(item["path"]).unlink(missing_ok=True)
                RESULTS.pop(token, None)
    for folder in UPLOAD_ROOT.glob("upload-*"):
        try:
            if now - folder.stat().st_mtime > UPLOAD_TTL:
                shutil.rmtree(folder, ignore_errors=True)
        except OSError:
            continue


def _safe_name(name: str) -> str:
    name = Path(name.replace("\\", "/")).name
    name = "".join(ch for ch in name if ch not in '/\\:*?"<>|').strip()
    return name or "bill.xlsx"


def _render_error(message: str, start: str, end: str, status: int = 400):
    return render_template("upload.html", start=start, end=end, max_mb=MAX_MB, error=message), status


@app.get("/")
def index():
    _cleanup()
    start, end = _defaults()
    return render_template("upload.html", start=start, end=end, max_mb=MAX_MB, error=None)


@app.post("/process")
def handle():
    _cleanup()
    start = (request.form.get("start") or "").strip()
    end = (request.form.get("end") or "").strip()
    files = [f for f in request.files.getlist("files") if f and f.filename]

    if not files:
        return _render_error("请先选择要整理的账单文件。", start, end)
    if bool(start) != bool(end):
        return _render_error("开始日期与结束日期需要同时填写，或都留空由程序自动识别。", start, end)
    if start and end and start > end:
        return _render_error("开始日期不能晚于结束日期。", start, end)

    UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    folder = UPLOAD_ROOT / f"upload-{uuid.uuid4().hex[:12]}"
    folder.mkdir(parents=True, exist_ok=True)

    skipped: list[str] = []
    try:
        for item in files:
            if Path(item.filename).suffix.lower() not in ALLOWED_SUFFIX:
                skipped.append(item.filename)
                continue
            item.save(folder / _safe_name(item.filename))
        if not any(folder.iterdir()):
            return _render_error("没有可处理的文件，仅支持 .xlsx / .xlsm / .csv 格式的账单。", start, end)

        try:
            result = process(folder, OUTPUT_DIR, start or None, end or None)
        except (ValueError, FileNotFoundError) as exc:
            return _render_error(str(exc), start or _defaults()[0], end or _defaults()[1])

        token = uuid.uuid4().hex
        with LOCK:
            RESULTS[token] = {
                "path": str(result["path"]),
                "filename": result["filename"],
                "created": time.time(),
                "skipped_input": skipped,
                "result": result,
            }
        return redirect(url_for("show_result", token=token))
    finally:
        shutil.rmtree(folder, ignore_errors=True)


@app.get("/result/<token>")
def show_result(token: str):
    item = RESULTS.get(token)
    if not item or not Path(item["path"]).exists():
        abort(404)
    return render_template(
        "result.html",
        token=token,
        result=item["result"],
        unsupported=item["skipped_input"],
        ttl_hours=RESULT_TTL // 3600,
    )


@app.get("/download/<token>")
def download(token: str):
    item = RESULTS.get(token)
    if not item or not Path(item["path"]).exists():
        abort(404)
    return send_file(item["path"], as_attachment=True, download_name=item["filename"])


@app.get("/healthz")
def healthz():
    return {"status": "ok"}


@app.errorhandler(404)
def not_found(_):
    return _render_error("页面或文件不存在，可能已过期（处理结果保留 6 小时）。", *_defaults(), status=404)


@app.errorhandler(413)
def too_large(_):
    return _render_error(f"上传的文件总大小超过 {MAX_MB} MB，请分批上传。", *_defaults(), status=413)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8080")), debug=True)
