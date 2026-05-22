from __future__ import annotations

from pathlib import Path
from tempfile import gettempdir
from urllib.parse import quote
import uuid
import zipfile

from flask import Flask, abort, jsonify, request, send_file, send_from_directory

try:
    from bom_allocation_web.processor import build_source_indexes, process_allocation_with_indexes, safe_output_name
except ModuleNotFoundError:
    from processor import build_source_indexes, process_allocation_with_indexes, safe_output_name


APP_ROOT = Path(__file__).resolve().parents[1]
STATIC_ROOT = APP_ROOT / "static"
RUNTIME_ROOT = Path(gettempdir()) / "bom_allocation_web"

app = Flask(__name__, static_folder=None)


def sanitize_filename(name: str, fallback: str) -> str:
    cleaned = Path(name or fallback).name
    cleaned = "".join("_" if ch in '<>:"/\\|?*\x00' else ch for ch in cleaned).strip()
    if not cleaned:
        cleaned = fallback
    if not Path(cleaned).suffix and Path(fallback).suffix:
        cleaned = f"{cleaned}{Path(fallback).suffix}"
    return cleaned


def unique_output_name(directory: Path, desired_name: str) -> str:
    candidate = desired_name
    stem = Path(desired_name).stem
    suffix = Path(desired_name).suffix
    index = 2
    while (directory / candidate).exists():
        candidate = f"{stem}_{index}{suffix}"
        index += 1
    return candidate


@app.get("/")
def index():
    return send_from_directory(STATIC_ROOT, "index.html")


@app.get("/static/<path:file_path>")
def static_file(file_path: str):
    return send_from_directory(STATIC_ROOT, file_path)


@app.post("/api/process")
def process_upload():
    source = request.files.get("source")
    allocations = [item for item in request.files.getlist("allocations") if item.filename]

    if source is None or not source.filename:
        return jsonify({"ok": False, "message": "请上传原表"}), 400
    if not allocations:
        return jsonify({"ok": False, "message": "请至少上传一份 Allocation 表"}), 400

    try:
        response = handle_upload(source, allocations)
    except ValueError as exc:
        return jsonify({"ok": False, "message": str(exc)}), 400
    except Exception as exc:
        return jsonify({"ok": False, "message": f"处理失败：{exc}"}), 500

    return jsonify(response)


@app.get("/download/<session_id>/<path:file_name>")
def download(session_id: str, file_name: str):
    output_root = (RUNTIME_ROOT / session_id / "outputs").resolve()
    file_path = (output_root / sanitize_filename(file_name, "download.xlsx")).resolve()
    if not file_path.is_file() or output_root not in file_path.parents:
        abort(404)
    return send_file(file_path, as_attachment=True, download_name=file_path.name)


def handle_upload(source, allocations):
    session_id = uuid.uuid4().hex
    session_root = RUNTIME_ROOT / session_id
    upload_root = session_root / "uploads"
    output_root = session_root / "outputs"
    upload_root.mkdir(parents=True, exist_ok=True)
    output_root.mkdir(parents=True, exist_ok=True)

    source_path = upload_root / sanitize_filename(source.filename, "source.xlsx")
    source.save(source_path)

    valid_set_index, valid_apn_index = build_source_indexes(source_path)
    results = []
    output_paths = []

    for index, allocation in enumerate(allocations, start=1):
        input_name = sanitize_filename(allocation.filename, f"allocation_{index}.xlsx")
        allocation_path = upload_root / input_name
        allocation.save(allocation_path)

        output_name = unique_output_name(output_root, safe_output_name(input_name))
        output_path = output_root / output_name
        result = process_allocation_with_indexes(
            allocation_path,
            output_path,
            valid_set_index,
            valid_apn_index,
        )
        output_paths.append(output_path)
        results.append(
            {
                "inputName": result.input_name,
                "outputName": result.output_name,
                "downloadUrl": f"/download/{session_id}/{quote(result.output_name)}",
                "sheetName": result.sheet_name,
                "rows": result.rows,
                "groups": result.groups,
                "filledRows": result.filled_rows,
                "hashRows": result.hash_rows,
                "filledGroups": result.filled_groups,
                "badFilledGroups": result.bad_filled_groups,
                "mixedGroups": result.mixed_groups,
                "outputHeader": result.output_header,
                "outputColumn": result.output_column,
            }
        )

    zip_url = None
    if len(output_paths) > 1:
        zip_name = "allocation_results.zip"
        zip_path = output_root / zip_name
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for output_path in output_paths:
                zf.write(output_path, output_path.name)
        zip_url = f"/download/{session_id}/{quote(zip_name)}"

    return {"ok": True, "sessionId": session_id, "results": results, "zipUrl": zip_url}
