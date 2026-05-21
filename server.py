from __future__ import annotations

from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse
import argparse
import cgi
import json
import mimetypes
import shutil
import uuid
import zipfile

from bom_allocation_web.processor import build_source_indexes, process_allocation_with_indexes, safe_output_name


APP_ROOT = Path(__file__).resolve().parent
STATIC_ROOT = APP_ROOT / "static"
RUNTIME_ROOT = APP_ROOT / "runtime"


class AllocationRequestHandler(BaseHTTPRequestHandler):
    server_version = "BOMAllocationWeb/1.0"

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/":
            self.serve_static("index.html")
            return
        if parsed.path.startswith("/static/"):
            self.serve_static(parsed.path.removeprefix("/static/"))
            return
        if parsed.path.startswith("/download/"):
            self.serve_download(parsed.path)
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self):
        if urlparse(self.path).path != "/api/process":
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        try:
            payload = self.parse_upload()
            response = self.process_upload(payload)
            self.write_json(HTTPStatus.OK, response)
        except ValueError as exc:
            self.write_json(HTTPStatus.BAD_REQUEST, {"ok": False, "message": str(exc)})
        except Exception as exc:
            self.write_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "message": f"处理失败：{exc}"})

    def parse_upload(self):
        content_type = self.headers.get("content-type", "")
        if "multipart/form-data" not in content_type:
            raise ValueError("请使用表单上传 Excel 文件")

        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": content_type,
            },
        )

        source = form["source"] if "source" in form else None
        allocations = form["allocations"] if "allocations" in form else []
        if not isinstance(allocations, list):
            allocations = [allocations]

        if source is None or not getattr(source, "filename", ""):
            raise ValueError("请上传原表")

        valid_allocations = [item for item in allocations if getattr(item, "filename", "")]
        if not valid_allocations:
            raise ValueError("请至少上传一份 Allocation 表")

        return {"source": source, "allocations": valid_allocations}

    def process_upload(self, payload):
        session_id = uuid.uuid4().hex
        session_root = RUNTIME_ROOT / session_id
        upload_root = session_root / "uploads"
        output_root = session_root / "outputs"
        upload_root.mkdir(parents=True, exist_ok=True)
        output_root.mkdir(parents=True, exist_ok=True)

        source_file = payload["source"]
        source_path = upload_root / sanitize_filename(source_file.filename, "source.xlsx")
        save_uploaded_file(source_file, source_path)

        valid_set_index, valid_apn_index = build_source_indexes(source_path)
        results = []
        output_paths = []

        for index, allocation_file in enumerate(payload["allocations"], start=1):
            input_name = sanitize_filename(allocation_file.filename, f"allocation_{index}.xlsx")
            allocation_path = upload_root / input_name
            save_uploaded_file(allocation_file, allocation_path)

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

    def serve_static(self, relative_path):
        path = (STATIC_ROOT / relative_path).resolve()
        if not path.is_file() or STATIC_ROOT.resolve() not in path.parents:
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        data = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def serve_download(self, request_path):
        parts = request_path.split("/", 3)
        if len(parts) != 4:
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        session_id = parts[2]
        file_name = sanitize_filename(unquote(parts[3]), "download.xlsx")
        output_root = (RUNTIME_ROOT / session_id / "outputs").resolve()
        file_path = (output_root / file_name).resolve()
        if not file_path.is_file() or output_root not in file_path.parents:
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        content_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
        data = file_path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(file_path.name)}")
        self.end_headers()
        self.wfile.write(data)

    def write_json(self, status, payload):
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format, *args):
        print(f"{self.address_string()} - {format % args}")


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


def save_uploaded_file(field, destination: Path):
    with destination.open("wb") as out:
        shutil.copyfileobj(field.file, out)


def main():
    parser = argparse.ArgumentParser(description="BOM Allocation ratio web processor")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()

    RUNTIME_ROOT.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((args.host, args.port), AllocationRequestHandler)
    print(f"Serving BOM Allocation web tool at http://{args.host}:{args.port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("Shutting down")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
