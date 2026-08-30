"""Dependency-free local web interface for DocxFix."""

from __future__ import annotations

import json
import secrets
import sys
import tempfile
import threading
import webbrowser
from dataclasses import dataclass
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib.resources import files
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

from docxfix.formatter import (
    ContinuousPaginationOptions,
    FormatOptions,
    PaginationOptions,
    TocOptions,
    format_document,
    scan_document,
)
from docxfix.schemes import list_schemes
from docxfix.sections import PageNumberOptions, ThesisPageNumberOptions
from docxfix.tables import TableRepairOptions

MAX_UPLOAD_BYTES = 50 * 1024 * 1024
MAX_JSON_BYTES = 1024 * 1024
STATIC_FILES = {
    "/": ("web/index.html", "text/html; charset=utf-8"),
    "/index.html": ("web/index.html", "text/html; charset=utf-8"),
    "/app.js": ("web/app.js", "text/javascript; charset=utf-8"),
    "/styles.css": ("web/styles.css", "text/css; charset=utf-8"),
    "/assets/docxfix-icon.png": ("web/assets/docxfix-icon.png", "image/png"),
    "/favicon.ico": ("web/assets/docxfix.ico", "image/x-icon"),
}


@dataclass(slots=True)
class SessionDocument:
    source: Path
    original_name: str
    scheme: str
    output: Path | None = None


class SessionStore:
    def __init__(self, root: Path):
        self.root = root
        self.documents: dict[str, SessionDocument] = {}
        self.lock = threading.Lock()

    def add(self, content: bytes, filename: str, scheme: str) -> tuple[str, dict[str, object]]:
        safe_name = Path(filename).name or "document.docx"
        if Path(safe_name).suffix.casefold() != ".docx":
            raise ValueError("Please choose a .docx file")
        token = secrets.token_urlsafe(24)
        folder = self.root / token
        folder.mkdir()
        source = folder / "source.docx"
        source.write_bytes(content)
        report = scan_document(source, scheme)
        with self.lock:
            self.documents[token] = SessionDocument(source, safe_name, report.scheme)
        return token, report.to_dict()

    def get(self, token: str) -> SessionDocument:
        with self.lock:
            document = self.documents.get(token)
        if document is None:
            raise KeyError("This local session has expired")
        return document


class DocxFixServer(ThreadingHTTPServer):
    daemon_threads = True
    store: SessionStore


class RequestHandler(BaseHTTPRequestHandler):
    server: DocxFixServer

    def log_message(self, format_string: str, *args) -> None:
        return

    def _local_host(self) -> bool:
        try:
            host = urlparse(f"//{self.headers.get('Host', '')}").hostname
        except ValueError:
            return False
        return host is not None and host.casefold() in {"127.0.0.1", "localhost", "::1"}

    def _local_origin(self) -> bool:
        origin = self.headers.get("Origin")
        if origin is None:
            return True
        try:
            parsed = urlparse(origin)
            port = parsed.port or (80 if parsed.scheme == "http" else None)
        except ValueError:
            return False
        return (
            parsed.scheme == "http"
            and parsed.hostname is not None
            and parsed.hostname.casefold() in {"127.0.0.1", "localhost", "::1"}
            and port == self.server.server_port
        )

    def _send_bytes(
        self,
        content: bytes,
        content_type: str,
        status: HTTPStatus = HTTPStatus.OK,
        headers: dict[str, str] | None = None,
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self'; style-src 'self'; "
            "connect-src 'self'; img-src 'self' data:; object-src 'none'; "
            "base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
        )
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.end_headers()
        self.wfile.write(content)

    def _send_json(self, payload: dict[str, object], status: HTTPStatus = HTTPStatus.OK) -> None:
        self._send_bytes(
            json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            "application/json; charset=utf-8",
            status,
        )

    def _error(self, error: Exception, status: HTTPStatus) -> None:
        self._send_json({"error": str(error)}, status)

    def _read_body(self, maximum: int) -> bytes:
        raw_length = self.headers.get("Content-Length")
        if raw_length is None:
            raise ValueError("Missing Content-Length")
        length = int(raw_length)
        if length < 1 or length > maximum:
            raise ValueError(f"Request must be between 1 and {maximum} bytes")
        return self.rfile.read(length)

    def _read_json(self) -> dict[str, object]:
        payload = json.loads(self._read_body(MAX_JSON_BYTES).decode("utf-8"))
        if not isinstance(payload, dict):
            raise ValueError("Expected a JSON object")
        return payload

    def do_GET(self) -> None:  # noqa: N802
        if not self._local_host():
            self._error(PermissionError("Local access only"), HTTPStatus.FORBIDDEN)
            return
        route = urlparse(self.path).path
        try:
            if route == "/api/schemes":
                self._schemes()
            elif route.startswith("/api/download/"):
                self._download(unquote(route.removeprefix("/api/download/")))
            elif route in STATIC_FILES:
                self._static(route)
            else:
                self._error(FileNotFoundError("Not found"), HTTPStatus.NOT_FOUND)
        except KeyError as error:
            self._error(error, HTTPStatus.NOT_FOUND)
        except (OSError, ValueError) as error:
            self._error(error, HTTPStatus.BAD_REQUEST)

    def do_POST(self) -> None:  # noqa: N802
        if not self._local_host() or not self._local_origin():
            self._error(PermissionError("Local access only"), HTTPStatus.FORBIDDEN)
            return
        route = urlparse(self.path)
        try:
            if route.path == "/api/scan":
                self._scan(parse_qs(route.query))
            elif route.path == "/api/rescan":
                self._rescan(self._read_json())
            elif route.path == "/api/fix":
                self._fix(self._read_json())
            elif route.path == "/api/shutdown":
                self._shutdown(self._read_json())
            else:
                self._error(FileNotFoundError("Not found"), HTTPStatus.NOT_FOUND)
        except KeyError as error:
            self._error(error, HTTPStatus.NOT_FOUND)
        except (IndexError, json.JSONDecodeError, OSError, TypeError, ValueError) as error:
            self._error(error, HTTPStatus.BAD_REQUEST)

    def _static(self, route: str) -> None:
        resource, mime = STATIC_FILES[route]
        content = files("docxfix").joinpath(*resource.split("/")).read_bytes()
        self._send_bytes(content, mime)

    def _schemes(self) -> None:
        payload = [
            {
                "id": scheme.id,
                "nameZh": scheme.name_zh_tw,
                "nameEn": scheme.name_en,
                "descriptionZh": scheme.description_zh_tw,
                "descriptionEn": scheme.description_en,
                "preview": scheme.preview,
            }
            for scheme in list_schemes()
        ]
        self._send_json({"schemes": payload})

    def _scan(self, query: dict[str, list[str]]) -> None:
        filename = query.get("filename", ["document.docx"])[0]
        scheme = query.get("scheme", ["auto"])[0]
        allowed = {"auto", *(item.id for item in list_schemes())}
        if scheme not in allowed:
            raise ValueError("Unknown numbering preset")
        token, report = self.server.store.add(self._read_body(MAX_UPLOAD_BYTES), filename, scheme)
        self._send_json({"token": token, "report": report})

    def _rescan(self, payload: dict[str, object]) -> None:
        token = str(payload.get("token", ""))
        scheme = str(payload.get("scheme", "auto"))
        allowed = {"auto", *(item.id for item in list_schemes())}
        if scheme not in allowed:
            raise ValueError("Unknown numbering preset")
        document = self.server.store.get(token)
        report = scan_document(document.source, scheme)
        document.scheme = report.scheme
        self._send_json({"token": token, "report": report.to_dict()})

    def _fix(self, payload: dict[str, object]) -> None:
        token = str(payload.get("token", ""))
        document = self.server.store.get(token)
        scheme = str(payload.get("scheme", document.scheme))
        candidate_ids = payload.get("candidateIds")
        if not isinstance(candidate_ids, list) or not all(
            isinstance(item, str) for item in candidate_ids
        ):
            raise ValueError("candidateIds must be a list")

        toc_payload = payload.get("toc", {})
        page_payload = payload.get("pagination", {})
        table_payload = payload.get("tables", {})
        if not all(isinstance(item, dict) for item in (toc_payload, page_payload, table_payload)):
            raise ValueError("Invalid formatting options")

        toc = None
        if toc_payload.get("enabled"):
            toc = TocOptions(
                before_paragraph=int(toc_payload["beforeParagraph"]),
                title=str(toc_payload.get("title", "目錄")),
                depth=int(toc_payload.get("depth", 5)),
            )
        pagination = None
        if page_payload.get("enabled"):
            page_mode = str(page_payload.get("mode", "split"))
            if page_mode == "continuous":
                pagination = ContinuousPaginationOptions(
                    PageNumberOptions(
                        number_format=str(page_payload.get("format", "decimal")),
                        start_at=int(page_payload.get("start", 1)),
                    )
                )
            elif page_mode == "split":
                pagination = PaginationOptions(
                    front_matter_starts_at=int(page_payload["frontStart"]),
                    body_starts_at=int(page_payload["bodyStart"]),
                    numbering=ThesisPageNumberOptions(
                        front_format=str(page_payload.get("frontFormat", "lowerRoman")),
                        body_format=str(page_payload.get("bodyFormat", "decimal")),
                        restart_front_at=int(page_payload.get("frontStartAt", 1)),
                        restart_body_at=int(page_payload.get("bodyStartAt", 1)),
                    ),
                )
            else:
                raise ValueError("Unknown page-number mode")
        tables = None
        if table_payload.get("enabled"):
            tables = TableRepairOptions(
                repeat_header_rows=int(table_payload.get("repeatHeaderRows", 1)),
                row_policy=str(table_payload.get("rowPolicy", "allow_split")),
            )

        report = format_document(
            document.source,
            options=FormatOptions(
                scheme=scheme,
                selected_candidate_ids=frozenset(candidate_ids),
                toc=toc,
                pagination=pagination,
                tables=tables,
            ),
        )
        document.output = Path(report.output_path)
        self._send_json(
            {
                "report": report.to_dict(),
                "downloadUrl": f"/api/download/{quote(token)}",
            }
        )

    def _download(self, token: str) -> None:
        document = self.server.store.get(token)
        if document.output is None or not document.output.is_file():
            raise FileNotFoundError("No repaired copy is ready")
        stem = Path(document.original_name).stem
        filename = f"{stem}-fixed.docx"
        self._send_bytes(
            document.output.read_bytes(),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
        )

    def _shutdown(self, payload: dict[str, object]) -> None:
        if payload:
            raise ValueError("Shutdown request must be empty")
        self._send_json({"closed": True})
        threading.Thread(target=self.server.shutdown, daemon=True).start()


def run_server(
    host: str = "127.0.0.1",
    port: int = 0,
    *,
    open_browser: bool = True,
) -> None:
    """Run the local-only web interface until interrupted."""

    if host.casefold() not in {"127.0.0.1", "localhost"}:
        raise ValueError("DocxFix only binds to the local computer")
    with tempfile.TemporaryDirectory(prefix="docxfix-") as temporary:
        server = DocxFixServer((host, port), RequestHandler)
        server.store = SessionStore(Path(temporary))
        actual_host, actual_port = server.server_address[:2]
        display_host = "127.0.0.1" if actual_host in ("0.0.0.0", "::") else actual_host
        url = f"http://{display_host}:{actual_port}/"
        if sys.stdout is not None:
            print(f"DocxFix is running locally at {url}")
        if open_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
        finally:
            server.server_close()
