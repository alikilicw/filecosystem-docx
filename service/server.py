"""HTTP service that turns PDFs into Word documents, for the document worker.

    POST /convert   body: the PDF (application/pdf)
                    200 the .docx; X-Pages: pages converted, X-Skipped-Pages:
                        pages the converter gave up on (left out of the file)
                    413 larger than MAX_BYTES
                    422 {"code": ...}: not_pdf, encrypted, too_many_pages,
                        convert_failed (damaged, timed out, or no page came out)
                    429 every slot is busy
    GET  /health    200

Each conversion runs in a child process that the service kills when it runs
past TIMEOUT, and whose memory goes back to the system when it ends: a hostile
or broken PDF costs one process, not the service. CONCURRENCY processes run at
once; a request that finds them all busy waits up to QUEUE_WAIT seconds, then
gets a 429 so the worker can retry later.

Only the standard library and the converter are used, and the service binds
to the address in LISTEN (all interfaces on port 8000 by default): it is meant
for an internal network that only the worker can reach.
"""

from __future__ import annotations

import json
import logging
import multiprocessing as mp
import os
import signal
import sys
import tempfile
import threading
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

log = logging.getLogger("docx-service")

MAX_BYTES = int(os.environ.get("MAX_BYTES", str(60 << 20)))
MAX_PAGES = int(os.environ.get("MAX_PAGES", "50"))
TIMEOUT = float(os.environ.get("TIMEOUT", "300"))
CONCURRENCY = int(os.environ.get("CONCURRENCY", "2"))
QUEUE_WAIT = float(os.environ.get("QUEUE_WAIT", "30"))
LISTEN = os.environ.get("LISTEN", "0.0.0.0:8000")

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

slots: threading.BoundedSemaphore | None = None  # set in main()


class Failure(Exception):
    def __init__(self, status: int, code: str, detail: str = ""):
        super().__init__(detail or code)
        self.status, self.code, self.detail = status, code, detail


def _convert(pdf_path: str, docx_path: str, result: "mp.connection.Connection") -> None:
    """Child process: convert, then report pages done and pages skipped."""
    skipped: list[str] = []

    class Skips(logging.Handler):
        def emit(self, record: logging.LogRecord) -> None:
            if record.getMessage().startswith("Ignore page"):
                skipped.append(record.getMessage())

    root = logging.getLogger()
    root.setLevel(logging.ERROR)
    root.addHandler(Skips())
    try:
        import pypdfium2 as pdfium
        from docx_from_pdf import Converter

        try:
            doc = pdfium.PdfDocument(pdf_path)
        except pdfium.PdfiumError as e:
            text = str(e).lower()
            result.send(("encrypted" if "password" in text else "not_pdf", str(e)))
            return
        pages = len(doc)
        doc.close()
        if pages == 0:
            result.send(("not_pdf", "no pages"))
            return
        if pages > MAX_PAGES:
            result.send(("too_many_pages", f"{pages} pages, at most {MAX_PAGES}"))
            return

        converter = Converter(pdf_path)
        try:
            converter.convert(docx_path)
        finally:
            converter.close()
        # one message per page left out, from parsing or from writing
        skipped_pages = {m.split()[2] for m in skipped if len(m.split()) > 2}
        if len(skipped_pages) >= pages:
            result.send(("convert_failed", "no page could be converted"))
            return
        result.send(("ok", (pages, len(skipped_pages))))
    except Exception as e:  # noqa: BLE001 - anything the converter raises is the file's
        result.send(("convert_failed", f"{type(e).__name__}: {e}"))


def convert(pdf: bytes) -> tuple[bytes, int, int]:
    if not pdf.startswith(b"%PDF-") and b"%PDF-" not in pdf[:1024]:
        raise Failure(HTTPStatus.UNPROCESSABLE_ENTITY, "not_pdf")
    if not slots.acquire(timeout=QUEUE_WAIT):
        raise Failure(HTTPStatus.TOO_MANY_REQUESTS, "busy")
    try:
        with tempfile.TemporaryDirectory(prefix="docx-") as work:
            pdf_path = os.path.join(work, "in.pdf")
            docx_path = os.path.join(work, "out.docx")
            with open(pdf_path, "wb") as f:
                f.write(pdf)

            ctx = mp.get_context("spawn")
            receive, send = ctx.Pipe(duplex=False)
            child = ctx.Process(target=_convert, args=(pdf_path, docx_path, send), daemon=True)
            child.start()
            send.close()
            got = receive.poll(TIMEOUT)
            outcome = receive.recv() if got else None
            child.join(5 if got else 0)
            if child.is_alive():
                child.kill()
                child.join()
            if outcome is None:
                if not got:
                    raise Failure(HTTPStatus.UNPROCESSABLE_ENTITY, "convert_failed", f"timed out after {TIMEOUT:.0f}s")
                raise Failure(HTTPStatus.UNPROCESSABLE_ENTITY, "convert_failed", f"converter exited with {child.exitcode}")

            code, detail = outcome
            if code != "ok":
                raise Failure(HTTPStatus.UNPROCESSABLE_ENTITY, code, str(detail))
            with open(docx_path, "rb") as f:
                return f.read(), detail[0], detail[1]
    except EOFError:
        raise Failure(HTTPStatus.UNPROCESSABLE_ENTITY, "convert_failed", "the converter crashed") from None
    finally:
        slots.release()


class Handler(BaseHTTPRequestHandler):
    server_version = "docx-service"
    protocol_version = "HTTP/1.1"

    def do_GET(self) -> None:
        if self.path == "/health":
            self._send(HTTPStatus.OK, b"ok", "text/plain")
        else:
            self._error(HTTPStatus.NOT_FOUND, "not_found")

    def do_POST(self) -> None:
        if self.path != "/convert":
            self._error(HTTPStatus.NOT_FOUND, "not_found")
            return
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            self._error(HTTPStatus.LENGTH_REQUIRED, "length_required")
            return
        if length > MAX_BYTES:
            self.close_connection = True
            self._error(HTTPStatus.REQUEST_ENTITY_TOO_LARGE, "too_large")
            return
        pdf = self.rfile.read(length)
        try:
            data, pages, skipped = convert(pdf)
        except Failure as f:
            log.warning("convert failed: %s %s", f.code, f.detail)
            self._error(f.status, f.code, f.detail)
            return
        log.info("converted %d pages (%d skipped) into %d bytes", pages, skipped, len(data))
        self._send(HTTPStatus.OK, data, DOCX_MIME, {"X-Pages": str(pages), "X-Skipped-Pages": str(skipped)})

    def _error(self, status: int, code: str, detail: str = "") -> None:
        body = json.dumps({"code": code, "detail": detail[:300]}).encode()
        self._send(status, body, "application/json")

    def _send(self, status: int, body: bytes, mime: str, headers: dict | None = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, fmt: str, *args) -> None:  # the conversions log what matters
        pass


def main() -> None:
    global slots
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", stream=sys.stderr)
    slots = threading.BoundedSemaphore(CONCURRENCY)
    host, _, port = LISTEN.rpartition(":")
    server = ThreadingHTTPServer((host or "0.0.0.0", int(port)), Handler)
    server.daemon_threads = True
    signal.signal(signal.SIGTERM, lambda *_: threading.Thread(target=server.shutdown).start())
    log.info("listening on %s (concurrency %d, max %d pages, timeout %.0fs)", LISTEN, CONCURRENCY, MAX_PAGES, TIMEOUT)
    server.serve_forever()


if __name__ == "__main__":
    main()
