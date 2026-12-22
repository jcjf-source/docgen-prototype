"""HTTP server with the endpoints of Windward's RESTful engine, version 2."""
import base64
import json
import logging
import re
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from lxml import etree

from .errors import DocgenError
from .files import folder_loader
from .inspect import metrics, tag_tree
from .package import parser
from .service import generate, template_bytes

log = logging.getLogger("docgen")
VERSION = "0.1.0"
KINDS = {"document": "Document", "metrics": "Metrics", "tagtree": "TagTree"}
MIME = {"pdf": "application/pdf", "rtf": "application/rtf", "html": "text/html", "txt": "text/plain",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
ROUTE = re.compile(r"/v2/(document|metrics|tagtree)(?:/([\w-]{1,36})(?:/(status|meta|file))?)?/?$")
LISTS = {"Datasources", "Parameters", "Properties", "Datasets", "Errors", "ImportInfo", "Pages", "Vars", "Children",
         "Variables", "DatasourceProfiles"}
WAITING, RUNNING, DONE, FAILED = 202, 201, 302, 500


class Jobs:
    """Work in progress and finished results, held in memory until deleted or expired."""

    def __init__(self, workers=2, keep_seconds=3600, limit=1000):
        self.pool = ThreadPoolExecutor(workers)
        self.keep, self.limit = keep_seconds, limit
        self.items, self.lock = {}, threading.Lock()

    def start(self, kind, request, work):
        guid = str(uuid.uuid4())
        job = {"kind": kind, "status": WAITING, "result": None, "error": None, "time": time.time(),
               "format": (request.get("OutputFormat") or "docx").lower()}
        with self.lock:
            now = time.time()
            for old in [g for g, j in self.items.items() if j["status"] in (DONE, FAILED) and now - j["time"] > self.keep]:
                del self.items[old]
            if len(self.items) >= self.limit:
                raise DocgenError("too many jobs are waiting; try again later")
            self.items[guid] = job

        def run():
            job["status"] = RUNNING
            try:
                job["result"] = work()
                status = DONE
            except DocgenError as exc:
                job["error"], status = exc, FAILED
            except Exception as exc:
                log.exception("job %s failed", guid)
                job["error"], status = exc, FAILED
            job["time"] = time.time()
            job["status"] = status

        self.pool.submit(run)
        return guid

    def get(self, kind, guid):
        with self.lock:
            job = self.items.get(guid)
        return job if job and job["kind"] == kind else None

    def delete(self, kind, guid):
        with self.lock:
            if guid in self.items and self.items[guid]["kind"] == kind:
                del self.items[guid]
                return True
        return False


def error_body(exc):
    return {"Message": str(exc), "Type": type(exc).__name__}


def encoded(value):
    if isinstance(value, bytes):
        return base64.b64encode(value).decode()
    if isinstance(value, list):
        return [encoded(v) for v in value]
    return value


def xml_to_dict(el):
    """Read an XML request. Lists are elements such as <Datasources> with one child per item."""
    children = [c for c in el if isinstance(c.tag, str)]
    if not children:
        nil = el.get("{http://www.w3.org/2001/XMLSchema-instance}nil")
        return None if nil == "true" else [] if etree.QName(el).localname in LISTS else el.text
    if etree.QName(el).localname in LISTS:
        return [xml_to_dict(c) for c in children]
    return {etree.QName(c).localname: xml_to_dict(c) for c in children}


def dict_to_xml(name, value, parent=None):
    el = etree.Element(name) if parent is None else etree.SubElement(parent, name)
    if isinstance(value, dict):
        for k, v in value.items():
            if v is not None:
                dict_to_xml(k, v, el)
    elif isinstance(value, list):
        for v in value:
            dict_to_xml({"Errors": "Issue", "Pages": "Page", "ImportInfo": "ImportMetrics"}.get(name, "string"), v, el)
    else:
        el.text = str(value).lower() if isinstance(value, bool) else str(value)
    return el


class Handler(BaseHTTPRequestHandler):
    server_version = "docgen/" + VERSION
    sys_version = ""
    protocol_version = "HTTP/1.1"

    def log_message(self, form, *args):
        log.info("%s %s", self.address_string(), form % args)

    def _send(self, status, body=None, name="Document", raw=None, mime=None):
        if raw is not None:
            data = raw
        elif body is None:
            data = b""
        elif "xml" in (self.headers.get("Accept") or "") and "json" not in (self.headers.get("Accept") or ""):
            data, mime = etree.tostring(dict_to_xml(name, body), xml_declaration=True, encoding="UTF-8"), "application/xml"
        else:
            data, mime = json.dumps(body).encode(), "application/json"
        self.send_response(status)
        if mime:
            self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _error(self, status, exc):
        self._send(status, error_body(exc), "ServiceError")

    def _route(self):
        return ROUTE.match(self.path.split("?")[0])

    def do_GET(self):
        path = self.path.split("?")[0].rstrip("/")
        if path == "/v2/version":
            return self._send(200, {"ServiceVersion": VERSION, "EngineVersion": VERSION, "ServerApiVersion": "2.0.0.1",
                                    "ApiVersion": "2.0.0.1"}, "Version")
        m = self._route()
        if not m or not m.group(2):
            return self._error(404, DocgenError("no such address"))
        kind, guid, extra = m.groups()
        job = self.server.jobs.get(kind, guid)
        if job is None:
            return self._error(404, DocgenError(f"there is no {kind} {guid}"))
        if job["status"] == FAILED:
            return self._error(500, job["error"])
        if extra == "status" or job["status"] != DONE:
            return self._send(job["status"])
        result = job["result"]
        if extra == "file" and kind == "document":
            if result["Data"] is None:
                return self._error(404, DocgenError("this document is one file per page; read Pages instead"))
            return self._send(200, raw=result["Data"], mime=MIME.get(job["format"], "application/octet-stream"))
        body = {"Guid": guid, **result}
        if extra == "meta":
            body.pop("Data", None)
            body.pop("Pages", None)
            body["Uri"] = f"/v2/document/{guid}/file"
        self._send(200, {k: encoded(v) for k, v in body.items()}, KINDS[kind])

    def do_DELETE(self):
        m = self._route()
        if m and m.group(2) and not m.group(3) and self.server.jobs.delete(m.group(1), m.group(2)):
            return self._send(200)
        self._error(404, DocgenError("no such document"))

    def do_POST(self):
        m = self._route()
        length = self.headers.get("Content-Length") or ""
        if not m or m.group(2) or not length.isdigit() or int(length) > self.server.max_body:
            self.close_connection = True  # the body was not read
            if not m or m.group(2):
                return self._error(404, DocgenError("no such address"))
            return self._error(413 if length.isdigit() else 411, DocgenError("the request is too large or has no length"))
        body = self.rfile.read(int(length))
        kind, server = m.group(1), self.server
        try:
            if "xml" in (self.headers.get("Content-Type") or ""):
                request = xml_to_dict(etree.fromstring(body, parser()))
            else:
                request = json.loads(body)
            if not isinstance(request, dict):
                raise DocgenError("the request must be a Template object")
        except (ValueError, etree.XMLSyntaxError, DocgenError) as exc:
            return self._error(500, DocgenError(f"the request can't be read: {exc}"))

        def work():
            if kind == "document":
                return generate(request, server.loader, server.allow_sql)
            template = template_bytes(request, server.loader)
            if kind == "metrics":
                return {**metrics(template), "Tag": request.get("Tag")}
            return {"Tag": request.get("Tag"), "Xml": tag_tree(template)}

        try:
            guid = server.jobs.start(kind, request, work)
        except DocgenError as exc:
            return self._error(500, exc)
        self._send(202, {"Guid": guid, "Tag": request.get("Tag")}, KINDS[kind])


def make_server(host="127.0.0.1", port=8080, files=None, allow_sql=False, max_body=100 * 1024 * 1024):
    server = ThreadingHTTPServer((host, port), Handler)
    server.jobs, server.loader = Jobs(), folder_loader(files)
    server.allow_sql, server.max_body = allow_sql, max_body
    return server
