import base64
import io
import json
import shutil
import threading
import time
import urllib.error
import urllib.request

import docx
import pytest
from helpers import template

from docgen.server import make_server

XML = b"<a><b>hello</b></a>"


@pytest.fixture
def api():
    server = make_server(port=0)
    threading.Thread(target=server.serve_forever, daemon=True).start()

    def call(method, path, body=None, **headers):
        if isinstance(body, dict):
            body = json.dumps(body).encode()
        request = urllib.request.Request(f"http://127.0.0.1:{server.server_port}{path}", body,
                                         {"Content-Type": "application/json", **headers}, method=method)
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}), NoRedirect)
        try:
            with opener.open(request) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    yield call
    server.shutdown()
    server.server_close()


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, *args):
        return None


def request(**extra):
    t = template(["<wr:out select='/a/b' datasource='D'/>", " ", "<wr:out select='=${n}+1'/>"])
    return {"Data": base64.b64encode(t).decode(), "OutputFormat": "docx", "Tag": "mine",
            "Datasources": [{"Name": "D", "Type": "xml", "Data": base64.b64encode(XML).decode()}],
            "Parameters": [{"Name": "n", "WrappedValue": {"ParamType": "integer", "RawValue": "4"}}], **extra}


def wait(api, kind, guid):
    for _ in range(600):
        status, _ = api("GET", f"/v2/{kind}/{guid}/status")
        if status in (302, 500):
            return status
        time.sleep(.05)


def test_document_life_cycle(api):
    status, body = api("POST", "/v2/document", request())
    guid = json.loads(body)["Guid"]
    assert status == 202 and wait(api, "document", guid) == 302
    status, body = api("GET", f"/v2/document/{guid}")
    doc = json.loads(body)
    assert status == 200 and doc["Tag"] == "mine"
    data = base64.b64decode(doc["Data"])
    assert docx.Document(io.BytesIO(data)).paragraphs[0].text == "hello 5"
    assert api("GET", f"/v2/document/{guid}/file") == (200, data)
    assert "Data" not in json.loads(api("GET", f"/v2/document/{guid}/meta")[1])
    assert api("DELETE", f"/v2/document/{guid}")[0] == 200
    assert api("GET", f"/v2/document/{guid}")[0] == 404


@pytest.mark.skipif(not shutil.which("soffice"), reason="needs LibreOffice")
def test_pdf(api):
    guid = json.loads(api("POST", "/v2/document", request(OutputFormat="pdf"))[1])["Guid"]
    assert wait(api, "document", guid) == 302
    assert api("GET", f"/v2/document/{guid}/file")[1].startswith(b"%PDF")


def test_metrics_and_tag_tree(api):
    guid = json.loads(api("POST", "/v2/metrics", request())[1])["Guid"]
    assert wait(api, "metrics", guid) == 302
    body = json.loads(api("GET", f"/v2/metrics/{guid}")[1])
    assert body["Datasources"] == ["D"] and body["Vars"] == ["n"]
    guid = json.loads(api("POST", "/v2/tagtree", request())[1])["Guid"]
    assert wait(api, "tagtree", guid) == 302
    assert b"/a/b" in base64.b64decode(json.loads(api("GET", f"/v2/tagtree/{guid}")[1])["Xml"])


def test_xml_requests(api):
    r = request()
    body = (f"<Template><Data>{r['Data']}</Data><OutputFormat>docx</OutputFormat><Datasources><Datasource><Name>D</Name>"
            f"<Type>xml</Type><Data>{r['Datasources'][0]['Data']}</Data></Datasource></Datasources><Parameters><Parameter>"
            f"<Name>n</Name><Value>4</Value></Parameter></Parameters></Template>").encode()
    status, answer = api("POST", "/v2/document", body, **{"Content-Type": "application/xml", "Accept": "application/xml"})
    guid = answer.decode().split("<Guid>")[1].split("<")[0]
    assert status == 202 and wait(api, "document", guid) == 302


@pytest.mark.parametrize("change, message", [
    ({"Data": None, "Uri": "/etc/passwd"}, "turned off"), ({"Data": None}, "no template"),
    ({"Datasources": [{"Name": "D", "Type": "sql", "ConnectionString": "x"}]}, "turned off"),
    ({"Datasources": [{"Name": "D", "Type": "odata"}]}, "not supported"), ({"OutputFormat": "xlsx"}, "not supported")])
def test_errors(api, change, message):
    guid = json.loads(api("POST", "/v2/document", request(**change))[1])["Guid"]
    assert wait(api, "document", guid) == 500
    assert message in json.loads(api("GET", f"/v2/document/{guid}")[1])["Message"]


def test_bad_requests(api):
    assert api("POST", "/v2/document", b"{")[0] == 500
    assert api("GET", "/v2/document/nope")[0] == 404
    assert api("GET", "/v2/version")[0] == 200
