"""Run a request that has the shape of Windward's v2 API 'Template' object."""
import base64
import binascii
from datetime import datetime

from .convert import convert
from .datasources import make_source
from .engine import Engine
from .errors import DocgenError
from .formats import to_date, to_number


def _bytes(text, what):
    try:
        return base64.b64decode(text, validate=False)
    except (binascii.Error, ValueError, TypeError) as exc:
        raise DocgenError(f"{what} is not base64") from exc


def template_bytes(request, loader):
    if request.get("Data"):
        return _bytes(request["Data"], "the template")
    where = request.get("ConnectionString") or request.get("Uri")
    if not where:
        raise DocgenError("the request has no template (Data, ConnectionString or Uri)")
    return loader(_location(where))


def _location(connection_string):
    """Windward writes file locations as a path or as 'Url=path;...'."""
    for part in connection_string.split(";"):
        key, sep, value = part.partition("=")
        if sep and key.strip().lower() in ("url", "file", "uri", "path"):
            return value.strip()
    return connection_string


def parameter_value(parameter):
    wrapped = parameter.get("WrappedValue")
    if not isinstance(wrapped, dict):
        value = parameter.get("Value")
        return value.get("Value") if isinstance(value, dict) else value
    raw, kind = wrapped.get("RawValue"), (wrapped.get("ParamType") or "string").lower()
    if raw is None or kind == "null":
        return None
    if kind in ("integer", "int", "int32", "int64", "long", "float", "double", "decimal", "number"):
        number = to_number(raw)
        if number is None:
            raise DocgenError(f"parameter '{parameter.get('Name')}' is not a number: {raw}")
        return number
    if kind in ("bool", "boolean"):
        return str(raw).lower() == "true"
    if "date" in kind:
        value = raw if isinstance(raw, datetime) else to_date(raw)
        if value is None:
            raise DocgenError(f"parameter '{parameter.get('Name')}' is not a date: {raw}")
        return value
    return raw


def generate(request, loader, allow_sql=True):
    """Return a dict with the fields of the API's Document object, holding raw bytes."""
    sources, datasets = {}, {}
    for item in request.get("Datasources") or []:
        kind, name, data = (item.get("Type") or "").lower(), item.get("Name") or "", None
        if kind in ("xml", "xml2", "json"):
            if item.get("Data"):
                data = _bytes(item["Data"], f"data source '{name}'")
            else:
                data = loader(_location(item.get("ConnectionString") or ""))
        elif kind == "sql" and not allow_sql:
            raise DocgenError("SQL data sources are turned off on this server (start it with --allow-sql)")
        sources[name] = make_source(kind, data, item.get("ClassName"), item.get("ConnectionString"))
        for dataset in item.get("Datasets") or []:
            datasets[dataset.get("Name")] = (name, dataset.get("Query") or "")
    parameters = {p.get("Name"): parameter_value(p) for p in request.get("Parameters") or []}
    engine = Engine(sources, parameters, datasets, loader)
    result = engine.render(template_bytes(request, loader))
    data, pages, count = convert(result.data, request.get("OutputFormat"))
    track = int(request.get("TrackErrors") or 0)
    return {"Data": data, "Pages": pages, "NumberOfPages": count or 0, "Tag": request.get("Tag"),
            "ImportInfo": result.imports if request.get("TrackImports") else [],
            "Errors": [i.to_dict() for i in result.issues] if track else []}


