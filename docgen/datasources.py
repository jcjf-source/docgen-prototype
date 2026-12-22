"""Data sources: XML (XPath), JSON (JsonPath) and SQL."""
import json
import re
import sqlite3
from datetime import datetime

from lxml import etree

from .errors import DocgenError
from .formats import to_number, to_text
from .formula import Formula, truthy

REF = re.compile(r"\$\{([^{}]*)\}")


class Row(dict):
    """A SQL row. Column names are matched without regard to case."""

    def lookup(self, name):
        name = name.strip().strip('"[]`')
        if name in self:
            return self[name]
        lowered = name.lower()
        for key, value in self.items():
            if key.lower() == lowered:
                return value
        raise KeyError(name)


def scalar(item):
    """The plain value of a node, JSON value or row."""
    if isinstance(item, etree._Element):
        return "".join(item.itertext())
    if isinstance(item, Row):
        return next(iter(item.values()), None)
    if isinstance(item, (dict, list)):
        return json.dumps(item, ensure_ascii=False, default=str)
    if isinstance(item, etree._ElementUnicodeResult):
        return str(item)
    return item


def split_order_by(select):
    """Windward lets an XPath or JsonPath end in 'order by a, b desc'."""
    m = re.search(r"\s+order\s+by\s+((?:[^'\"\[\]])+)$", select, re.I)
    if not m:
        return select, []
    keys = []
    for part in m.group(1).split(","):
        words = part.split()
        descending = len(words) > 1 and words[-1].lower().startswith("desc")
        if len(words) > 1 and words[-1].lower() in ("asc", "ascending", "desc", "descending"):
            words = words[:-1]
        keys.append((" ".join(words), descending))
    return select[:m.start()], keys


class Source:
    kind = ""

    def query(self, select, resolve):
        raise NotImplementedError

    def child(self, item, path, resolve):
        """Evaluate path relative to an item returned earlier by query()."""
        raise NotImplementedError

    def _sort(self, items, keys, resolve):
        for path, descending in reversed(keys):
            def key(item, path=path):
                found = self.child(item, path, resolve)
                value = scalar(found[0]) if found else None
                n = to_number(value)
                return (value is not None, n is None, n if n is not None else 0, to_text(value))
            items = sorted(items, key=key, reverse=descending)
        return items


def _inline(select, resolve, quote):
    """Put ${var} values into an XPath or JsonPath, quoted unless already inside quotes."""
    out, pos = [], 0
    for m in REF.finditer(select):
        before = select[:m.start()]
        in_quotes = _open_quote(before)
        values = resolve(m.group(1))
        value = scalar(values[0]) if values else None
        out.append(select[pos:m.start()])
        if in_quotes:
            text = to_text(value)
            if in_quotes in text:
                raise DocgenError(f"the value of ${{{m.group(1)}}} contains a quote and can't be used inside quotes")
            out.append(text)
        else:
            index = before.rstrip().endswith("[") and select[m.end():].lstrip().startswith("]")
            if (index or isinstance(value, (int, float))) and to_number(value) is not None:
                out.append(to_text(to_number(value)))
            else:
                out.append(quote(value))
        pos = m.end()
    return "".join(out) + select[pos:]


def _open_quote(text):
    quote = None
    for c in text:
        if quote:
            if c == quote:
                quote = None
        elif c in "'\"":
            quote = c
    return quote


# ---- XML --------------------------------------------------------------------------------------

def xpath_quote(value):
    text = to_text(value)
    if "'" not in text:
        return f"'{text}'"
    if '"' not in text:
        return f'"{text}"'
    return "concat(" + ", \"'\", ".join(f"'{p}'" for p in text.split("'")) + ")"


class XmlSource(Source):
    kind = "xml"

    def __init__(self, data):
        parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
        try:
            self.root = etree.fromstring(data, parser)
        except etree.XMLSyntaxError as exc:
            raise DocgenError(f"the XML data can't be read: {exc}") from exc
        self.ns = {}
        for el in self.root.iter(etree.Element):
            for prefix, uri in el.nsmap.items():
                # A default namespace has no prefix in XPath, so it is available as 'def'.
                if uri:
                    self.ns.setdefault(prefix or "def", uri)

    def _run(self, node, select, resolve):
        select, order = split_order_by(select.strip())
        select = _inline(select, resolve, xpath_quote)
        try:
            found = node.xpath(select, namespaces=self.ns)
        except etree.XPathError as exc:
            raise DocgenError(f"XPath error in '{select}': {exc}") from exc
        if not isinstance(found, list):
            if isinstance(found, float) and found.is_integer():
                found = int(found)
            return [found]
        return self._sort(found, order, resolve) if order else found

    def query(self, select, resolve):
        return self._run(self.root.getroottree(), select, resolve)

    def child(self, item, path, resolve):
        if not isinstance(item, etree._Element):
            return []
        return self._run(item, path, resolve)


# ---- JSON -------------------------------------------------------------------------------------

class JsonPath:
    """The parts of JsonPath that templates use: names, indexes, slices, *, .. and filters."""

    STEP = re.compile(r"""\.\.(?P<deep>[\w$-]+|\*|(?=\[))|\.(?P<name>[\w$@-]+|\*)|(?P<open>\[)""")

    def __init__(self, text):
        self.text = text.strip()
        self.steps = []
        pos = 1 if self.text[:1] in ("$", "@") else 0
        body = self.text
        if pos == 0 and not body.startswith(("[", ".")):
            body = "." + body
        while pos < len(body):
            m = self.STEP.match(body, pos)
            if not m:
                raise DocgenError(f"JsonPath error in '{text}' near '{body[pos:pos + 20]}'")
            pos = m.end()
            if m.group("deep") is not None:
                self.steps.append(("deep", None))
                if m.group("deep"):
                    self.steps.append(("all", None) if m.group("deep") == "*" else ("names", [m.group("deep")]))
            elif m.group("name"):
                self.steps.append(("all", None) if m.group("name") == "*" else ("names", [m.group("name")]))
            else:
                end = self._close(body, pos)
                self.steps.append(self._bracket(body[pos:end].strip()))
                pos = end + 1

    def _close(self, body, pos):
        depth, quote = 1, None
        for i in range(pos, len(body)):
            c = body[i]
            if quote:
                quote = None if c == quote else quote
            elif c in "'\"":
                quote = c
            elif c == "[":
                depth += 1
            elif c == "]":
                depth -= 1
                if depth == 0:
                    return i
        raise DocgenError(f"JsonPath error in '{self.text}': missing ']'")

    def _bracket(self, inner):
        if inner == "*":
            return ("all", None)
        if inner.startswith("?"):
            inner = inner[1:].strip()
            return ("filter", inner[1:-1] if inner.startswith("(") and inner.endswith(")") else inner)
        if re.fullmatch(r"-?\d*:-?\d*(:-?\d*)?", inner):
            return ("slice", slice(*[int(p) if p else None for p in inner.split(":")]))
        names = re.findall(r"'([^']*)'|\"([^\"]*)\"", inner)
        if names:
            return ("names", [a or b for a, b in names])
        if re.fullmatch(r"-?\d+(\s*,\s*-?\d+)*", inner):
            return ("index", [int(p) for p in inner.split(",")])
        raise DocgenError(f"JsonPath error in '{self.text}': can't read [{inner}]")

    def find(self, root):
        found = [root]
        for kind, arg in self.steps:
            found = [r for item in found for r in self._step(item, kind, arg)]
        return found

    def _step(self, item, kind, arg):
        if kind == "deep":
            yield item
            for child in item.values() if isinstance(item, dict) else item if isinstance(item, list) else ():
                yield from self._step(child, "deep", None)
        elif kind == "all":
            yield from item.values() if isinstance(item, dict) else item if isinstance(item, list) else ()
        elif kind == "names":
            # A name applied to an array reads that name from every element.
            for target in item if isinstance(item, list) else [item]:
                for name in arg:
                    if isinstance(target, dict) and name in target:
                        yield target[name]
        elif isinstance(item, list) and kind == "index":
            for i in arg:
                if -len(item) <= i < len(item):
                    yield item[i]
        elif isinstance(item, list) and kind == "slice":
            yield from item[arg]
        elif kind == "filter":
            children = item if isinstance(item, list) else list(item.values()) if isinstance(item, dict) else []
            for child in children:
                def path(text, child=child):
                    found = JsonPath(text).find(child)
                    return found[0] if len(found) == 1 else (found or None)
                exists = re.fullmatch(r"@[^\s=<>!&|]+", arg)
                if exists:
                    if path(arg) is not None:
                        yield child
                elif truthy(Formula(arg, path=path).evaluate()):
                    yield child


def json_quote(value):
    return "'" + to_text(value).replace("'", "''") + "'"


class JsonSource(Source):
    kind = "json"

    def __init__(self, data):
        try:
            self.root = json.loads(data.decode("utf-8-sig") if isinstance(data, bytes) else data)
        except (ValueError, UnicodeDecodeError) as exc:
            raise DocgenError(f"the JSON data can't be read: {exc}") from exc

    def _run(self, root, select, resolve):
        select, order = split_order_by(select.strip())
        found = JsonPath(_inline(select, resolve, json_quote)).find(root)
        return self._sort(found, order, resolve) if order else found

    def query(self, select, resolve):
        return self._run(self.root, select, resolve)

    def child(self, item, path, resolve):
        return self._run(item, path, resolve)


# ---- SQL --------------------------------------------------------------------------------------

class SqlSource(Source):
    kind = "sql"
    LITERAL = re.compile(r"'((?:[^']|'')*)'|\$\{([^{}]*)\}")

    def __init__(self, connection, placeholder="?"):
        self.connection, self.placeholder = connection, placeholder

    def query(self, select, resolve):
        """Run a select. ${var} values are always bound as parameters, never pasted into the SQL."""
        params = []

        def bind(m):
            if m.group(2) is not None:
                values = [scalar(v) for v in resolve(m.group(2))] or [None]
                params.extend(self._native(v) for v in values)
                return ", ".join([self.placeholder] * len(values))
            if "${" not in m.group(1):
                return literal(m.group(0))
            text = m.group(1).replace("''", "'")
            params.append(REF.sub(lambda r: to_text(scalar((resolve(r.group(1)) or [None])[0])), text))
            return self.placeholder

        def literal(text):
            return text.replace("%", "%%") if self.placeholder == "%s" else text

        sql, pos = "", 0
        for m in self.LITERAL.finditer(select):
            sql += literal(select[pos:m.start()]) + bind(m)
            pos = m.end()
        sql += literal(select[pos:])
        cursor = self.connection.cursor()
        try:
            cursor.execute(sql, params)
            if cursor.description is None:
                raise DocgenError(f"this SQL returns no rows: {select}")
            names = [d[0] for d in cursor.description]
            return [Row(zip(names, values)) for values in cursor.fetchall()]
        except DocgenError:
            raise
        except Exception as exc:  # each driver has its own exception classes
            raise DocgenError(f"SQL error in '{select}': {exc}") from exc
        finally:
            cursor.close()

    @staticmethod
    def _native(value):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value

    def child(self, item, path, resolve):
        if not isinstance(item, Row):
            return []
        try:
            value = item.lookup(path)
        except KeyError:
            raise DocgenError(f"the query has no column named '{path}'") from None
        return [] if value is None else [value]


def parse_connection_string(text):
    out = {}
    for part in (text or "").split(";"):
        key, sep, value = part.partition("=")
        if sep:
            out[re.sub(r"\s+", "", key).lower()] = value.strip()
    return out


def _sql_source(class_name, connection_string):
    name = (class_name or "").lower()
    c = parse_connection_string(connection_string)
    server = c.get("server") or c.get("datasource") or c.get("host") or ""
    database = c.get("database") or c.get("initialcatalog") or ""
    user = c.get("userid") or c.get("uid") or c.get("username") or c.get("user")
    password = c.get("password") or c.get("pwd")
    try:
        if "sqlite" in name:
            path = c.get("datasource") or c.get("uri") or connection_string
            return SqlSource(sqlite3.connect(f"file:{path}?mode=ro", uri=True, check_same_thread=False))
        if "sqlclient" in name or "sqlserver" in name or not name:
            import pyodbc
            auth = f"UID={user};PWD={{{(password or '').replace('}', '}}')}}}" if user else "Trusted_Connection=yes"
            trust = c.get("trustservercertificate", "no").lower() in ("true", "yes")
            return SqlSource(pyodbc.connect(
                f"DRIVER={{ODBC Driver 18 for SQL Server}};SERVER={server};DATABASE={database};{auth};"
                f"TrustServerCertificate={'yes' if trust else 'no'}", readonly=True, timeout=30))
        if "npgsql" in name or "postgres" in name:
            import psycopg
            return SqlSource(psycopg.connect(host=server, dbname=database, user=user, password=password,
                                             port=c.get("port", 5432), autocommit=True), "%s")
        if "mysql" in name:
            import pymysql
            return SqlSource(pymysql.connect(host=server, database=database, user=user, password=password or "",
                                             port=int(c.get("port", 3306))), "%s")
    except ImportError as exc:
        raise DocgenError(f"the database driver '{exc.name}' is not installed (see README, 'SQL')") from exc
    except DocgenError:
        raise
    except Exception as exc:
        raise DocgenError(f"can't connect to the database: {exc}") from exc
    raise DocgenError(f"SQL provider '{class_name}' is not supported")


def make_source(kind, data=None, class_name=None, connection_string=None):
    """Build a data source from the Type names the Windward API uses."""
    kind = (kind or "").lower()
    if kind in ("xml", "xml2"):
        return XmlSource(data)
    if kind == "json":
        return JsonSource(data)
    if kind == "sql":
        return _sql_source(class_name, connection_string)
    raise DocgenError(f"data source type '{kind}' is not supported yet (xml, json and sql are)")
