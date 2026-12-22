"""Evaluator for the equations in tags, such as =SUM(${Q1}, data("/a/b")) or ${x.Id} = 1."""
import base64
import calendar
import math
import random
import re
import statistics
import urllib.parse
from datetime import date, datetime, timedelta, timezone

from .errors import DocgenError
from .formats import format_date, format_number, to_date, to_number, to_text

TOKEN = re.compile(r"""\s*(?:
    (?P<ref>\$\{[^{}]*\})
  | (?P<path>@(?:\.[\w$-]+|\[[^\]]*\])+)
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<str>"(?:[^"]|"")*"|'(?:[^']|'')*')
  | (?P<name>[A-Za-z_][\w.]*)
  | (?P<op><=|>=|<>|!=|==|&&|\|\||[-+*/^&=<>(),!%{}])
)""", re.X)


class FormulaError(DocgenError):
    pass


def flatten(values):
    for v in values:
        if isinstance(v, (list, tuple)):
            yield from flatten(v)
        else:
            yield v


def first(value):
    while isinstance(value, (list, tuple)):
        value = value[0] if value else None
    return value


def truthy(value):
    value = first(value)
    if value is None:
        return False
    if isinstance(value, str):
        text = value.strip().lower()
        if text in ("", "false", "no"):
            return False
        number = to_number(text)
        return number != 0 if number is not None else True
    return bool(value)


def number(value, what="value"):
    value = first(value)
    if value is None or value == "":
        return 0
    if isinstance(value, datetime):
        return serial(value)
    n = to_number(value)
    if n is None:
        raise FormulaError(f"'{to_text(value)}' is not a number ({what})")
    return n


def serial(d):
    delta = d.replace(tzinfo=None) - datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400


def as_date(value):
    value = first(value)
    d = to_date(value)
    if d is None and to_number(value) is not None:
        d = to_date(to_number(value))
    if d is None:
        raise FormulaError(f"'{to_text(value)}' is not a date")
    return d


def numbers(args):
    """Numeric values among the arguments; blanks and text are skipped, as in Excel."""
    out = []
    for v in flatten(args):
        n = serial(v) if isinstance(v, datetime) else to_number(v)
        if n is not None:
            out.append(n)
    return out


def compare(a, b):
    a, b = first(a), first(b)
    if isinstance(a, datetime) or isinstance(b, datetime):
        da, db = to_date(a), to_date(b)
        if da and db:
            da, db = da.replace(tzinfo=None), db.replace(tzinfo=None)
            return (da > db) - (da < db)
    if isinstance(a, bool) or isinstance(b, bool):
        a, b = truthy(a), truthy(b)
        return (a > b) - (a < b)
    na, nb = to_number(a), to_number(b)
    if na is not None and nb is not None:
        return (na > nb) - (na < nb)
    a, b = to_text(a), to_text(b)
    return (a > b) - (a < b)


# ---- functions ------------------------------------------------------------------------------

ONES = ("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen "
        "fifteen sixteen seventeen eighteen nineteen").split()
TENS = "_ _ twenty thirty forty fifty sixty seventy eighty ninety".split()


def number_to_word(value):
    n = number(value)
    if n < 0:
        return "minus " + number_to_word(-n)
    whole, frac = int(n), to_text(float(n)).partition(".")[2]

    def words(x):
        if x < 20:
            return ONES[x]
        if x < 100:
            return TENS[x // 10] + ("-" + ONES[x % 10] if x % 10 else "")
        if x < 1000:
            return ONES[x // 100] + " hundred" + (" " + words(x % 100) if x % 100 else "")
        for size, name in ((10**12, "trillion"), (10**9, "billion"), (10**6, "million"), (1000, "thousand")):
            if x >= size:
                return words(x // size) + " " + name + (" " + words(x % size) if x % size else "")

    if whole >= 10**15:
        return to_text(value)
    text = words(whole)
    if frac.strip("0"):
        text += " point " + " ".join(ONES[int(c)] for c in frac)
    return text


def _round(x, digits=0):
    from decimal import ROUND_HALF_UP, Decimal
    x, digits = number(x), int(number(digits))
    out = float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))
    return int(out) if digits <= 0 else out


def _add_months(d, months):
    index = d.year * 12 + d.month - 1 + months
    year, month = divmod(index, 12)
    return d.replace(year=year, month=month + 1, day=min(d.day, calendar.monthrange(year, month + 1)[1]))


def _datedif(a, b, unit):
    a, b, unit = as_date(a), as_date(b), to_text(first(unit)).lower()
    months = (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day)
    if unit == "d":
        return (b - a).days
    if unit == "m":
        return months
    if unit == "y":
        return months // 12
    if unit == "ym":
        return months % 12
    if unit == "md":
        return (b - _add_months(a, months)).days
    raise FormulaError(f"DATEDIF unit '{unit}' is not supported")


def _workday(d, days):
    d, days = as_date(d), int(number(days))
    step = 1 if days > 0 else -1
    while days:
        d += timedelta(days=step)
        if d.weekday() < 5:
            days -= step
    return d


def _percentile(values, k, exclusive):
    values = sorted(numbers([values]))
    k = number(k)
    pos = k * (len(values) + 1) - 1 if exclusive else k * (len(values) - 1)
    if not values or pos < 0 or pos > len(values) - 1:
        raise FormulaError("PERCENTILE is out of range")
    low = int(pos)
    high = min(low + 1, len(values) - 1)
    return values[low] + (values[high] - values[low]) * (pos - low)


def _text_fn(fn):
    return lambda *a: fn(*[to_text(first(v)) for v in a])


def _substitute(text, old, new, instance=None):
    text, old, new = (to_text(first(v)) for v in (text, old, new))
    if instance is None:
        return text.replace(old, new) if old else text
    parts, n = text.split(old), int(number(instance))
    if n < 1 or n >= len(parts):
        return text
    return old.join(parts[:n]) + new + old.join(parts[n:])


def _replace(text, pattern, new, ignore_case=False):
    flags = re.I if truthy(ignore_case) else 0
    new = to_text(first(new))
    return re.sub(re.escape(to_text(first(pattern))), lambda m: new, to_text(first(text)), flags=flags)


def _text(value, pattern=None):
    value, pattern = first(value), to_text(first(pattern))
    n = to_number(value)
    if n is not None and not isinstance(value, datetime) and re.search(r"[0#]", pattern):
        return format_number(n, pattern)[0]
    d = to_date(value)
    if d is not None and re.search(r"[ymdhsYMDHS]", pattern):
        return format_date(d, pattern)
    return format_number(n, pattern)[0] if n is not None else to_text(value)


def _distinct(values):
    seen, out = set(), []
    for v in flatten([values]):
        key = to_text(v)
        if key not in seen:
            seen.add(key)
            out.append(v)
    return out


def _range_array(start, end, step=1, unit="day"):
    a, b = first(start), first(end)
    if to_number(a) is not None and to_number(b) is not None:
        a, b, s = number(a), number(b), number(step)
        if s == 0:
            raise FormulaError("RANGEARRAY step can't be 0")
        count = int((b - a) / s) + 1
        if count > 100000:
            raise FormulaError("RANGEARRAY is too long")
        return [a + i * s for i in range(max(count, 0))]
    a, b, s, unit = as_date(a), as_date(b), int(number(step)), to_text(first(unit)).lower().rstrip("s")
    if s <= 0:
        raise FormulaError("RANGEARRAY step must be positive for dates")
    out, i = [], 0
    while len(out) < 100000:
        offset = i * s
        d = (_add_months(a, offset) if unit == "month" else _add_months(a, 12 * offset) if unit == "year"
             else a + timedelta(days=offset * (7 if unit == "week" else 1)))
        if d > b:
            break
        out.append(d)
        i += 1
    return out


def _stat(fn, minimum):
    def run(*args):
        values = numbers(args)
        if len(values) < minimum:
            raise FormulaError("not enough numbers for this function")
        return fn(values)
    return run


def _sumproduct(*ranges):
    return sum(math.prod(row) for row in zip(*[[number(v) for v in flatten([r])] for r in ranges]))


def _regex_extract(text, pattern):
    m = re.search(pattern, text)
    return (m.group(1) if m.groups() else m.group(0)) if m else ""


def _utcnow():
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _date(y, m, d, h=0, mi=0, s=0):
    base = _add_months(datetime(int(number(y)), 1, 1), int(number(m)) - 1)
    return base + timedelta(days=int(number(d)) - 1, hours=number(h), minutes=number(mi), seconds=number(s))


def _parity(n, odd):
    n = number(n)
    up = math.ceil(abs(n))
    if up % 2 != odd:
        up += 1
    return int(math.copysign(up, n)) if up else 0


def _multiple(rounder):
    def run(x, significance=1):
        s = number(significance)
        return rounder(number(x) / s) * s if s else 0
    return run


FUNCTIONS = {
    # math
    "ABS": lambda x: abs(number(x)), "CEILING": _multiple(math.ceil), "FLOOR": _multiple(math.floor),
    "EVEN": lambda x: _parity(x, 0), "ODD": lambda x: _parity(x, 1),
    "ISEVEN": lambda x: int(number(x)) % 2 == 0, "ISODD": lambda x: int(number(x)) % 2 == 1,
    "FACT": lambda x: math.factorial(min(int(number(x)), 170)), "PI": lambda: math.pi,
    "POWER": lambda a, b: number(a) ** number(b), "SQRT": lambda x: math.sqrt(number(x)),
    "QUOTIENT": lambda a, b: int(number(a) / number(b)), "ROUND": _round, "INT": lambda x: math.floor(number(x)),
    "MOD": lambda a, b: number(a) % number(b), "DEGREES": lambda x: math.degrees(number(x)),
    "SEC": lambda x: 1 / math.cos(number(x)), "RAND": random.random,
    "RANDBETWEEN": lambda a, b: random.randint(int(number(a)), int(number(b))),
    "DECIMAL": lambda t, r: int(to_text(first(t)), int(number(r))),
    "SUM": lambda *a: sum(numbers(a)), "SUMPRODUCT": _sumproduct,
    "PRODUCT": lambda *a: math.prod(numbers(a)) if numbers(a) else 0,
    # statistics
    "AVERAGE": _stat(lambda v: sum(v) / len(v), 1), "COUNT": lambda *a: len([v for v in flatten(a) if v is not None]),
    "MAX": lambda *a: max(numbers(a), default=0), "MIN": lambda *a: min(numbers(a), default=0),
    "MEDIAN": _stat(statistics.median, 1), "STDEV": _stat(statistics.stdev, 2),
    "STDEVS": _stat(statistics.stdev, 2), "STDEVA": _stat(statistics.stdev, 2),
    "STDEVP": _stat(statistics.pstdev, 1), "STDEVPA": _stat(statistics.pstdev, 1),
    "AVEDEV": _stat(lambda v: sum(abs(x - sum(v) / len(v)) for x in v) / len(v), 1),
    "STANDARDIZE": lambda x, m, s: (number(x) - number(m)) / number(s),
    "PERCENTILE.INC": lambda *a: _percentile(list(a[:-1]), a[-1], False),
    "PERCENTILE.EXC": lambda *a: _percentile(list(a[:-1]), a[-1], True),
    # dates
    "TODAY": lambda: datetime.combine(date.today(), datetime.min.time()), "NOW": datetime.now, "UTCNOW": _utcnow,
    "DATE": _date, "DATETIME": _date,
    "DATEVALUE": lambda *a: _date(*a) if len(a) == 3 else as_date(a[0]),
    "DAY": lambda d: as_date(d).day, "MONTH": lambda d: as_date(d).month, "YEAR": lambda d: as_date(d).year,
    "HOUR": lambda d: as_date(d).hour, "MINUTE": lambda d: as_date(d).minute, "SECOND": lambda d: as_date(d).second,
    "DAYS": lambda a, b: (as_date(a) - as_date(b)).days, "DATEDIF": _datedif,
    "WEEKDAY": lambda d: as_date(d).isoweekday() % 7 + 1, "WORKDAY": _workday,
    "WEEKNUM": lambda d: (as_date(d).timetuple().tm_yday + datetime(as_date(d).year, 1, 1).isoweekday() % 7 - 1) // 7 + 1,
    # text
    "CONCATENATE": lambda *a: "".join(to_text(v) for v in flatten(a)), "CHAR": lambda n: chr(int(number(n))),
    "CONTAINS": _text_fn(lambda a, b: b in a), "STARTSWITH": _text_fn(str.startswith), "ENDSWITH": _text_fn(str.endswith),
    "INDEXOF": _text_fn(str.find), "LASTINDEXOF": _text_fn(str.rfind),
    "LEFT": lambda t, n=1: to_text(first(t))[:max(int(number(n)), 0)],
    "RIGHT": lambda t, n=1: to_text(first(t))[-int(number(n)):] if number(n) > 0 else "",
    "MID": lambda t, s, n: to_text(first(t))[int(number(s)) - 1:int(number(s)) - 1 + int(number(n))],
    "SUBSTRING": lambda t, s, e: to_text(first(t))[int(number(s)):int(number(e))],
    "LEN": _text_fn(len), "LOWER": _text_fn(str.lower), "UPPER": _text_fn(str.upper), "TRIM": _text_fn(lambda t: " ".join(t.split())),
    "PROPER": _text_fn(lambda t: re.sub(r"[A-Za-z]+", lambda m: m.group(0).capitalize(), t)),
    "SUBSTITUTE": _substitute, "REPLACE": _replace,
    "SEARCH": lambda f, t, n=1: to_text(first(t)).lower().find(to_text(first(f)).lower(), int(number(n)) - 1) + 1,
    "SPLIT": lambda t, s, trim=False: [p.strip() if truthy(trim) else p for p in to_text(first(t)).split(to_text(first(s)))],
    "TEXT": _text, "VALUE": number, "NUMBERTOWORD": lambda v, locale=None: number_to_word(v),
    "NUMBERVALUE": lambda t, d=".", g=",": number(to_text(first(t)).replace(to_text(g), "").replace(to_text(d), ".")),
    "REGEXMATCH": _text_fn(lambda t, p: bool(re.search(p, t))), "REGEXEXTRACT": _text_fn(_regex_extract),
    "REGEXREPLACE": _text_fn(lambda t, p, r: re.sub(p, r, t)),
    "URLENCODE": _text_fn(lambda t: urllib.parse.quote(t, safe="")), "URLDECODE": _text_fn(urllib.parse.unquote),
    "BASE64DECODE": lambda t: base64.b64decode(to_text(first(t))),
    # logic and arrays
    "NOT": lambda v: not truthy(v), "AND": lambda *a: all(truthy(v) for v in a), "OR": lambda *a: any(truthy(v) for v in a),
    "TRUE": lambda: True, "FALSE": lambda: False, "NULL": lambda: None,
    "ISNUMBER": lambda v: to_number(first(v)) is not None, "ISBLANK": lambda v: first(v) in (None, ""),
    "DISTINCT": _distinct, "RANGE": lambda *a: list(flatten(a)), "RANGEARRAY": _range_array,
}


class Formula:
    """Parses and evaluates one expression.

    resolve(ref) returns the list of values for a ${ref}; data(select) runs a query;
    path(text) resolves '@.name' inside a JsonPath filter; totals backs ADDTOTAL/GETTOTAL.
    """

    def __init__(self, text, resolve=None, data=None, path=None, totals=None):
        self.text = text
        self.resolve, self.data, self.path = resolve, data, path
        self.totals = {} if totals is None else totals
        self.tokens = []
        pos = 0
        while pos < len(text.rstrip()):
            m = TOKEN.match(text, pos)
            if not m:
                raise FormulaError(f"can't read '{text[pos:pos + 20]}' in equation: {text}")
            self.tokens.append((m.lastgroup, m.group(m.lastgroup)))
            pos = m.end()
        self.pos = 0

    def evaluate(self):
        if not self.tokens:
            return None
        node = self._or()
        if self.pos != len(self.tokens):
            raise FormulaError(f"unexpected '{self.tokens[self.pos][1]}' in equation: {self.text}")
        try:
            return self._run(node)
        except FormulaError:
            raise
        except (ValueError, TypeError, ZeroDivisionError, OverflowError, re.error) as exc:
            raise FormulaError(f"{exc} in equation: {self.text}") from exc

    # -- parser: builds nested tuples so IF and IFERROR can skip the branch not taken
    def _peek(self, *ops):
        if self.pos < len(self.tokens):
            kind, text = self.tokens[self.pos]
            if kind == "op" and text in ops:
                return text
        return None

    def _take(self, *ops):
        op = self._peek(*ops)
        if op:
            self.pos += 1
        return op

    def _word(self, word):
        """Take 'and' / 'or' written as a word between two conditions."""
        if self.pos < len(self.tokens) and self.tokens[self.pos][0] == "name" and self.tokens[self.pos][1].lower() == word:
            self.pos += 1
            return True
        return False

    def _or(self):
        left = self._and()
        while self._take("||") or self._word("or"):
            left = ("or", left, self._and())
        return left

    def _and(self):
        left = self._cmp()
        while self._take("&&") or self._word("and"):
            left = ("and", left, self._cmp())
        return left

    def _binary(self, below, *ops):
        left = below()
        while op := self._take(*ops):
            left = (op, left, below())
        return left

    def _cmp(self):
        return self._binary(self._concat, "=", "==", "<>", "!=", "<=", ">=", "<", ">")

    def _concat(self):
        return self._binary(self._add, "&")

    def _add(self):
        return self._binary(self._mul, "+", "-")

    def _mul(self):
        return self._binary(self._unary, "*", "/")

    def _unary(self):
        if self._take("-"):
            return ("neg", self._unary())
        if self._take("+"):
            return self._unary()
        if self._take("!"):
            return ("not", self._unary())
        node = self._primary()
        while self._take("%"):
            node = ("pct", node)
        if self._take("^"):
            node = ("^", node, self._unary())
        return node

    def _primary(self):
        if self.pos >= len(self.tokens):
            raise FormulaError(f"equation ends too early: {self.text}")
        kind, text = self.tokens[self.pos]
        self.pos += 1
        if kind == "num":
            n = float(text)
            return ("const", int(n) if n.is_integer() and "." not in text else n)
        if kind == "str":
            return ("const", text[1:-1].replace(text[0] * 2, text[0]))
        if kind == "ref":
            return ("ref", text[2:-1])
        if kind == "path":
            return ("path", text)
        if kind == "name":
            if self._take("("):
                args = []
                while not self._take(")"):
                    args.append(self._or())
                    if not self._take(",") and not self._peek(")"):
                        raise FormulaError(f"missing ')' in equation: {self.text}")
                return ("call", text.upper(), args)
            word = {"true": True, "false": False, "null": None}
            if text.lower() in word:
                return ("const", word[text.lower()])
            raise FormulaError(f"unknown name '{text}' in equation: {self.text}")
        if text == "(":
            node = self._or()
            if not self._take(")"):
                raise FormulaError(f"missing ')' in equation: {self.text}")
            return node
        if text == "{":
            items = []
            while not self._take("}"):
                items.append(self._or())
                if not self._take(",") and not self._peek("}"):
                    raise FormulaError(f"missing '}}' in equation: {self.text}")
            return ("list", items)
        raise FormulaError(f"unexpected '{text}' in equation: {self.text}")

    # -- evaluation
    def _run(self, node):
        op = node[0]
        if op == "const":
            return node[1]
        if op == "ref":
            values = self.resolve(node[1])
            return values if len(values) != 1 else values[0]
        if op == "path":
            return self.path(node[1])
        if op == "list":
            return [self._run(n) for n in node[1]]
        if op == "call":
            return self._call(node[1], node[2])
        if op == "or":
            return truthy(self._run(node[1])) or truthy(self._run(node[2]))
        if op == "and":
            return truthy(self._run(node[1])) and truthy(self._run(node[2]))
        if op == "not":
            return not truthy(self._run(node[1]))
        if op == "neg":
            return -number(self._run(node[1]))
        if op == "pct":
            return number(self._run(node[1])) / 100
        a, b = self._run(node[1]), self._run(node[2])
        if op == "&":
            return to_text(first(a)) + to_text(first(b))
        if op in ("=", "==", "<>", "!=", "<", ">", "<=", ">="):
            c = compare(a, b)
            return {"=": c == 0, "==": c == 0, "<>": c != 0, "!=": c != 0,
                    "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
        fa, fb = first(a), first(b)
        if isinstance(fa, datetime) or isinstance(fb, datetime):
            if op == "-" and isinstance(fa, datetime) and isinstance(fb, datetime):
                return serial(fa) - serial(fb)
            if op == "+" and isinstance(fb, datetime):
                fa, fb = fb, fa
            if op in "+-" and to_number(fb) is not None:
                return fa + timedelta(days=number(fb) if op == "+" else -number(fb))
        x, y = number(a), number(b)
        if op == "/" and y == 0:
            raise FormulaError(f"division by zero in equation: {self.text}")
        return {"+": lambda: x + y, "-": lambda: x - y, "*": lambda: x * y, "/": lambda: x / y, "^": lambda: x ** y}[op]()

    def _call(self, name, args):
        if name == "IF":
            if len(args) < 2:
                raise FormulaError(f"IF needs at least 2 arguments: {self.text}")
            if truthy(self._run(args[0])):
                return self._run(args[1])
            return self._run(args[2]) if len(args) > 2 else False
        if name == "IFERROR":
            try:
                return self._run(args[0])
            except (DocgenError, ValueError, TypeError, ZeroDivisionError):
                return self._run(args[1])
        values = [self._run(a) for a in args]
        if name == "DATA" and self.data:
            return self.data(to_text(first(values[0])))
        if name == "ADDTOTAL":
            key = to_text(first(values[1]))
            self.totals[key] = self.totals.get(key, 0) + number(values[0])
            return ""
        if name == "GETTOTAL":
            return self.totals.get(to_text(first(values[0])), 0)
        fn = FUNCTIONS.get(name)
        if fn is None:
            raise FormulaError(f"function {name} is not supported: {self.text}")
        return fn(*values)
