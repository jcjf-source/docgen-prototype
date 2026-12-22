"""Number and date formatting with the Excel-style patterns stored in format='...'."""
import re
from datetime import date, datetime, time, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August",
          "September", "October", "November", "December"]
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
COLORS = {"red": "FF0000", "blue": "0000FF", "green": "008000", "black": "000000",
          "white": "FFFFFF", "yellow": "FFFF00", "magenta": "FF00FF", "cyan": "00FFFF"}


def to_number(value):
    """Return an int or float, or None when the value isn't numeric."""
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, str):
        text = value.strip()
        negative = text.startswith("(") and text.endswith(")")
        text = text.strip("()").replace(",", "").replace("$", "")
        percent = text.endswith("%")
        text = text.rstrip("%")
        if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", text):
            return None
        number = float(text)
        if number.is_integer() and abs(number) < 1e15 and "e" not in text.lower():
            number = int(number)
        if percent:
            number /= 100
        return -number if negative else number
    return None


def to_date(value):
    """Return a datetime, or None when the value isn't a date."""
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return datetime(1899, 12, 30) + timedelta(days=value)
        except OverflowError:
            return None
    if isinstance(value, str):
        text = value.strip()
        try:
            return datetime.fromisoformat(text)
        except ValueError:
            pass
        for pattern in ("%m/%d/%Y", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M",
                        "%m/%d/%y", "%B %d, %Y", "%b %d, %Y", "%d %B %Y", "%d %b %Y"):
            try:
                return datetime.strptime(text, pattern)
            except ValueError:
                continue
    return None


def to_text(value):
    """Default text for a value that has no format."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, float):
        text = format(value, ".15g")
        return format(Decimal(text), "f") if "e" in text else text
    if isinstance(value, datetime):
        if value.time() == time(0):
            return f"{value.month}/{value.day}/{value.year}"
        return format_date(value, "m/d/yyyy h:mm AM/PM")
    if isinstance(value, bytes):
        return value.decode("utf-8", "replace")
    if isinstance(value, list):
        return to_text(value[0]) if value else ""
    return str(value)


def parse_format(spec):
    """Read 'category:currency;format:$#,##0_)~[Red]($#,##0);' into a dict.

    Sections of the pattern are separated by '~' there, because ';' separates the settings.
    """
    out = {}
    for piece in (spec or "").split(";"):
        key, sep, value = piece.partition(":")
        if sep and key.strip() not in out:
            out[key.strip()] = value
    if "format" in out:
        out["format"] = out["format"].replace("~", ";")
    return out


def _split_sections(pattern):
    sections, cur, i, quoted = [], "", 0, False
    while i < len(pattern):
        c = pattern[i]
        if c == "\\" and i + 1 < len(pattern):
            cur += pattern[i:i + 2]
            i += 2
            continue
        if c == '"':
            quoted = not quoted
        if c == ";" and not quoted:
            sections.append(cur)
            cur = ""
        else:
            cur += c
        i += 1
    return sections + [cur]


def _tokens(section):
    """Split one section into ('lit', text), ('digit', c), ('pct', '%') and so on."""
    i = 0
    while i < len(section):
        c = section[i]
        if c == "\\" and i + 1 < len(section):
            yield "lit", section[i + 1]
            i += 2
        elif c == '"':
            end = section.find('"', i + 1)
            end = len(section) if end < 0 else end
            yield "lit", section[i + 1:end]
            i = end + 1
        elif c == "_":  # a space as wide as the next character: only aligns columns in Excel
            i += 2
        elif c == "*":
            i += 2
        elif c in "0#?":
            yield "digit", c
            i += 1
        elif c == ".":
            yield "point", c
            i += 1
        elif c == ",":
            yield "comma", c
            i += 1
        elif c == "%":
            yield "pct", c
            i += 1
        elif c == "@":
            yield "text", c
            i += 1
        else:
            yield "lit", c
            i += 1


def format_number(value, pattern):
    """Return (text, colour or None)."""
    if not pattern or pattern.strip().lower() == "general":
        return to_text(value), None
    try:
        number = Decimal(repr(value)) if isinstance(value, float) else Decimal(str(value))
    except InvalidOperation:
        return to_text(value), None
    sections = _split_sections(pattern)
    negative = number < 0
    if negative and len(sections) > 1 and sections[1]:
        section, show_minus = sections[1], False
    elif number == 0 and len(sections) > 2:
        section, show_minus = sections[2], False
    else:
        section, show_minus = sections[0], negative
    number = abs(number)

    color = None
    for name in re.findall(r"\[([^\]]*)\]", section):
        color = COLORS.get(name.lower(), color)
    section = re.sub(r"\[\$([^\]-]*)[^\]]*\]", lambda m: "".join("\\" + c for c in m.group(1)), section)
    section = re.sub(r"\[[^\]]*\]", "", section)

    tokens = list(_tokens(section))
    digits = [i for i, (kind, _) in enumerate(tokens) if kind == "digit"]
    if not digits:
        text = "".join(to_text(value) if k == "text" else t for k, t in tokens)
        return text, color
    first, last = digits[0], digits[-1]
    point = next((i for i, (k, _) in enumerate(tokens) if k == "point"), None)
    int_spec = [t for i, (k, t) in enumerate(tokens) if k == "digit" and (point is None or i < point)]
    dec_spec = [t for i, (k, t) in enumerate(tokens) if k == "digit" and point is not None and i > point]
    grouping = scale = 0
    for i, (kind, _) in enumerate(tokens):
        if kind == "comma":
            if i > last:
                scale += 1
            elif i > first and (point is None or i < point):
                grouping = 1
        elif kind == "pct":
            number *= 100
    number /= Decimal(1000) ** scale
    number = number.quantize(Decimal(1).scaleb(-len(dec_spec)), rounding=ROUND_HALF_UP)
    if number == 0:
        show_minus = False

    whole, _, frac = format(number, "f").partition(".")
    whole = whole.lstrip("0").rjust(int_spec.count("0"), "0")
    if grouping:
        whole = re.sub(r"(?<=\d)(?=(\d{3})+$)", ",", whole)
    while frac and dec_spec[len(frac) - 1] == "#" and frac[-1] == "0":
        frac = frac[:-1]
    body = whole + ("." + frac if frac else "")

    out, done = [], False
    for i, (kind, text) in enumerate(tokens):
        if kind in ("digit", "point"):
            if not done:
                out.append(body)
                done = True
        elif kind == "comma":
            continue
        elif kind == "lit" and first < i < last:
            continue  # literals inside the digits, such as phone masks, aren't supported
        else:
            out.append(text)
    text = "".join(out).rstrip()
    return ("-" + text if show_minus else text), color


def format_date(value, pattern):
    if not pattern:
        return to_text(value)
    pattern = _split_sections(pattern)[0]
    pattern = re.sub(r"\[[^\]]*\]", "", pattern)
    parts = re.findall(r"\\.|\"[^\"]*\"|AM/PM|am/pm|A/P|tt|y+|Y+|M+|m+|d+|D+|h+|H+|s+|S+|.", pattern)
    has_capital_month = any(p[0] == "M" for p in parts)
    twelve_hour = any(p in ("AM/PM", "am/pm", "A/P", "tt") for p in parts)

    def is_minutes(index):
        if parts[index][0] != "m":
            return False
        if has_capital_month:
            return True
        before = next((p[0] for p in reversed(parts[:index]) if p[0] in "yYmMdDhHsS"), "")
        after = next((p[0] for p in parts[index + 1:] if p[0] in "yYmMdDhHsS"), "")
        return before in ("h", "H") or after in ("s", "S")

    out = []
    for i, p in enumerate(parts):
        c, n = p[0], len(p)
        if p in ("AM/PM", "am/pm", "tt"):
            mark = "AM" if value.hour < 12 else "PM"
            out.append(mark.lower() if p == "am/pm" else mark)
        elif p == "A/P":
            out.append("A" if value.hour < 12 else "P")
        elif c == "\\":
            out.append(p[1:])
        elif c == '"':
            out.append(p.strip('"'))
        elif c in "yY":
            out.append(f"{value.year % 100:02d}" if n <= 2 else f"{value.year:04d}")
        elif c in "mM":
            if is_minutes(i):
                out.append(f"{value.minute:0{min(n, 2)}d}")
            elif n == 5:
                out.append(MONTHS[value.month - 1][0])
            elif n >= 3:
                name = MONTHS[value.month - 1]
                out.append(name[:3] if n == 3 else name)
            else:
                out.append(f"{value.month:0{n}d}")
        elif c in "dD":
            name = DAYS[value.weekday()]
            out.append(f"{value.day:0{n}d}" if n <= 2 else name[:3] if n == 3 else name)
        elif c in "hH":
            hour = value.hour
            if twelve_hour and c == "h":
                hour = hour % 12 or 12
            out.append(f"{hour:0{min(n, 2)}d}")
        elif c in "sS":
            out.append(f"{value.second:0{min(n, 2)}d}")
        elif c == "@":
            continue
        else:
            out.append(p)
    return "".join(out).strip()
