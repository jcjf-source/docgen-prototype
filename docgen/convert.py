"""Turn the finished .docx into other formats with LibreOffice."""
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from .errors import DocgenError

FILTERS = {"pdf": "pdf", "rtf": "rtf", "html": "html:HTML (StarWriter):EmbedImages", "txt": "txt:Text (encoded):UTF8"}
IMAGES = {"png": "-png", "jpg": "-jpeg"}
FORMATS = ["docx", *FILTERS, *IMAGES]
TIMEOUT = 180


def convert(docx, output_format):
    """Return (data, pages, page count). Picture formats fill pages, one file per page."""
    fmt = (output_format or "docx").lower()
    if fmt == "docx":
        return docx, None, None
    if fmt in IMAGES:
        if not shutil.which("pdftoppm"):
            raise DocgenError(f"{fmt} output needs pdftoppm (poppler-utils)")
        pdf, _, count = convert(docx, "pdf")
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp, "in.pdf")
            source.write_bytes(pdf)
            _run(["pdftoppm", IMAGES[fmt], "-r", "150", str(source), str(Path(tmp, "page"))])
            pages = [p.read_bytes() for p in sorted(Path(tmp).glob("page*"))]
        return None, pages, count or len(pages)
    if fmt not in FILTERS:
        raise DocgenError(f"output format '{output_format}' is not supported ({', '.join(FORMATS)} are)")
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if not office:
        raise DocgenError(f"{fmt} output needs LibreOffice to be installed")
    with tempfile.TemporaryDirectory() as tmp:
        source = Path(tmp, "document.docx")
        source.write_bytes(docx)
        # A profile per run lets several conversions run at the same time.
        _run([office, f"-env:UserInstallation={Path(tmp, 'profile').as_uri()}", "--headless", "--convert-to",
              FILTERS[fmt], "--outdir", tmp, str(source)])
        result = Path(tmp, f"document.{fmt}")
        if not result.exists():
            raise DocgenError(f"LibreOffice could not make the {fmt} file")
        return result.read_bytes(), None, _count_pages(result) if fmt == "pdf" else None


def _count_pages(pdf):
    if not shutil.which("pdfinfo"):
        return None
    m = re.search(r"^Pages:\s+(\d+)", _run(["pdfinfo", str(pdf)]), re.M)
    return int(m.group(1)) if m else None


def _run(command):
    try:
        done = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=TIMEOUT)
    except subprocess.TimeoutExpired as exc:
        raise DocgenError(f"{Path(command[0]).name} took longer than {TIMEOUT} seconds") from exc
    if done.returncode:
        raise DocgenError(f"{Path(command[0]).name} failed: {done.stderr.strip()[-300:]}")
    return done.stdout
