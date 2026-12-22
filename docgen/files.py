"""Read files that a request or an import tag names, only from one folder."""
from pathlib import Path
from urllib.parse import unquote, urlparse

from .errors import DocgenError


def folder_loader(folder):
    """Return a loader limited to folder. With no folder, every file is refused."""
    root = Path(folder).resolve() if folder else None

    def load(name):
        if root is None:
            raise DocgenError(f"file access is turned off, so '{name}' was not read (start with --files FOLDER)")
        text = str(name).strip()
        scheme = urlparse(text).scheme.lower()
        if scheme == "file":
            text = unquote(urlparse(text).path)
        elif len(scheme) > 1:
            raise DocgenError(f"reading from {scheme}: addresses is not supported: {text}")
        path = (root / text.replace("\\", "/")).resolve()
        if not path.is_relative_to(root):
            raise DocgenError(f"'{name}' is outside the allowed folder")
        try:
            return path.read_bytes()
        except OSError as exc:
            raise DocgenError(f"'{name}' can't be read: {exc.strerror}") from exc

    return load
