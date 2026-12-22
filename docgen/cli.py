"""Command line: docgen render ... and docgen serve ..."""
import argparse
import logging
import signal
import sys
from pathlib import Path

from .convert import FORMATS, convert
from .datasources import make_source
from .engine import Engine
from .errors import DocgenError
from .files import folder_loader
from .inspect import metrics
from .server import make_server


def _pair(text):
    name, sep, value = text.partition("=")
    if not sep:
        raise argparse.ArgumentTypeError(f"'{text}' must look like NAME=VALUE")
    return name, value


def _data(text):
    name, sep, path = text.partition("=")
    return (name, path) if sep else ("", name)


def render(args):
    template = Path(args.template)
    output = Path(args.output)
    fmt = output.suffix.lstrip(".").lower()
    if fmt not in FORMATS:
        raise DocgenError(f"can't tell the format of '{output}'; end it in one of: {', '.join(FORMATS)}")
    sources = {}
    for name, path in args.data:
        kind = Path(path).suffix.lstrip(".").lower()
        sources[name] = make_source(kind, Path(path).read_bytes())
    for name, value in args.sql:
        class_name, sep, connection = value.partition("|")
        if not sep:
            raise DocgenError("--sql must look like NAME=PROVIDER|CONNECTION STRING")
        sources[name] = make_source("sql", class_name=class_name, connection_string=connection)
    engine = Engine(sources, dict(args.param), loader=folder_loader(args.files or template.resolve().parent))
    result = engine.render(template.read_bytes())
    data, pages, _ = convert(result.data, fmt)
    if pages:
        for i, page in enumerate(pages, 1):
            output.with_stem(f"{output.stem}-{i}").write_bytes(page)
    else:
        output.write_bytes(data)
    for issue in result.issues:
        print(f"warning: {issue.message}\n  in {issue.tag}", file=sys.stderr)


def show(args):
    info = metrics(Path(args.template).read_bytes())
    print("data sources:", ", ".join(repr(d) for d in info["Datasources"]) or "none named")
    print("parameters:  ", ", ".join(info["Vars"]) or "none")


def serve(args):
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s")
    server = make_server(args.host, args.port, args.files, args.allow_sql)
    # As the first process in a container, Python would otherwise ignore 'docker stop'.
    signal.signal(signal.SIGTERM, signal.default_int_handler)
    print(f"listening on http://{args.host}:{args.port}/v2/")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


def main(argv=None):
    top = argparse.ArgumentParser(prog="docgen", description="Generate documents from Word templates")
    commands = top.add_subparsers(required=True)

    p = commands.add_parser("render", help="merge one template with data")
    p.add_argument("template")
    p.add_argument("-o", "--output", required=True, help=f"the ending sets the format: {', '.join(FORMATS)}")
    p.add_argument("-d", "--data", type=_data, action="append", default=[], metavar="NAME=FILE",
                   help="an .xml or .json file, with the data source name the template uses")
    p.add_argument("--sql", type=_pair, action="append", default=[], metavar="NAME=PROVIDER|CONNECTION")
    p.add_argument("-p", "--param", type=_pair, action="append", default=[], metavar="NAME=VALUE")
    p.add_argument("--files", help="folder that import tags may read (default: the template's folder)")
    p.set_defaults(run=render)

    p = commands.add_parser("inspect", help="list the data sources and parameters a template needs")
    p.add_argument("template")
    p.set_defaults(run=show)

    p = commands.add_parser("serve", help="run the web API")
    p.add_argument("--host", default="127.0.0.1")
    p.add_argument("--port", type=int, default=8080)
    p.add_argument("--files", help="folder that requests and import tags may read (default: none)")
    p.add_argument("--allow-sql", action="store_true", help="let requests connect to databases")
    p.set_defaults(run=serve)

    args = top.parse_args(argv)
    try:
        args.run(args)
    except (DocgenError, OSError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
