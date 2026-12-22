# docgen-prototype

Generates documents from Word templates that contain Windward (Apryse Fluent) tags. It reads the same
templates and data, and its web API has the same addresses and message format as Windward's RESTful engine v2.

This is an independent prototype. It contains no Windward code and is not connected with Windward or Apryse.

## Try it

Needs Python 3.10 or later. PDF, HTML, RTF, text and picture output also need LibreOffice, and picture output
needs `pdftoppm` (poppler-utils).

```
pip install -e .
docgen render examples/invoice.docx -d INVOICE=examples/invoice.xml -p discountOver=200 -o invoice.pdf
docgen inspect template.docx         # the data sources and parameters a template needs
docgen serve --port 8080             # the web API
```

`-d NAME=file` gives the data source name that the template's tags use.

From Python:

```python
from docgen import Engine, make_source

source = make_source("xml", open("data.xml", "rb").read())
result = Engine({"MY_DATA": source}, {"customerId": 7}).render(open("template.docx", "rb").read())
open("out.docx", "wb").write(result.data)
```

## Docker

The image includes LibreOffice, fonts and everything else that is needed.

```
docker build -t docgen .
docker run --rm -p 127.0.0.1:8080:8080 docgen                # the web API on http://localhost:8080
docker run --rm --user "$(id -u):$(id -g)" -v "$PWD/examples:/files" docgen \
    render invoice.docx -d INVOICE=invoice.xml -p discountOver=200 -o invoice.pdf
```

To change the server's options, repeat the whole command, for example
`docgen serve --host 0.0.0.0 --allow-sql`. Because the API has no login, `127.0.0.1:` in `-p` keeps it on this
computer; remove it only on a network you trust.

PostgreSQL and MySQL drivers are included. For SQL Server, build with `--build-arg EXTRAS=sqlserver` and add
Microsoft's ODBC driver 18, which has its own licence terms, in an image based on this one.

## Web API

Existing callers change only the server address. These work: `POST /v2/document`, `/v2/metrics` and `/v2/tagtree`;
`GET` and `DELETE` on each `/{guid}`; `/{guid}/status`; `/v2/document/{guid}/meta` and `/file`; `/v2/version`.
JSON and XML bodies are both accepted. Finished jobs are held in memory for an hour.

The server has **no login**, so it listens only on this computer unless you pass `--host`. Reading files
(`--files FOLDER`) and connecting to databases (`--allow-sql`) are off until you turn them on. Addresses such as
`https:` or S3 are not read; send the template and data in the request.

## What is supported

| Area | Works | Not yet |
|---|---|---|
| Templates | Word `.docx`, `.dotx`, `.docm`; tags as fields, content controls, plain text, or alt text on charts and pictures; body, headers, footers, notes, text boxes | Excel, PowerPoint, HTML |
| Tags | `out`, `forEach`, `if`/`else`, `switch`/`case`, `set`, `query`, `import`, `link`, `bookmark`, `chart` | PDF and SVG in `out`, PDF `import`, `order='column'` beyond one row, combined charts |
| Data | XML (XPath, `order by`), JSON (JsonPath), SQL, parameters, datasets | OData, Salesforce, XSD schemas |
| Equations | 100 functions, covering most of Windward's list | The rest give an error that names the function |
| Output | docx, pdf, html, rtf, txt, png, jpg | xlsx, pptx, csv, printing |
| API | RESTful v2 | RESTful v1, the in-process Java and .NET libraries |

### SQL

SQLite is built in and tested. SQL Server (`pip install -e .[sqlserver]`, plus Microsoft's ODBC driver 18),
PostgreSQL (`.[postgres]`) and MySQL (`.[mysql]`) have connection code that has **not been run against a real
server**. `${variables}` in a query are always sent as bound parameters.

## Where behaviour is a guess

Windward's own engine was not available to compare with. These rules come from its public documentation and sample
templates, or are a best guess. Check them first if output differs:

- A paragraph or table row that held only `forEach`, `if`, `set` or similar tags is removed. The row of a closing
  `forEach` stays as a blank row unless it has `deleteRow='true'`.
- An `if` on a value is false for a missing node, `0`, `false` and `no`. When its select starts with `!` it only
  asks whether something was found.
- `out` on several values prints the first one.
- An invalid select, or an undefined variable, stops generation. A value that doesn't fit its `type` is printed
  unchanged and reported (in `Errors`, when `TrackErrors` is on).
- `forEach break='...'` always makes a page break, not a section break.
- Dates and numbers are formatted as US English.
- Charts keep the template's styling, but "Edit data" in Word has no workbook behind it.
- PDF layout is LibreOffice's, so line and page breaks can differ from Word's and Windward's.

## Tests

```
pip install -e .[test]
pytest
```
