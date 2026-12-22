# docgen-prototype

Generates documents from Word templates that contain Windward (Apryse Fluent) tags. It reads the same
templates and data, and its web API has the same addresses and message format as Windward's RESTful engine v2.

It also fills ordinary Word files and PDF forms that have no Windward tags; see [below](#templates-without-windward-tags).

This is an independent prototype. It contains no Windward code and is not connected with Windward or Apryse.

## Try it

Needs Node.js 22.18 or later. PDF, HTML, RTF, text and picture output also need LibreOffice, and picture output
needs `pdftoppm` (poppler-utils).

```
npm install
npm run build
npm link                             # adds the docgen command
docgen render examples/invoice.docx -d INVOICE=examples/invoice.xml -p discountOver=200 -o invoice.pdf
docgen inspect template.docx         # the data sources and parameters a template needs
docgen serve --port 8080             # the web API
```

### Check your templates first

`docgen check` tells which templates will work. It goes through every tag and every branch without needing data,
changes nothing, and makes no network connection, so confidential templates stay where they are.

```
docgen check path/to/templates                     # a folder, with the folders in it, or single files
docgen check path/to/templates --report report.txt
docgen inspect --tags template.docx                # every tag in full, and where it is
```

What it prints on the screen quotes your tags. The file from `--report` is meant for asking for help: it leaves out file
names, wording and data, and replaces field names by `n1`, `n2` and so on. Read it before you share it. The list of
problems in short, at the end of what is printed, leaves out the same things.

`-d NAME=file` gives the data source name that the template's tags use. While working on the code,
`npm run docgen -- render ...` runs it from `src` without a build.

From TypeScript or JavaScript:

```ts
import { readFile, writeFile } from "node:fs/promises";
import { Engine, makeSource } from "docgen-prototype";

const source = await makeSource({ type: "xml", data: await readFile("data.xml") });
const engine = new Engine({ sources: { MY_DATA: source }, parameters: { customerId: 7 } });
const result = await engine.render(await readFile("template.docx"));
await writeFile("out.docx", result.data);
```

## Docker

The image includes LibreOffice, fonts and everything else that is needed.

```
docker build -t docgen .
docker run --rm -p 127.0.0.1:8080:8080 docgen                # the web API on http://localhost:8080
docker run --rm --user "$(id -u):$(id -g)" -v "$PWD/examples:/files" docgen \
    render invoice.docx -d INVOICE=invoice.xml -p discountOver=200 -o invoice.pdf
docker run --rm --network none -v "/path/to/templates:/files:ro" docgen check /files
```

To change the server's options, repeat the whole command, for example
`docgen serve --host 0.0.0.0 --allow-sql`. Because the API has no login, `127.0.0.1:` in `-p` keeps it on this
computer; remove it only on a network you trust.

Drivers for SQL Server, PostgreSQL and MySQL are included.

## Web API

Existing callers change only the server address. These work: `POST /v2/document`, `/v2/metrics` and `/v2/tagtree`;
`GET` and `DELETE` on each `/{guid}`; `/{guid}/status`; `/v2/document/{guid}/meta` and `/file`; `/v2/version`.
JSON and XML bodies are both accepted. Finished jobs are held in memory for an hour.

The server has **no login**, so it listens only on this computer unless you pass `--host`. Reading files
(`--files FOLDER`) and connecting to databases (`--allow-sql`) are off until you turn them on. Addresses such as
`https:` or S3 are not read; send the template and data in the request.

The server logs one line when a document arrives and one when it is done or has failed, with the reason, and it logs
warnings and refused requests. `--verbose` logs every request. Templates, data and connection strings are not logged,
but the message of an error or warning can quote a field name or a value. In Docker, read the log with `docker logs`.

## Templates without Windward tags

Blanks are filled with the data or parameter that has the same name:

| In the template | Example |
|---|---|
| Word merge fields | `MERGEFIELD First_Name`, with the `\@`, `\#`, `\*`, `\b` and `\f` switches; `TableStart:Lines` ... `TableEnd:Lines` repeats |
| Placeholders typed as text | `{{name}}`, `<<name>>`, `«name»`, `${name}` |
| Repeats and conditions | `{{#lines}}` ... `{{/lines}}` for each record, or if the value is true; `{{^lines}}` for the opposite; `{{else}}` |
| Word content controls | by their Tag or Title: text, tick box, drop-down list, date. Left alone in templates with Windward tags |
| Word legacy form fields | by their bookmark name |
| PDF forms | text, tick box, radio button and list fields, by field name; output as pdf, png or jpg |

- Capitals, spaces and punctuation in names don't matter. `customer.name` says which name, if there are several.
- A blank whose name isn't in the data, or is there in more than one place, stays as it is and is reported.
- SQL data has to come from a dataset, because a name alone doesn't say what to select.
- Merge fields inside another field, such as `IF`, are reported and not filled. So are letters outside the Western
  European set in PDF fields, which show as `?`.
- A flat PDF, without form fields, is copied as it is.

## What is supported

| Area | Works | Not yet |
|---|---|---|
| Templates | PDF forms; Word `.docx`, `.dotx`, `.docm`; tags as fields, content controls, plain text, or alt text on charts and pictures; body, headers, footers, notes, text boxes | Excel, PowerPoint, HTML |
| Tags | `out`, `forEach`, `if`/`else`, `switch`/`case`, `set`, `query`, `import`, `link`, `bookmark`, `chart` | PDF and SVG in `out`, PDF `import`, `order='column'` beyond one row, combined charts |
| Data | XML (XPath, `order by`), JSON (JsonPath), SQL, parameters, datasets | OData, Salesforce, XSD schemas |
| Equations | 100 functions, covering most of Windward's list | The rest give an error that names the function |
| Output | docx, pdf, html, rtf, txt, png, jpg | xlsx, pptx, csv, printing |
| API | RESTful v2 | RESTful v1, the in-process Java and .NET libraries |

### SQL

SQLite, PostgreSQL and MySQL are tested against real databases. SQL Server uses the same code with Microsoft's
protocol in plain JavaScript, so it needs no ODBC driver, but it has **not been run against a real server** and does
not support Windows sign-in. `${variables}` in a query are always sent as bound parameters.

## Where behaviour is a guess

Windward's own engine was not available to compare with. These rules come from its public documentation and sample
templates, or are a best guess. Check them first if output differs:

- A paragraph or table row that held only `forEach`, `if`, `set` or similar tags is removed. The row of a closing
  `forEach` stays as a blank row unless it has `deleteRow='true'`.
- An `if` on an XPath to a node, such as `/order/reply` or `${order}/reply`, is true when the node is there, also when its
  value is `No`, `false` or `0`. An empty node counts too, unless the tag has `notEmpty='true'`. On anything else, such as
  a variable alone or JSON, `0`, `false` and `no` are false; a `!` in front asks only whether something was found.
- `out` on several values prints the first one.
- An invalid select, or an undefined variable, stops generation. A value that doesn't fit its `type` is printed
  unchanged and reported (in `Errors`, when `TrackErrors` is on).
- `forEach break='page'`, `'odd'` and `'even'` start a new section for every record. The first record gets one too, unless
  nothing comes before it. Inside one paragraph or a header it is a plain page break, and between table rows it is left out;
  both are reported.
- A condition that isn't an equation but is a valid XPath, such as `${order.total}[. != 0]` or
  `string-length(/a/b) = 1 and /a/c`, is read as XPath.
- A `format` without `category:` or `format:` is taken as the pattern itself, such as `#,##0.00` or `dd/MM/yyyy`.
- An `if` that begins in the last row of a table, with nothing after it in the table, is about what follows the table.
- In a loop, a relative path such as `./name` starts at the record of the innermost loop.
- An `if` that covers only a part of a table or a row decides about that part. A row it leaves without any content is
  removed, unless the tag has `deleteRow='false'`. A `forEach` that covers a part of a row repeats the whole row.
- A tag of which the document has only the beginning, ending in `...`, is taken from the list of tags that Windward keeps in
  the document's variables. It is reported if it isn't there or could be one of several.
- Quotes inside a value that should have been escaped are accepted where the end of the value is clear. A tag that can't be
  read stays in the document and is reported.
- Dates and numbers are formatted as US English.
- Charts keep the template's styling, but "Edit data" in Word has no workbook behind it.
- PDF layout is LibreOffice's, so line and page breaks can differ from Word's and Windward's.

## Tests

```
npm run typecheck
npm test
```

The PostgreSQL, MySQL and SQL Server tests run only when a connection string is set; see `test/sql.test.ts`.
