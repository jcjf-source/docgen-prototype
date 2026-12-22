/** SQL data sources. Drivers are loaded only when a template uses them. */
import { Row, replaceRefs, scalar, type Item, type Resolve, type Source } from "./datasources.ts";
import { DocgenError, errorMessage } from "./errors.ts";
import { toText } from "./formats.ts";

/** What each database driver has to provide. */
interface Database {
  /** The marker for parameter n, counted from 1. */
  marker(n: number): string;
  run(sql: string, params: unknown[]): Promise<{ columns: string[]; rows: unknown[][] }>;
  close(): Promise<void>;
}

class SqlSource implements Source {
  readonly kind = "sql";
  private readonly db: Database;

  constructor(db: Database) {
    this.db = db;
  }

  /** Run a select. ${var} values are always bound as parameters, never pasted into the SQL. */
  async query(select: string, resolve: Resolve): Promise<Item[]> {
    const params: unknown[] = [];
    const bind = (value: unknown): string => this.db.marker(params.push(value));
    let sql = "";
    let pos = 0;
    for (const m of select.matchAll(/'((?:[^']|'')*)'|\$\{([^{}]*)\}/g)) {
      sql += select.slice(pos, m.index);
      pos = m.index + m[0].length;
      if (m[2] !== undefined) {
        const values = (await resolve(m[2])).map(scalar);
        sql += (values.length ? values : [null]).map(bind).join(", ");
      } else if (m[1]!.includes("${")) {
        sql += bind(await replaceRefs(m[1]!.replaceAll("''", "'"), async (ref) => toText(scalar((await resolve(ref))[0]))));
      } else {
        sql += m[0];
      }
    }
    sql += select.slice(pos);
    let result;
    try {
      result = await this.db.run(sql, params);
    } catch (error) {
      throw new DocgenError(`SQL error in '${select}': ${errorMessage(error)}`, { cause: error });
    }
    if (!result.columns.length) throw new DocgenError(`this SQL returns no rows: ${select}`);
    return result.rows.map((r) => new Row(result.columns.map((c, i) => [c, r[i] ?? null])));
  }

  async child(item: Item, path: string): Promise<Item[]> {
    if (!(item instanceof Row)) return [];
    const value = item.lookup(path);
    return value === null ? [] : [value];
  }

  close(): Promise<void> {
    return this.db.close();
  }
}

/** Read an ADO.NET connection string. Names ignore case and spaces. */
export function parseConnectionString(text: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of text.matchAll(/\s*([^=;]+)=\s*(?:"((?:[^"]|"")*)"|'((?:[^']|'')*)'|([^;]*))\s*(?:;|$)/g)) {
    out[m[1]!.replace(/\s+/g, "").toLowerCase()] = m[2]?.replaceAll('""', '"') ?? m[3]?.replaceAll("''", "'") ?? m[4]!.trim();
  }
  return out;
}

const isoDate = (v: unknown): unknown => (v instanceof Date ? v.toISOString().slice(0, 19).replace("T", " ") : v);

export async function openSql(className: string, connectionString: string): Promise<Source> {
  const name = className.toLowerCase();
  const c = parseConnectionString(connectionString);
  const open = name.includes("sqlite") ? sqlite
    : name.includes("npgsql") || name.includes("postgres") ? postgres
      : name.includes("mysql") ? mysql // before SQL Server, because 'MySqlClient' contains 'SqlClient'
        : !name || name.includes("sqlclient") || name.includes("sqlserver") ? sqlServer : null;
  if (!open) throw new DocgenError(`SQL provider '${className}' is not supported`);
  try {
    return new SqlSource(await open(c, connectionString));
  } catch (error) {
    throw new DocgenError(`can't connect to the database: ${errorMessage(error)}`, { cause: error });
  }
}

type Settings = Record<string, string>;

function login(c: Settings) {
  return {
    host: c["server"] ?? c["datasource"] ?? c["host"] ?? "localhost",
    database: c["database"] ?? c["initialcatalog"] ?? "",
    user: c["userid"] ?? c["uid"] ?? c["username"] ?? c["user"] ?? "",
    password: c["password"] ?? c["pwd"] ?? "",
  };
}

async function sqlite(c: Settings, text: string): Promise<Database> {
  const { DatabaseSync } = await import("node:sqlite");
  const db = new DatabaseSync(c["datasource"] ?? c["uri"] ?? text, { readOnly: true });
  return {
    marker: () => "?",
    async run(sql, params) {
      const statement = db.prepare(sql);
      const columns = statement.columns().map((k) => k.name);
      const values = params.map((v) => (typeof v === "boolean" ? Number(v) : isoDate(v))) as (string | number | null)[];
      return { columns, rows: columns.length ? statement.all(...values).map((r) => columns.map((k) => r[k])) : [] };
    },
    close: async () => db.close(),
  };
}

async function postgres(c: Settings): Promise<Database> {
  const { default: pg } = await import("pg");
  // Dates and times come as text, so they are not moved to this computer's time zone.
  const asText = new Set<number>([pg.types.builtins.DATE, pg.types.builtins.TIMESTAMP, pg.types.builtins.TIMESTAMPTZ]);
  const ssl = (c["sslmode"] ?? "").toLowerCase();
  const db = new pg.Client({
    ...login(c), port: Number(c["port"] ?? 5432), connectionTimeoutMillis: 30_000,
    ssl: /require|verify/.test(ssl) ? { rejectUnauthorized: ssl !== "require" } : false,
    types: { getTypeParser: (id: number, format?: "text") => (asText.has(id) ? (v: string) => v : pg.types.getTypeParser(id, format)) } as never,
  });
  await db.connect();
  db.on("error", () => {}); // a lost connection is reported by the next query
  return {
    marker: (n) => "$" + n,
    async run(sql, params) {
      const result = await db.query({ text: sql, values: params.map(isoDate), rowMode: "array" });
      return { columns: result.fields.map((f) => f.name), rows: result.rows };
    },
    close: () => db.end(),
  };
}

async function mysql(c: Settings): Promise<Database> {
  const { createConnection } = await import("mysql2/promise");
  const db = await createConnection({
    ...login(c), port: Number(c["port"] ?? 3306), dateStrings: true, supportBigNumbers: true, rowsAsArray: true, connectTimeout: 30_000,
  });
  return {
    marker: () => "?",
    async run(sql, params) {
      const [rows, fields] = await db.execute(sql, params.map(isoDate) as string[]);
      return { columns: (fields ?? []).map((f) => f.name), rows: rows as unknown[][] };
    },
    close: () => db.end(),
  };
}

async function sqlServer(c: Settings): Promise<Database> {
  const { default: mssql } = await import("mssql");
  const { host, ...rest } = login(c);
  if (!rest.user) throw new DocgenError("Windows sign-in is not supported; give a User ID and Password");
  const m = /^(?:tcp:)?([^\\,]+)(?:\\([^,]+))?(?:,\s*(\d+))?$/i.exec(host);
  const yes = (v: string | undefined): boolean => /^(true|yes)$/i.test(v ?? "");
  const db = await new mssql.ConnectionPool({
    ...rest, server: m?.[1] ?? host, ...(m?.[3] ? { port: Number(m[3]) } : {}),
    options: {
      instanceName: m?.[3] ? undefined : m?.[2], encrypt: !/^(false|no|optional)$/i.test(c["encrypt"] ?? ""),
      trustServerCertificate: yes(c["trustservercertificate"]), readOnlyIntent: /readonly/i.test(c["applicationintent"] ?? ""),
    },
    connectionTimeout: 30_000, requestTimeout: 120_000,
  }).connect();
  return {
    marker: (n) => "@p" + n,
    async run(sql, params) {
      const request = db.request();
      request.arrayRowMode = true;
      params.forEach((value, i) => request.input(`p${i + 1}`, value));
      const result = (await request.query(sql)) as unknown as { recordset?: unknown[][]; columns?: { name: string }[][] };
      return { columns: (result.columns?.[0] ?? []).map((k) => k.name), rows: result.recordset ?? [] };
    },
    close: () => db.close(),
  };
}
