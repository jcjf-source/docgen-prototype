/** Run a request that has the shape of the 'Template' object in Windward's RESTful API, version 2. */
import { convert, type Converted } from "./convert.ts";
import { makeSource, type Source } from "./datasources.ts";
import { Engine, type Loader, type Result } from "./engine.ts";
import { DocgenError } from "./errors.ts";
import { toDate, toNumber } from "./formats.ts";

interface Parameter {
  Name?: string;
  Value?: unknown;
  WrappedValue?: { ParamType?: string; RawValue?: unknown };
}

interface Datasource {
  Name?: string;
  Type?: string;
  ClassName?: string;
  ConnectionString?: string;
  Data?: string;
  Datasets?: { Name?: string; Query?: string }[];
}

export interface TemplateRequest {
  Data?: string;
  ConnectionString?: string;
  Uri?: string;
  OutputFormat?: string;
  Parameters?: Parameter[];
  Datasources?: Datasource[];
  Tag?: string;
  TrackImports?: boolean | string;
  TrackErrors?: number | string;
}

export async function templateBytes(request: TemplateRequest, loader: Loader): Promise<Uint8Array> {
  if (request.Data) return Buffer.from(request.Data, "base64");
  const where = request.ConnectionString ?? request.Uri;
  if (!where) throw new DocgenError("the request has no template (Data, ConnectionString or Uri)");
  return loader(fileLocation(where));
}

/** Windward writes file locations as a path or as 'Url=path;...'. */
function fileLocation(connectionString: string): string {
  return /(?:^|;)\s*(?:url|file|uri|path)\s*=\s*([^;]*)/i.exec(connectionString)?.[1]?.trim() ?? connectionString;
}

function parameterValue(parameter: Parameter): unknown {
  const wrapped = parameter.WrappedValue;
  if (!wrapped) return parameter.Value ?? null;
  const raw = wrapped.RawValue ?? null;
  const type = (wrapped.ParamType ?? "string").toLowerCase();
  if (raw === null || type === "null") return null;
  if (/^(integer|int|int32|int64|long|float|double|decimal|number)$/.test(type)) {
    const n = toNumber(raw);
    if (n === null) throw new DocgenError(`parameter '${parameter.Name}' is not a number: ${String(raw)}`);
    return Number.isSafeInteger(n) || !Number.isInteger(n) ? n : raw; // a long id keeps all its digits as text
  }
  if (type.startsWith("bool")) return String(raw).toLowerCase() === "true";
  if (type.includes("date")) {
    const d = toDate(raw);
    if (!d) throw new DocgenError(`parameter '${parameter.Name}' is not a date: ${String(raw)}`);
    return d;
  }
  return raw;
}

export interface GenerateOptions {
  loader: Loader;
  allowSql: boolean;
}

export async function generate(request: TemplateRequest, options: GenerateOptions): Promise<Converted & Omit<Result, "data">> {
  const sources: Record<string, Source> = {};
  const datasets: Record<string, { source: string; select: string }> = {};
  try {
    for (const item of request.Datasources ?? []) {
      const name = item.Name ?? "";
      const type = (item.Type ?? "").toLowerCase();
      if (type === "sql" && !options.allowSql) {
        throw new DocgenError("SQL data sources are turned off on this server (start it with --allow-sql)");
      }
      let data;
      if (["xml", "xml2", "json"].includes(type)) {
        data = item.Data ? Buffer.from(item.Data, "base64") : await options.loader(fileLocation(item.ConnectionString ?? ""));
      }
      sources[name] = await makeSource({ type, data, className: item.ClassName, connectionString: item.ConnectionString });
      for (const d of item.Datasets ?? []) datasets[d.Name ?? ""] = { source: name, select: d.Query ?? "" };
    }
    const parameters = Object.fromEntries((request.Parameters ?? []).map((p) => [p.Name ?? "", parameterValue(p)]));
    const engine = new Engine({ sources, parameters, datasets, loader: options.loader });
    const { data, issues, imports } = await engine.render(await templateBytes(request, options.loader));
    return { ...(await convert(data, (request.OutputFormat || "docx").toLowerCase())), issues, imports };
  } finally {
    await Promise.allSettled(Object.values(sources).map((s) => s.close?.()));
  }
}
