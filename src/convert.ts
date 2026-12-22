/** Turn the finished .docx into other formats with LibreOffice. */
import { execFile } from "node:child_process";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

import { DocgenError } from "./errors.ts";
import { isPdf } from "./pdf.ts";

const FILTERS: Record<string, string> = {
  // Word also keeps the empty page before a section that starts on an odd or even page.
  pdf: `pdf:writer_pdf_Export:${JSON.stringify({ IsSkipEmptyPages: { type: "boolean", value: "false" } })}`,
  rtf: "rtf", html: "html:HTML (StarWriter):EmbedImages", txt: "txt:Text (encoded):UTF8",
};
const PICTURES: Record<string, string> = { png: "-png", jpg: "-jpeg" };
export const FORMATS = ["docx", ...Object.keys(FILTERS), ...Object.keys(PICTURES)];
const TIMEOUT_SECONDS = 180;

export interface Converted {
  data?: Uint8Array;
  /** Picture formats give one file for each page instead of data. */
  pages?: Uint8Array[];
  pageCount?: number;
}

/** Turn a finished .docx, or a filled PDF, into another format. */
export async function convert(document: Uint8Array, format: string): Promise<Converted> {
  const fromPdf = isPdf(document);
  if (format === "docx" && !fromPdf) return { data: document };
  if (!FORMATS.includes(format)) throw new DocgenError(`output format '${format}' is not supported (${FORMATS.join(", ")} are)`);
  if (fromPdf && format !== "pdf" && !PICTURES[format]) {
    throw new DocgenError(`a PDF form can only be made into pdf, ${Object.keys(PICTURES).join(" or ")}, not ${format}`);
  }
  const folder = await mkdtemp(join(tmpdir(), "docgen-"));
  try {
    const target = PICTURES[format] ? "pdf" : format;
    const input = join(folder, fromPdf ? "document.pdf" : "document.docx");
    await writeFile(input, document);
    // A profile per run lets several conversions run at the same time.
    const profile = pathToFileURL(join(folder, "profile")).href;
    if (!fromPdf) await run("soffice", [`-env:UserInstallation=${profile}`, "--headless", "--convert-to", FILTERS[target]!, "--outdir", folder, input]);
    const output = join(folder, "document." + target);
    const data = await readFile(output).catch((error: unknown) => {
      throw new DocgenError(`LibreOffice could not make the ${format} file`, { cause: error });
    });
    if (PICTURES[format]) {
      await run("pdftoppm", [PICTURES[format], "-r", "150", output, join(folder, "page")]);
      const names = (await readdir(folder)).filter((n) => n.startsWith("page")).sort();
      const pages = await Promise.all(names.map((n) => readFile(join(folder, n))));
      return { pages, pageCount: pages.length };
    }
    return { data, pageCount: format === "pdf" ? await countPages(output) : undefined };
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
}

/** The page count is extra, so a missing pdfinfo is no reason to fail. */
async function countPages(pdf: string): Promise<number | undefined> {
  const text = await run("pdfinfo", [pdf]).catch(() => "");
  const pages = /^Pages:\s+(\d+)/m.exec(text)?.[1];
  return pages ? Number(pages) : undefined;
}

async function run(command: string, args: string[]): Promise<string> {
  try {
    const done = await promisify(execFile)(command, args, { timeout: TIMEOUT_SECONDS * 1000, killSignal: "SIGKILL" });
    return done.stdout;
  } catch (error) {
    const e = error as { code?: unknown; killed?: boolean; stderr?: string };
    const package_ = command === "soffice" ? "LibreOffice" : "poppler-utils";
    if (e.code === "ENOENT") throw new DocgenError(`this output format needs ${package_} to be installed`, { cause: error });
    if (e.killed) throw new DocgenError(`${command} took longer than ${TIMEOUT_SECONDS} seconds`, { cause: error });
    throw new DocgenError(`${command} failed: ${(e.stderr ?? "").trim().slice(-300)}`, { cause: error });
  }
}
