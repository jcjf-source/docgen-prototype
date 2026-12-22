/** Read files that a request or an import tag names, only from one folder. */
import { readFile, realpath } from "node:fs/promises";
import { isAbsolute, relative, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";

import type { Loader } from "./engine.ts";
import { DocgenError } from "./errors.ts";

/** Return a loader limited to folder. With no folder, every file is refused. */
export function folderLoader(folder?: string): Loader {
  return async (name) => {
    if (!folder) throw new DocgenError(`file access is turned off, so '${name}' was not read (start with --files FOLDER)`);
    let path = name.trim();
    const scheme = /^([a-z][a-z0-9+.-]+):/i.exec(path)?.[1]?.toLowerCase();
    try {
      if (scheme === "file") path = fileURLToPath(path);
    } catch (error) {
      throw new DocgenError(`'${name}' is not a file address`, { cause: error });
    }
    if (scheme && scheme !== "file") throw new DocgenError(`reading from ${scheme}: addresses is not supported: ${name}`);
    const root = await realpath(folder);
    const inside = (p: string): boolean => {
      const r = relative(root, p);
      return r !== ".." && !r.startsWith(".." + sep) && !isAbsolute(r);
    };
    const wanted = resolve(root, path.replaceAll("\\", "/"));
    if (!inside(wanted)) throw new DocgenError(`'${name}' is outside the allowed folder`);
    try {
      const real = await realpath(wanted); // a link must not lead out of the folder
      if (!inside(real)) throw new DocgenError(`'${name}' is outside the allowed folder`);
      return await readFile(real);
    } catch (error) {
      if (error instanceof DocgenError) throw error;
      throw new DocgenError(`'${name}' can't be read (${(error as { code?: string }).code ?? "unknown error"})`, { cause: error });
    }
  };
}
