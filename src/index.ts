/** Document generation from Word templates that use Windward-style tags. */
export { checkTemplate, fullOutline, maskedReport, type Checked, type CheckedFile } from "./check.ts";
export { convert, FORMATS, type Converted } from "./convert.ts";
export { makeSource, type Source } from "./datasources.ts";
export { Engine, type EngineOptions, type ImportInfo, type Loader, type Result } from "./engine.ts";
export { DocgenError, type Issue } from "./errors.ts";
export { folderLoader } from "./files.ts";
export { metrics, tagTree, type Metrics } from "./inspect.ts";
export { makeServer, type ServerOptions } from "./server.ts";
export { VERSION } from "./version.ts";
