/** The template, its data or the request can't be processed. */
export class DocgenError extends Error {
  override name = "DocgenError";
}

export type IssueType = "Type" | "Formatting" | "Select" | "NodeDoesNotExist" | "NodeNull" | "Verify";

/** A problem that did not stop generation. */
export interface Issue {
  message: string;
  type: IssueType;
  tag: string;
}

export function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
