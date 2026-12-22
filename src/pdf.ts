/** Fill the form fields of a PDF. */
import {
  PDFCheckBox, PDFDocument, PDFDropdown, PDFName, PDFOptionList, PDFRadioGroup, PDFTextField, StandardFonts, type PDFField,
} from "@cantoo/pdf-lib";

import { DocgenError, errorMessage } from "./errors.ts";
import { toText } from "./formats.ts";
import { isYes } from "./names.ts";

export const NO_FIELDS = "this PDF has no form fields to fill, so it was copied as it is";
export const isPdf = (data: Uint8Array): boolean => Buffer.from(data.buffer, data.byteOffset, Math.min(data.length, 1024)).includes("%PDF-");

async function open(data: Uint8Array): Promise<{ pdf: PDFDocument; fields: PDFField[] }> {
  try {
    const pdf = await PDFDocument.load(data, { updateMetadata: false });
    return { pdf, fields: pdf.catalog.get(PDFName.of("AcroForm")) ? pdf.getForm().getFields() : [] };
  } catch (error) {
    throw new DocgenError(`the PDF template can't be read: ${errorMessage(error)}`, { cause: error });
  }
}

const canFill = (field: PDFField): boolean =>
  [PDFTextField, PDFCheckBox, PDFRadioGroup, PDFDropdown, PDFOptionList].some((type) => field instanceof type);

export async function pdfFieldNames(data: Uint8Array): Promise<string[]> {
  return (await open(data)).fields.filter(canFill).map((f) => f.getName());
}

/** value returns undefined for a field that has no data; that field is left as it is. */
export async function fillPdf(
  data: Uint8Array, value: (name: string) => unknown, problem: (field: string, message: string) => void,
): Promise<Uint8Array> {
  const { pdf, fields } = await open(data);
  const blanks = fields.filter(canFill);
  if (!blanks.length) {
    problem("", NO_FIELDS);
    return data;
  }
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const letters = new Set(font.getCharacterSet());
  for (const field of blanks) {
    const name = field.getName();
    const found = value(name);
    if (found === undefined) continue;
    try {
      fill(field, found);
    } catch (error) {
      problem(name, errorMessage(error));
      continue;
    }
    if (!(field instanceof PDFTextField || field instanceof PDFDropdown || field instanceof PDFOptionList)) continue;
    field.updateAppearances(font);
    if ([...toText(found)].some((c) => !/\s/.test(c) && !letters.has(c.codePointAt(0)!))) {
      problem(name, "has letters outside the Western European set, which show as '?' until someone edits the field");
    }
  }
  return pdf.save({ updateFieldAppearances: false });
}

function fill(field: PDFField, value: unknown): void {
  const text = toText(value);
  if (field instanceof PDFTextField) {
    const limit = field.getMaxLength();
    if (limit !== undefined && text.length > limit) throw new DocgenError(`'${text}' is longer than the ${limit} characters it allows`);
    field.setText(text);
  } else if (field instanceof PDFCheckBox) {
    const on = field.acroField.getOnValue()?.decodeText() ?? "";
    if (isYes(value) || (text && !/^(on|yes)$/i.test(on) && text.toLowerCase() === on.toLowerCase())) field.check();
    else field.uncheck();
  } else if (field instanceof PDFRadioGroup || field instanceof PDFDropdown || field instanceof PDFOptionList) {
    if (!text) return field.clear();
    const options = field.getOptions();
    const option = options.find((o) => o.trim().toLowerCase() === text.trim().toLowerCase());
    if (option === undefined && !(field instanceof PDFDropdown && field.isEditable())) {
      throw new DocgenError(`'${text}' is not one of its choices (${options.join(", ")})`);
    }
    field.select(option ?? text);
  }
}
