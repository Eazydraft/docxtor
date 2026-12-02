/**
 * Text edits refused inside a field result that Word recalculates (a cross-
 * reference, a table of contents): the edit would be lost at the next field
 * update. The text around a field, a hyperlink's text and a form text field
 * stay editable.
 */

import { describe, it, expect } from "vitest";
import { Docxtor } from "../../src/index.js";
import type { Patch } from "../../src/index.js";
import { createBodyDocx } from "../fixtures/create-docx.js";

const TRACKED = { trackRevisions: true, revisionAuthor: "A", revisionDate: "2026-01-01T00:00:00Z" };
const t = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const begin = (instruction: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
const END = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const field = (instruction: string, result: string): string => `${begin(instruction)}${t(result)}${END}`;

const CROSS_REFERENCE = p(`${t("Payment is due under clause ")}${field("REF PayClause \\h", "4.2")}${t(" within 30 days.")}`);

async function apply(body: string, patch: Patch): Promise<{ doc: Docxtor; success: boolean; error?: string }> {
  const doc = await Docxtor.load(await createBodyDocx(body));
  const [r] = doc.applyPatches([patch], TRACKED);
  return { doc, success: r!.success, error: r!.error };
}

describe("edits inside a recalculated field result", () => {
  it("refuses to change a cross-reference's number, and writes nothing", async () => {
    const r = await apply(CROSS_REFERENCE, { type: "replace_text", target: "p0", find: "4.2", replace: "5.1" });
    expect(r.success).toBe(false);
    expect(r.error).toContain('p0: "4.2" is the result of a REF field (REF PayClause \\h)');
    expect(r.error).toContain("update the fields");
    expect(r.doc.toString()).not.toContain("<w:ins ");
  });

  it("refuses a deletion and an insertion that land in the result", async () => {
    for (const patch of [
      { type: "delete_text", target: "p0", find: "clause 4.2" },
      // After the last character of a result, the inserted run would join the result
      { type: "insert_text", target: "p0", position: "after", anchor: "4.2", text: " and" },
    ] as Patch[]) {
      expect((await apply(CROSS_REFERENCE, patch)).error).toContain("REF field");
    }
  });

  it("keeps the text around a field editable", async () => {
    for (const patch of [
      { type: "replace_text", target: "p0", find: "30 days", replace: "45 days" },
      { type: "insert_text", target: "p0", position: "before", anchor: "4.2", text: "no. " },
      { type: "insert_text", target: "p0", position: "before", anchor: "within", text: "and " },
    ] as Patch[]) {
      const r = await apply(CROSS_REFERENCE, patch);
      expect(r.success).toBe(true);
      // The new text sits outside the field: the result is still only "4.2"
      expect(r.doc.toString()).toMatch(/w:fldCharType="separate"\/><\/w:r><w:r><w:t xml:space="preserve">4\.2<\/w:t><\/w:r><w:r><w:fldChar w:fldCharType="end"/);
    }
  });

  it("puts text inserted before a field that starts its paragraph before the field, tracked or not", async () => {
    const body = p(`${field("REF PayClause \\h", "4.2")}${t(" applies.")}`);
    for (const [patch, options] of [
      [{ type: "insert_text", target: "p0", position: "before", anchor: "4.2", text: "Clause " }, TRACKED],
      [{ type: "insert_text", target: "p0", position: "before", anchor: "4.2", text: "Clause " }, undefined],
      [{ type: "insert_text", target: "p0", position: "start", text: "Clause " }, TRACKED],
    ] as [Patch, typeof TRACKED | undefined][]) {
      const doc = await Docxtor.load(await createBodyDocx(body));
      const [r] = doc.applyPatches([patch], options);
      expect(r!.success).toBe(true);
      const xml = doc.toString().replace(/>\s+</g, "><");
      // The new text comes before the field's begin marker; the result is still only "4.2"
      expect(xml).toMatch(/Clause <\/w:t><\/w:r>(<\/w:ins>)?<w:r><w:fldChar w:fldCharType="begin"\/>/);
      expect(xml).toMatch(/w:fldCharType="separate"\/><\/w:r><w:r><w:t xml:space="preserve">4\.2<\/w:t><\/w:r><w:r><w:fldChar w:fldCharType="end"/);
      expect(doc.getParagraphs()[0]!.text).toBe("Clause 4.2 applies.");
    }
  });

  it("refuses an edit in a table of contents that spans paragraphs, through its hyperlinks", async () => {
    const body =
      p(`${begin("TOC \\o \"1-3\" \\h")}${field("HYPERLINK \\l \"_Toc1\"", "1. Definitions")}`) +
      p(field("HYPERLINK \\l \"_Toc2\"", "2. Payment")) +
      p(END) +
      p(t("2. Payment"));
    const inside = await apply(body, { type: "replace_text", target: "p1", find: "Payment", replace: "Fees" });
    expect(inside.error).toContain('p1: "2. Payment" is the result of a TOC field');
    // The heading after the table of contents is ordinary text
    expect((await apply(body, { type: "replace_text", target: "p3", find: "Payment", replace: "Fees" })).success).toBe(true);
  });

  it("allows a hyperlink's text and a form text field, whose results Word keeps", async () => {
    const body = p(`${t("See ")}${field("HYPERLINK \"https://example.com\"", "the terms page")}${t(".")}`) +
      p(`${t("Name: ")}${field("FORMTEXT", "Jane Roe")}`);
    expect((await apply(body, { type: "replace_text", target: "p0", find: "terms", replace: "pricing" })).success).toBe(true);
    expect((await apply(body, { type: "replace_text", target: "p1", find: "Jane Roe", replace: "John Roe" })).success).toBe(true);
  });

  it("refuses a cross-reference in a table cell (replace_cell_text)", async () => {
    const body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/>${CROSS_REFERENCE}</w:tc></w:tr></w:tbl>`;
    const r = await apply(body, { type: "replace_cell_text", target: "tbl0.r0.c0.p0", find: "4.2", replace: "5.1" });
    expect(r.error).toContain("REF field");
  });
});
