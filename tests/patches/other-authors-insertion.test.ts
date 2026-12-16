/**
 * Tracked edits inside an insertion that another author has proposed and
 * nobody has accepted: the other side's words must stay in the document as
 * theirs, struck out by us, as Word records the same edit.
 */

import { describe, it, expect } from "vitest";
import { Docxtor, type Patch } from "../../src/index.js";
import { findChild, getAttr, getChildren, getRunText, getTagName, textElementContent } from "../../src/xml/helpers.js";
import type { FXPNode } from "../../src/types.js";
import { createBodyDocx } from "../fixtures/create-docx.js";

const US = { trackRevisions: true, revisionAuthor: "Us", revisionDate: "2026-12-16T00:00:00Z" };
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const del = (id: number, text: string): string =>
  `<w:del w:id="${id}" w:author="Them" w:date="2026-12-01T00:00:00Z"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const ins = (id: number, author: string, ...texts: string[]): string =>
  `<w:ins w:id="${id}" w:author="${author}" w:date="2026-12-01T00:00:00Z">${texts.map(run).join("")}</w:ins>`;

/**
 * The first paragraph as text with its tracked changes:
 * `the {-Them:three-}{+Them:one+} years`. Neighbouring insertions by one
 * author read as one, however many elements they are split into.
 */
function shape(doc: Docxtor): string {
  const read = (nodes: FXPNode[]): string => {
    let text = "";
    let open: string | undefined;
    for (const n of nodes) {
      const tag = getTagName(n);
      const inserted = tag === "w:ins" ? getAttr(n, "w:author") : undefined;
      if (open !== inserted) {
        if (open !== undefined) text += "+}";
        if (inserted !== undefined) text += `{+${inserted}:`;
        open = inserted;
      }
      const deleted = findChild(n, "w:delText");
      if (tag === "w:ins") text += read(getChildren(n));
      else if (tag === "w:del") text += `{-${getAttr(n, "w:author")}:${read(getChildren(n))}-}`;
      else if (tag === "w:r") text += deleted ? textElementContent(deleted, "w:delText") : getRunText(n);
    }
    return open !== undefined ? `${text}+}` : text;
  };
  return read(getChildren(doc.getParagraphs()[0]!.xmlRef));
}

async function edit(paragraph: string, ...patches: Patch[]): Promise<Docxtor> {
  const doc = await Docxtor.load(await createBodyDocx(`<w:p>${paragraph}</w:p>`));
  const before = shape(doc);
  for (const r of doc.applyPatches(patches, US)) expect(r.error).toBeUndefined();

  // Whatever we did, rejecting our changes alone gives their draft back
  const undone = await Docxtor.load(await doc.toBuffer());
  undone.rejectAllRevisions({ authors: ["Us"] });
  expect(shape(undone)).toBe(before);

  const ids = [...doc.toString().matchAll(/<w:(?:ins|del) [^>]*w:id="(\d+)"/g)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
  return doc;
}

const replace = (find: string, text: string): Patch => ({ type: "replace_text", target: "p0", find, replace: text });

describe("a tracked edit of another author's insertion", () => {
  const TERM = run("falling ") + del(1, "three (3) years") + ins(2, "Them", "one (1) year") + run(" from today.");

  it("replace: their words stay, struck out by us, and ours follow", async () => {
    const doc = await edit(TERM, replace("one (1) year", "two (2) years"));
    expect(shape(doc)).toBe("falling {-Them:three (3) years-}{+Them:{-Us:one (1) year-}+}{+Us:two (2) years+} from today.");
    expect(doc.getParagraphs()[0]!.text).toBe("falling two (2) years from today.");
  });

  it("replace in the middle: both ends of their insertion stay theirs", async () => {
    const doc = await edit(ins(2, "Them", "within ten business days"), replace("ten", "five"));
    expect(shape(doc)).toBe("{+Them:within {-Us:ten-}+}{+Us:five+}{+Them: business days+}");
  });

  it("delete_text marks the words deleted instead of erasing them", async () => {
    const doc = await edit(ins(2, "Them", "to potential participants"), { type: "delete_text", target: "p0", find: "potential " });
    expect(shape(doc)).toBe("{+Them:to {-Us:potential -}participants+}");
  });

  it("replace across several of their insertions and plain text: our words come after all that is struck out", async () => {
    const doc = await edit(
      run("use ") + ins(2, "Them", "reasonable ") + ins(3, "Them", "commercial ") + run("efforts to comply"),
      replace("reasonable commercial efforts", "best endeavours"),
    );
    expect(shape(doc)).toBe("use {+Them:{-Us:reasonable -}{-Us:commercial -}+}{-Us:efforts-}{+Us:best endeavours+} to comply");
  });

  it("replace: text they had already struck out in between does not cut the passage in two", async () => {
    const inside = `<w:ins w:id="4" w:author="Them" w:date="2026-12-01T00:00:00Z">${del(3, "old ")}${run("car")}</w:ins>`;
    const nested = await edit(ins(2, "Them", "red ") + inside + run(" end"), replace("red car", "bus"));
    expect(shape(nested)).toBe("{+Them:{-Us:red -}{-Them:old -}{-Us:car-}+}{+Us:bus+} end");
    const beside = await edit(ins(2, "Them", "red ") + del(3, "old ") + ins(4, "Them", "car") + run(" end"), replace("red car", "bus"));
    expect(shape(beside)).toBe("{+Them:{-Us:red -}+}{-Them:old -}{+Them:{-Us:car-}+}{+Us:bus+} end");
    // Their deletion after the passage is not part of it
    const after = await edit(ins(2, "Them", "red car") + del(3, " old") + run(" end"), replace("red car", "bus"));
    expect(shape(after)).toBe("{+Them:{-Us:red car-}+}{+Us:bus+}{-Them: old-} end");
  });

  it("insert_text at the start, inside and at the end is ours, beside their insertion and not in it", async () => {
    const text = ins(2, "Them", "may disclose to participants.");
    const at = (patch: object): Promise<Docxtor> => edit(text, { type: "insert_text", target: "p0", ...patch } as Patch);
    expect(shape(await at({ position: "start", text: "Bidder " }))).toBe("{+Us:Bidder +}{+Them:may disclose to participants.+}");
    expect(shape(await at({ position: "after", anchor: "disclose", text: " it" }))).toBe("{+Them:may disclose+}{+Us: it+}{+Them: to participants.+}");
    expect(shape(await at({ position: "end", text: " See 2.1." }))).toBe("{+Them:may disclose to participants.+}{+Us: See 2.1.+}");
  });

  it("remove_list_item strikes out their words too", async () => {
    const doc = await Docxtor.load(await createBodyDocx(
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run("Item ")}${ins(2, "Them", "one")}</w:p><w:p/>`));
    const [r] = doc.applyPatches([{ type: "remove_list_item", target: "p0" }], US);
    expect(r!.error).toBeUndefined();
    expect(shape(doc)).toBe("{-Us:Item -}{+Them:{-Us:one-}+}");
  });

  it("a second edit of our own words does not touch theirs", async () => {
    const doc = await edit(TERM, replace("one (1) year", "two (2) years"), replace("two (2)", "four (4)"));
    expect(shape(doc)).toBe("falling {-Them:three (3) years-}{+Them:{-Us:one (1) year-}+}{+Us:four (4) years+} from today.");
  });
});

describe("a tracked edit of our own insertion", () => {
  it("replaces the words in place, also when they fill the whole insertion in several runs", async () => {
    const doc = await Docxtor.load(await createBodyDocx(`<w:p>${run("Fee: ")}${ins(2, "Us", "INR ", "500")}${run(".")}</w:p>`));
    const [r] = doc.applyPatches([replace("INR 500", "INR 750")], US);
    expect(r!.error).toBeUndefined();
    expect(shape(doc)).toBe("Fee: {+Us:INR 750+}.");
  });

  it("keeps the new words when the match starts in plain text and takes in the whole insertion", async () => {
    const doc = await Docxtor.load(await createBodyDocx(`<w:p>${run("Fee: INR ")}${ins(2, "Us", "500", " only")}${run(".")}</w:p>`));
    doc.applyPatches([replace("INR 500 only", "USD 10")], US);
    expect(shape(doc)).toBe("Fee: {-Us:INR -}{+Us:USD 10+}.");
    expect(doc.getParagraphs()[0]!.text).toBe("Fee: USD 10.");
  });

  it("leaves no empty insertion behind a deletion, and joins inserted text to it", async () => {
    const doc = await Docxtor.load(await createBodyDocx(`<w:p>${run("Fee: ")}${ins(2, "Us", "INR ", "500")}${run(".")}</w:p>`));
    doc.applyPatches([{ type: "insert_text", target: "p0", position: "after", anchor: "500", text: " only" }], US);
    expect(shape(doc)).toBe("Fee: {+Us:INR 500 only+}.");
    doc.applyPatches([{ type: "delete_text", target: "p0", find: "INR 500 only" }], US);
    expect(shape(doc)).toBe("Fee: .");
  });
});

describe("a value that is not text, from untyped JSON", () => {
  it("is written as text, as before, and loses nothing", async () => {
    const doc = await Docxtor.load(await createBodyDocx(`<w:p>${run("Fees apply.")}</w:p>`));
    const results = doc.applyPatches([
      { type: "apply_formatting", target: "p0", formatting: { underline: true, color: 123456 } } as unknown as Patch,
      replace("Fees", "Costs"),
    ], { ...US, revisionAuthor: 42 as unknown as string });
    expect(results.map((r) => r.error)).toEqual([undefined, undefined]);
    expect(doc.getParagraphs()[0]!.text).toBe("Costs apply.");
    expect(doc.toString()).toContain(`<w:color w:val="123456"/>`);
  });
});

describe("a name with XML special characters", () => {
  const NAME = `TT&A <"Delhi"> O'Neil`;

  it("is written escaped, read back as typed, and matched as the same author", async () => {
    const doc = await Docxtor.load(await createBodyDocx(`<w:p>${run("Fees apply.")}</w:p>`));
    const opts = { ...US, revisionAuthor: NAME };
    doc.applyPatches([replace("Fees", "Costs"), { type: "add_comment", target: "p0", text: "Note", find: "apply" }], opts);

    const saved = await Docxtor.load(await doc.toBuffer());
    expect(saved.toString()).toMatch(/w:author="TT&amp;A &lt;&quot;Delhi&quot;&gt; O(?:'|&apos;)Neil"/);
    expect(new Set(saved.getParagraphs()[0]!.revisions!.map((r) => r.author))).toEqual(new Set([NAME]));
    // The same author edits again: their own insertion is changed in place
    saved.applyPatches([replace("Costs", "Charges")], opts);
    expect(saved.toString()).not.toContain("Costs");
    expect(saved.rejectAllRevisions({ authors: [NAME] }).rejected).toBeGreaterThan(0);
    expect(saved.getParagraphs()[0]!.text).toBe("Fees apply.");
  });
});
