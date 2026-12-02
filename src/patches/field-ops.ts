/**
 * Text edits and Word field results.
 *
 * A field (`w:fldChar` begin, instruction, separate, result, end) shows a
 * result that Word works out again whenever it updates fields: a cross-
 * reference's clause number, a page number, a date, a table of contents. The
 * result is part of a paragraph's text, so a find can reach it, but an edit
 * there is lost at the next update. These edits are refused before anything
 * is written. A hyperlink's text and a legacy form text field are the
 * exceptions: Word keeps their result as typed.
 */

import type {
  NormalizedDocument,
  NormalizedParagraph,
  RunMapping,
  FXPNode,
  ReplaceTextPatch,
  InsertTextPatch,
  DeleteTextPatch,
  ReplaceCellTextPatch,
} from "../types.js";
import { getAttr, getChildren, getTagName, textElementContent } from "../xml/helpers.js";
import { findOccurrence, resolveRunRanges } from "../mapping/text-to-runs.js";
import { findPartRootForId } from "../normalizer/para-id.js";
import { stripFormattingMarkers } from "./markdown-parser.js";
import { findInsertTargetRun, resolveInsertPoint } from "./text-ops.js";
import { fieldBeginBefore, findRunParentChildren } from "./run-splitter.js";

/** Fields whose result is the author's text, which Word keeps when it updates fields. */
const KEPT_RESULT = /^\s*(HYPERLINK|FORMTEXT)\b/i;

/** Raised when a text edit would change a field result. */
export class FieldEditError extends Error {}

interface OpenField {
  instruction: string;
  inResult: boolean;
}

/** The instruction of the field whose result `stack` is in, or undefined when the text is not a result Word recalculates. */
function recalculatedField(stack: OpenField[]): string | undefined {
  for (let i = stack.length - 1; i >= 0; i--) {
    const field = stack[i]!;
    if (!field.inResult) return undefined; // text of an instruction, not shown
    if (!KEPT_RESULT.test(field.instruction)) return field.instruction.trim();
  }
  return undefined;
}

/**
 * The runs of `para`'s part that show a recalculated field result, each with
 * the field's instruction. The whole part is walked in order, because a field
 * may begin in an earlier paragraph (a table of contents spans many).
 */
export function fieldResultRuns(doc: NormalizedDocument, para: NormalizedParagraph): Map<FXPNode, string> {
  const found = new Map<FXPNode, string>();
  const stack: OpenField[] = [];
  const visitRun = (run: FXPNode): void => {
    for (const child of getChildren(run)) {
      const tag = getTagName(child);
      if (tag === "w:fldChar") {
        const kind = getAttr(child, "w:fldCharType");
        if (kind === "begin") stack.push({ instruction: "", inResult: false });
        else if (kind === "separate" && stack.length > 0) stack[stack.length - 1]!.inResult = true;
        else if (kind === "end") stack.pop();
      } else if (tag === "w:instrText") {
        const top = stack[stack.length - 1];
        if (top && !top.inResult) top.instruction += textElementContent(child, "w:instrText");
      } else if (tag !== "w:rPr") {
        const field = recalculatedField(stack);
        if (field !== undefined) found.set(run, field);
      }
    }
  };
  const walk = (nodes: FXPNode[]): void => {
    for (const node of nodes) {
      const tag = getTagName(node);
      if (tag === "w:r") visitRun(node);
      else if (tag !== undefined) walk(getChildren(node));
    }
  };
  const root = findPartRootForId(doc, para.id);
  if (root) walk(getChildren(root));
  return found;
}

/** The paragraph text of the field result around a run, for the error message. */
function shownText(para: NormalizedParagraph, runs: Map<FXPNode, string>, at: RunMapping): string {
  const i = para.runs.indexOf(at);
  let first = i;
  let last = i;
  while (first > 0 && runs.has(para.runs[first - 1]!.xmlRef)) first--;
  while (last < para.runs.length - 1 && runs.has(para.runs[last + 1]!.xmlRef)) last++;
  return para.text.slice(para.runs[first]!.startOffset, para.runs[last]!.endOffset);
}

function refuse(para: NormalizedParagraph, runs: Map<FXPNode, string>, at: RunMapping): never {
  const field = runs.get(at.xmlRef)!;
  const type = field.split(/\s+/)[0]!.toUpperCase();
  throw new FieldEditError(
    `${para.id}: "${shownText(para, runs, at)}" is the result of a ${type} field (${field}). ` +
      `Word works it out again when fields update, so an edit there would be lost. ` +
      `Change the text the field points to, or update the fields; edit only the text around the field.`,
  );
}

/**
 * Refuse a text patch that would change a recalculated field result: a
 * replacement or deletion that covers part of one, or an insertion that would
 * land inside one (after the last character of a result, the inserted run
 * joins the result). An insertion at the start of a result goes before the
 * field instead, when the field begins in the same paragraph.
 */
export function checkFieldResults(
  doc: NormalizedDocument,
  para: NormalizedParagraph,
  patch: ReplaceTextPatch | InsertTextPatch | DeleteTextPatch | ReplaceCellTextPatch,
  markers: boolean,
): void {
  if (para.runs.length === 0) return;
  const runs = fieldResultRuns(doc, para);
  if (runs.size === 0) return;

  if (patch.type === "insert_text") {
    const point = resolveInsertPoint(para, patch, markers);
    if (!point) return;
    const target = findInsertTargetRun(para, point.offset, point.side);
    if (!target || !runs.has(target.xmlRef)) return;
    // At the start of a result whose field begins in this paragraph, the text goes before the field
    const children = point.offset === target.startOffset ? findRunParentChildren(para.xmlRef, target.xmlRef) : undefined;
    if (children && fieldBeginBefore(children, target.xmlRef) !== undefined) return;
    refuse(para, runs, target);
    return;
  }
  const find = stripFormattingMarkers(patch.find, markers);
  if (find.length === 0) return;
  const start = findOccurrence(para.text, find, patch.occurrence ?? 1);
  if (start === -1) return;
  for (const { run } of resolveRunRanges(para.runs, start, start + find.length)) {
    if (runs.has(run.xmlRef)) refuse(para, runs, run);
  }
}
