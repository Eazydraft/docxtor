/**
 * List tracked changes grouped the way a reviewer reads them: a deletion
 * directly followed by an insertion is one replacement, with both w:ids. Each
 * change is one author's, also where one edited what another had inserted.
 */

import type { Docxtor, FXPNode } from "../src/index.js";
import { getAttr, getChildren, getTagName, unescapeXmlText } from "../src/xml/helpers.js";
import { allParagraphs } from "./paragraphs.js";

export interface Change {
  /** 1-based, in document order. */
  n: number;
  paragraph: string;
  kind: "insertion" | "deletion" | "replacement" | "formatting" | "paragraph" | "other";
  ids: string[];
  authors: string[];
  date: string;
  deleted: string;
  inserted: string;
  /** The paragraph with this change marked as [-old-][+new+] and other changes applied as current text. */
  context: string;
}

const TEXT_REV = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);
const PROP_CHANGE = /^w:\w+PrChange$/;
/** Elements that sit between runs without breaking a change apart. */
const TRANSPARENT = new Set([
  "w:bookmarkStart", "w:bookmarkEnd", "w:proofErr", "w:commentRangeStart", "w:commentRangeEnd",
  "w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart", "w:moveToRangeEnd", "w:pPr",
]);

function runText(run: FXPNode): string {
  let s = "";
  for (const c of getChildren(run)) {
    const tag = getTagName(c);
    if (tag === "w:t" || tag === "w:delText") {
      for (const t of getChildren(c)) if (t["#text"] !== undefined) s += unescapeXmlText(String(t["#text"]));
    } else if (tag === "w:tab" || tag === "w:ptab") s += "\t";
    else if (tag === "w:br" || tag === "w:cr") s += "\n";
    else if (tag === "w:noBreakHyphen") s += "-";
  }
  return s;
}

function textOf(node: FXPNode): string {
  const tag = getTagName(node);
  if (tag === "w:r") return runText(node);
  return getChildren(node).map((c) => textOf(c)).join("");
}

/** A run's property change, if any. */
function runPropChange(run: FXPNode): FXPNode | undefined {
  const rPr = getChildren(run).find((c) => getTagName(c) === "w:rPr");
  return rPr ? getChildren(rPr).find((c) => getTagName(c) === "w:rPrChange") : undefined;
}

/**
 * A stretch of paragraph text and the changes it is part of. Text can be in
 * two at once: inserted by one author and struck out by another.
 */
interface Piece {
  text: string;
  ins?: FXPNode;
  del?: FXPNode;
  fmt?: FXPNode;
}

function pieces(children: FXPNode[], out: Piece[], within: Pick<Piece, "ins" | "del"> = {}): void {
  for (const c of children) {
    const tag = getTagName(c);
    if (!tag || TRANSPARENT.has(tag)) continue;
    const side = tag === "w:ins" || tag === "w:moveTo" ? "ins" : tag === "w:del" || tag === "w:moveFrom" ? "del" : undefined;
    if (side) {
      const from = out.length;
      pieces(getChildren(c), out, { ...within, [side]: c });
      // A change with no text in it is still a change
      if (out.length === from) out.push({ text: "", ...within, [side]: c });
    } else if (tag === "w:r") {
      const fmt = within.ins || within.del ? undefined : runPropChange(c);
      out.push({ text: runText(c), ...within, ...(fmt ? { fmt } : {}) });
    } else if (tag === "w:hyperlink" || tag === "w:smartTag" || tag === "w:sdt" || tag === "w:sdtContent" || tag === "w:fldSimple") {
      pieces(getChildren(c), out, within);
    }
  }
}

/** What `author` did to a piece. `undone`: they inserted the words and then struck them out again. */
function changeBy(p: Piece, author: string): "ins" | "del" | "undone" | undefined {
  const inserted = p.ins && meta(p.ins).author === author;
  const deleted = p.del && meta(p.del).author === author;
  return inserted && deleted ? "undone" : deleted ? "del" : inserted ? "ins" : undefined;
}

function meta(node: FXPNode): { id?: string; author: string; date: string } {
  return { id: getAttr(node, "w:id"), author: getAttr(node, "w:author") ?? "", date: getAttr(node, "w:date") ?? "" };
}

export function listChanges(doc: Docxtor): Change[] {
  const changes: Change[] = [];
  const seen = new Set<FXPNode>();

  for (const { para } of allParagraphs(doc)) {
    const all: Piece[] = [];
    pieces(getChildren(para.xmlRef), all);
    // Runs with no text (formatting-only runs, field chars) don't separate a deletion from its insertion.
    const ps = all.filter((p) => p.ins || p.del || p.fmt || p.text !== "");
    const current = (list: Piece[]): string => list.filter((p) => !p.del).map((p) => p.text).join("");

    // One author's neighbouring insertions and deletions are one change. Each author's changes are
    // listed apart, so the ids of one never resolve another's.
    const groups: { author: string; members: number[] }[] = [];
    const authors = new Set(ps.flatMap((p) => [p.ins, p.del]).filter((n) => n !== undefined).map((n) => meta(n).author));
    for (const author of authors) {
      let last: { author: string; members: number[] } | undefined;
      ps.forEach((p, i) => {
        const kind = changeBy(p, author);
        if (!kind) return;
        const end = last?.members.at(-1);
        // What may lie between: text another author inserted, or, between a deletion and an
        // insertion, whitespace ("[-Baa3-] [+Ba2+]").
        const gap = end === undefined ? [] : ps.slice(end + 1, i);
        const joins = end !== undefined && (gap.every((g) => g.ins)
          || (changeBy(ps[end]!, author) !== kind && gap.every((g) => !g.fmt && !g.del && g.text.trim() === "")));
        if (joins) last!.members.push(i);
        else groups.push((last = { author, members: [i] }));
      });
    }
    ps.forEach((p, i) => { if (p.fmt) groups.push({ author: meta(p.fmt).author, members: [i] }); });
    groups.sort((a, b) => a.members[0]! - b.members[0]!);

    for (const { author, members } of groups) {
      const from = members[0]!;
      const to = members.at(-1)!;
      const fmt = ps[from]!.fmt;
      const kindOf = (p: Piece): ReturnType<typeof changeBy> => (fmt ? undefined : changeBy(p, author));
      const nodes = new Set(fmt ? [fmt] : members.flatMap((i) => [ps[i]!.ins, ps[i]!.del]).filter((n) => n !== undefined && meta(n).author === author) as FXPNode[]);
      for (const n of nodes) seen.add(n);
      const metas = [...nodes].map(meta);
      const textOfKind = (kind: "ins" | "del" | "undone"): string => members.map((i) => ps[i]!).filter((p) => kindOf(p) === kind).map((p) => p.text).join("");
      const inserted = textOfKind("ins");
      // Words the author both added and struck out are no change to the document, unless they are all there is
      const onlyUndone = members.every((i) => kindOf(ps[i]!) === "undone");
      const deleted = textOfKind(onlyUndone ? "undone" : "del");
      let mid = "";
      let open: "ins" | "del" | undefined;
      for (const p of [...ps.slice(from, to + 1), undefined]) {
        const by = p && kindOf(p);
        if (by === "undone" && !onlyUndone) continue;
        const kind = by === "undone" ? "del" : by;
        if (kind !== open) mid += (open === "del" ? "-]" : open === "ins" ? "+]" : "") + (kind === "del" ? "[-" : kind === "ins" ? "[+" : "");
        open = kind;
        if (p && (kind || !p.del)) mid += p.text;
      }
      changes.push({
        n: 0,
        paragraph: para.id,
        kind: fmt ? "formatting" : deleted && inserted ? "replacement" : deleted ? "deletion" : "insertion",
        ids: metas.map((m) => m.id).filter((x): x is string => x !== undefined),
        authors: [author],
        date: metas[0]?.date ?? "",
        deleted,
        inserted: fmt ? ps[from]!.text : inserted,
        context: clip(current(ps.slice(0, from)), true) + (fmt ? `[fmt:${ps[from]!.text}]` : mid) + clip(current(ps.slice(to + 1)), false),
      });
    }

    // Paragraph-level marks: the paragraph mark (inserted/deleted paragraph) and pPrChange.
    const pPr = getChildren(para.xmlRef).find((c) => getTagName(c) === "w:pPr");
    if (pPr) {
      for (const c of getChildren(pPr)) {
        const tag = getTagName(c)!;
        if (tag === "w:rPr") {
          for (const m of getChildren(c)) {
            const mt = getTagName(m);
            if (mt === "w:ins" || mt === "w:del") {
              seen.add(m);
              const md = meta(m);
              // A wholly inserted or deleted paragraph: fold the mark into its text change.
              const kind = mt === "w:ins" ? "insertion" : "deletion";
              const own = changes.filter((c) => c.paragraph === para.id && c.kind !== "paragraph" && c.authors.includes(md.author));
              const hasCurrentText = ps.some((p) => !p.del && (kind === "deletion" || !p.ins) && p.text.length > 0);
              if (own.length === 1 && own[0]!.kind === kind && !hasCurrentText) {
                if (md.id) own[0]!.ids.push(md.id);
                own[0]!.kind = kind;
                own[0]!.context = `whole paragraph ${kind === "insertion" ? "inserted" : "deleted"}: ${own[0]!.context}`;
                continue;
              }
              changes.push({
                n: 0, paragraph: para.id, kind: "paragraph", ids: md.id ? [md.id] : [], authors: [md.author], date: md.date,
                deleted: "", inserted: "",
                context: `paragraph mark ${mt === "w:ins" ? "inserted" : "deleted"} (${mt === "w:ins" ? "new paragraph break" : "paragraph merged with the next"}): ${clip(para.text, false)}`,
              });
            } else if (mt === "w:rPrChange") seen.add(m);
          }
        } else if (PROP_CHANGE.test(tag)) {
          seen.add(c);
          const md = meta(c);
          changes.push({
            n: 0, paragraph: para.id, kind: "formatting", ids: md.id ? [md.id] : [], authors: [md.author], date: md.date,
            deleted: "", inserted: "", context: `paragraph properties changed: ${clip(para.text, false)}`,
          });
        }
      }
    }
  }

  // Anything else that carries a w:id and w:author (row/cell markers, section changes), in every part
  // the library resolves: body, headers, footers, footnotes, endnotes and comments.
  const xp = doc.getAST().xmlParts;
  const parts: [string, FXPNode[]][] = [["", xp.document]];
  for (const [path, nodes] of xp.headers) parts.push([`header ${path.replace(/^word\//, "")}`, nodes]);
  for (const [path, nodes] of xp.footers) parts.push([`footer ${path.replace(/^word\//, "")}`, nodes]);
  for (const key of ["footnotes", "endnotes", "comments"] as const) { const nodes = xp[key]; if (nodes) parts.push([key, nodes]); }
  let where = "";
  const walk = (nodes: FXPNode[]): void => {
    for (const n of nodes) {
      const tag = getTagName(n);
      if (!tag || tag === "#text") continue;
      if (!seen.has(n) && (TEXT_REV.has(tag) || PROP_CHANGE.test(tag) || tag === "w:cellIns" || tag === "w:cellDel" || tag === "w:cellMerge")
        && getAttr(n, "w:author") !== undefined && getAttr(n, "w:id") !== undefined) {
        seen.add(n);
        const md = meta(n);
        changes.push({
          n: 0, paragraph: "-", kind: "other", ids: [md.id!], authors: [md.author], date: md.date,
          deleted: "", inserted: "", context: `${where ? `${where}: ` : ""}${tag}${textOf(n) ? `: ${clip(textOf(n), false)}` : ""}`,
        });
        continue;
      }
      walk(getChildren(n));
    }
  };
  for (const [name, nodes] of parts) { where = name; walk(nodes); }

  changes.forEach((c, i) => (c.n = i + 1));
  return changes;
}

function clip(s: string, tail: boolean, width = 60): string {
  s = s.replace(/\s+/g, " ");
  if (s.length <= width) return s;
  return tail ? `…${s.slice(-width)}` : `${s.slice(0, width)}…`;
}

export function formatChanges(changes: Change[]): string {
  if (changes.length === 0) return "No tracked changes.";
  const lines = changes.map((c) => {
    const what =
      c.kind === "replacement" ? `replace "${c.deleted}" -> "${c.inserted}"`
      : c.kind === "deletion" ? `delete "${c.deleted}"`
      : c.kind === "insertion" ? `insert "${c.inserted}"`
      : c.kind === "formatting" ? `formatting${c.inserted ? ` of "${c.inserted}"` : ""}`
      : c.kind;
    return `#${c.n} [${c.paragraph}] ids=${c.ids.join(",")} by ${c.authors.join(", ")}: ${what}\n    ${c.context}`;
  });
  const authors = [...new Set(changes.flatMap((c) => c.authors))];
  return `${changes.length} change${changes.length === 1 ? "" : "s"} by ${authors.map((a) => `"${a}"`).join(", ")}\n${lines.join("\n")}`;
}
