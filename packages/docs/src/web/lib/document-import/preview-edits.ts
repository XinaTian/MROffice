/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { Editor, JSONContent } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { TextSelection } from "@tiptap/pm/state";
import { Transform } from "@tiptap/pm/transform";

import { MRNOTE_BLOCK_ID_ATTR, MRNOTE_SOURCE_ATTR } from "@mrnote/core/web/components/console/editor/native-document/blockIds.ts";
import { isContinuationTail, mergeSplitContinuationsJson } from "@mrnote/core/web/components/console/editor/native-document/paged/blockSplitting.ts";
import { PAGE_BLOCK_NODE } from "@mrnote/core/web/components/console/editor/native-document/paged/paginationProjectionKeys.ts";

export { PAGE_HYDRATED_ATTRIBUTE } from "./page-hydrated";

/** Marks the page edit that carries a preview's edits. */
export const PREVIEW_EDITS_META = "mrnotePreviewEdits";

const IDENTITY_ATTRS = new Set([MRNOTE_BLOCK_ID_ATTR, MRNOTE_SOURCE_ATTR]);

/** The body's blocks of a document JSON: page sheets unwrapped, a block a page
 * split cut joined again, the notes list left out. */
export function previewBodyBlocks(doc: JSONContent | null | undefined): JSONContent[] {
  const out: JSONContent[] = [];
  for (const node of (doc ? mergeSplitContinuationsJson(doc) : doc)?.content ?? []) {
    if (node.type === PAGE_BLOCK_NODE) out.push(...(node.content ?? []));
    else if (node.type !== "footnoteList") out.push(node);
  }
  return out;
}
















export function previewCaretBlock(
  doc: ProseMirrorNode,
  pos: number,
  edits?: readonly PreviewEdit[] | null,
  /** The first pages as read (the plan's blocks), to place a caret in a block the author did not change. */
  initial?: readonly JSONContent[] | null,
): { at: number; offset: number } | null {
  const body: { node: ProseMirrorNode; at: number }[] = [];
  const take = (node: ProseMirrorNode, at: number) => {
    if (node.type.name !== "footnoteList") body.push({ node, at });
  };
  doc.forEach((node, offset) => {
    if (node.type.name === PAGE_BLOCK_NODE) node.forEach((child, childOffset) => take(child, offset + 1 + childOffset));
    else take(node, offset);
  });
  const continues = (node: ProseMirrorNode) => node.attrs?.pageSplitContinues === true;
  const continuation = (node: ProseMirrorNode) => node.attrs?.pageSplitContinuation === true;
  const holder = body.findIndex((entry) => pos > entry.at && pos < entry.at + entry.node.nodeSize);
  if (holder < 0) return null;
  const cutBefore = body.findIndex((entry) => Boolean(entry.node.attrs?.pageSplitContinues || entry.node.attrs?.pageSplitContinuation));
  // Counted as they stand only while the first pages as read have the caret's
  // block at that count -- the block the author changed there, or one reading
  // the same. The first pages' editor can hold a block more or less than was
  // read (one it cut or joined by itself, which is never planned): the count
  // is then one off, and the caret is placed by its block's words as after a
  
  // stood where 55 were read, the caret counted as block 24 was the author's
  // block 23, and the 76 keys typed on after the hand-over went into the next
  // paragraph at the right offset).
  const uncut = cutBefore < 0 || cutBefore > holder;
  if (uncut && !edits?.length && !initial) return { at: holder, offset: pos - body[holder]!.at };
  // The caret's block: itself, or the pieces of the cut block it is one of.
  let first = holder;
  let last = holder;
  const own = body[holder]!.node;
  if (continues(own) || continuation(own)) {
    while (first > 0 && continuation(body[first]!.node) && continues(body[first - 1]!.node) && body[first - 1]!.node.type === own.type) first -= 1;
    while (last < body.length - 1 && continues(body[last]!.node) && continuation(body[last + 1]!.node) && body[last + 1]!.node.type === own.type) last += 1;
  }
  const pieces = body.slice(first, last + 1);
  const words = pieces.map((entry) => textOfJson(entry.node.toJSON() as JSONContent)).join("");
  const size = pieces.reduce((sum, entry) => sum + entry.node.content.size, 0);
  // The plan's block it is: read as the pieces together read, and as long as
  // they are (a cut that took a separator, or joined two rows in one, is not
  // counted through).
  const same = (node: JSONContent | undefined): boolean => {
    if (!node || node.type !== own.type.name || textOfJson(node) !== words) return false;
    if (pieces.length === 1) return true;
    try {
      return doc.type.schema.nodeFromJSON(node).content.size === size;
    } catch {
      return false;
    }
  };
  let offset = pos - body[holder]!.at;
  for (let index = first; index < holder; index += 1) offset += body[index]!.node.content.size;
  if (uncut) {
    const here = (edits ?? []).filter((edit) => edit.kind !== "insert" && edit.at === holder);
    const stands = here.length
      ? here.length === 1 && here[0]!.kind === "change" && same(here[0]!.node)
      : initial
        ? same(initial[holder])
        : !(edits ?? []).some((edit) => edit.kind === "change" && same(edit.node));
    if (stands) return { at: holder, offset };
  }
  // One of the blocks the author changed -- the one their caret is in, however
  // many they changed (the caret follows their last change).
  const changed = (edits ?? []).filter((edit) => edit.kind === "change" && same(edit.node));
  if (changed.length === 1) return { at: (changed[0] as { at: number }).at, offset };
  if (changed.length > 1 || !initial) return null;
  // A block they did not change: the only one of the first pages as read with these words.
  const read: number[] = [];
  initial.forEach((node, at) => {
    if (same(node)) read.push(at);
  });
  if (read.length !== 1) return null;
  const at = read[0]!;
  if ((edits ?? []).some((edit) => edit.kind !== "insert" && edit.at === at)) return null;
  return { at, offset };
}

/** A block as the author sees it: its ids are the editor's, not something they edit. */
function keyOf(node: JSONContent): string {
  return JSON.stringify(node, (key, value) => (IDENTITY_ATTRS.has(key) ? undefined : value));
}

/** A block as the author's touches name it: its kind and words (the plan's
 * blocks pass through the split cut's joining, whose JSON is not the editor's). */
function touchKey(type: string | undefined, text: string): string {
  return `${type ?? ""}|${text}`;
}









export function touchedBlockKeys(doc: ProseMirrorNode, ranges: readonly (readonly [number, number])[]): Set<string> {
  const keys = new Set<string>();
  const size = doc.content.size;
  for (const [a, b] of ranges) {
    const from = Math.max(0, Math.min(a, size));
    const to = Math.max(from, Math.min(Math.max(b, a + 1), size));
    if (to <= from) continue;
    doc.nodesBetween(from, to, (node, _pos, parent) => {
      if (parent === doc && node.type.name === PAGE_BLOCK_NODE) return true;
      if (parent === doc || parent?.type.name === PAGE_BLOCK_NODE) {
        // Read as the plan reads its blocks (textOfJson): a leaf whose schema
        // gives it words of its own (leafText) read otherwise here, and the
        // block the author typed in was not known as theirs.
        keys.add(touchKey(node.type.name, textOfJson(node.toJSON() as JSONContent)));
        return false;
      }
      return false;
    });
  }
  return keys;
}







export function touchedWordsNotIn(initial: readonly JSONContent[], touched: ReadonlySet<string>): string {
  if (touched.size === 0) return "";
  const before = new Set(initial.map((node) => touchKey(node.type, textOfJson(node))));
  const lines: string[] = [];
  for (const key of touched) {
    if (before.has(key)) continue;
    const text = key.slice(key.indexOf("|") + 1);
    if (text.trim()) lines.push(text);
  }
  return lines.join("\n\n");
}











export function authorsEdits(edits: readonly PreviewEdit[], touched: ReadonlySet<string>, removedBlocks: boolean): PreviewEdit[] {
  const kept: PreviewEdit[] = [];
  for (const edit of edits) {
    if (edit.kind === "change") {
      if (touched.has(touchKey(edit.node.type, textOfJson(edit.node)))) kept.push(edit);
    } else if (edit.kind === "insert") {
      const nodes = edit.nodes.filter((node) => touched.has(touchKey(node.type, textOfJson(node))));
      if (nodes.length) kept.push({ ...edit, nodes });
    } else if (removedBlocks) {
      kept.push(edit);
    }
  }
  return kept;
}










export function authorsBlocksAlone(
  edits: readonly PreviewEdit[],
  touched: ReadonlySet<string>,
  initial: readonly JSONContent[],
): PreviewEdit[] {
  const pick = (theirs: (node: JSONContent) => boolean): PreviewEdit[] => {
    const kept: PreviewEdit[] = [];
    for (const edit of edits) {
      if (edit.kind === "change") {
        if (theirs(edit.node)) kept.push(edit);
      } else if (edit.kind === "insert") {
        const nodes = edit.nodes.filter(theirs);
        if (nodes.length) kept.push({ ...edit, nodes });
      }
    }
    return kept;
  };
  const whole = pick((node) => touched.has(touchKey(node.type, textOfJson(node))));
  if (whole.length) return whole;
  // A touched block that reads as it did is no piece of their typing.
  const before = new Set(initial.map((node) => touchKey(node.type, textOfJson(node))));
  const pieces = Array.from(touched)
    .filter((key) => !before.has(key))
    .map((key) => ({ type: key.slice(0, key.indexOf("|")), text: key.slice(key.indexOf("|") + 1) }))
    .filter((piece) => piece.text.trim().length >= 3);
  if (!pieces.length) return [];
  return pick((node) => {
    const text = textOfJson(node);
    return pieces.some((piece) => piece.type === (node.type ?? "") && text.includes(piece.text));
  });
}

function textOfJson(node: JSONContent): string {
  if (typeof node.text === "string") return node.text;
  return (node.content ?? []).map(textOfJson).join("");
}

function sameText(a: string, b: string): boolean {
  return a.replace(/\s+/g, " ").trim() === b.replace(/\s+/g, " ").trim();
}

export type PreviewEdit =
  /** The block at `at` (in the first pages as read) becomes `node`. */
  | { readonly kind: "change"; readonly at: number; readonly node: JSONContent }
  /** `nodes` come in after the block at `after` (-1: before the first). */
  | { readonly kind: "insert"; readonly after: number; readonly nodes: readonly JSONContent[] }
  /** The block at `at` goes. */
  | { readonly kind: "delete"; readonly at: number };

/**
 * The edits that make `edited` of `initial` (both the preview's body blocks),
 * block by block: the longest run of untouched blocks is kept, and between
 * two kept blocks the removed ones are changed into the added ones in order,
 * the rest removed or added.
 */
export function planPreviewEdits(initial: readonly JSONContent[], edited: readonly JSONContent[]): PreviewEdit[] {
  const a = initial.map(keyOf);
  const b = edited.map(keyOf);
  // Longest common subsequence over block keys (the first pages: a few hundred blocks at most).
  const rows = a.length + 1;
  const cols = b.length + 1;
  const table = new Uint32Array(rows * cols);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      table[i * cols + j] = a[i] === b[j] ? table[(i + 1) * cols + j + 1]! + 1 : Math.max(table[(i + 1) * cols + j]!, table[i * cols + j + 1]!);
    }
  }
  const edits: PreviewEdit[] = [];
  let i = 0;
  let j = 0;
  const flush = (removed: number[], added: JSONContent[]) => {
    const paired = Math.min(removed.length, added.length);
    for (let k = 0; k < paired; k += 1) edits.push({ kind: "change", at: removed[k]!, node: added[k]! });
    for (let k = paired; k < removed.length; k += 1) edits.push({ kind: "delete", at: removed[k]! });
    if (added.length > paired) {
      const after = paired > 0 ? removed[paired - 1]! : (removed.length > 0 ? removed[0]! - 1 : i - 1);
      edits.push({ kind: "insert", after, nodes: added.slice(paired) });
    }
  };
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) {
      i += 1;
      j += 1;
      continue;
    }
    const removed: number[] = [];
    const added: JSONContent[] = [];
    const start = i;
    while (i < a.length || j < b.length) {
      if (i < a.length && j < b.length && a[i] === b[j]) break;
      if (j >= b.length || (i < a.length && table[(i + 1) * cols + j]! >= table[i * cols + j + 1]!)) {
        removed.push(i);
        i += 1;
      } else {
        added.push(edited[j]!);
        j += 1;
      }
    }
    const before = i;
    i = start;
    flush(removed, added);
    i = before;
  }
  return edits;
}

/** What the author typed, as plain text, block by block: offered to copy when it cannot be placed. */
export function previewEditsText(edits: readonly PreviewEdit[]): string {
  const lines: string[] = [];
  for (const edit of edits) {
    if (edit.kind === "change") lines.push(textOfJson(edit.node));
    else if (edit.kind === "insert") lines.push(...edit.nodes.map(textOfJson));
  }
  return lines.filter((line) => line.trim()).join("\n\n");
}

interface PageBlock {
  /** Its first fragment (the whole block unless a page split cut it). */
  readonly node: ProseMirrorNode;
  readonly pos: number;
  /** Where its last fragment ends. */
  readonly end: number;
  readonly text: string;
}

/** The page's body blocks, a block a page split cut taken whole (its fragments
 * may sit on two sheets). */
function pageBodyBlocks(editor: Editor): PageBlock[] {
  const out: PageBlock[] = [];
  const add = (node: ProseMirrorNode, pos: number) => {
    const last = out[out.length - 1];
    if (last && isContinuationTail(node)) {
      out[out.length - 1] = { ...last, end: pos + node.nodeSize, text: last.text + node.textContent };
      return;
    }
    out.push({ node, pos, end: pos + node.nodeSize, text: node.textContent });
  };
  editor.state.doc.forEach((node, offset) => {
    if (node.type.name === PAGE_BLOCK_NODE) node.forEach((child, childOffset) => add(child, offset + 1 + childOffset));
    else if (node.type.name !== "footnoteList") add(node, offset);
  });
  return out;
}

function withoutIdentity(attrs: Record<string, unknown> | undefined): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(attrs ?? {})) if (!IDENTITY_ATTRS.has(key)) out[key] = value;
  return out;
}

/** A block the author added: new to the page, so its ids are drawn by the page's editor. */
function freshJson(node: JSONContent): JSONContent {
  const attrs = node.attrs ? withoutIdentity(node.attrs) : undefined;
  return {
    ...node,
    ...(attrs ? { attrs } : {}),
    ...(node.content ? { content: node.content.map(freshJson) } : {}),
  };
}

export type PreviewEditsOutcome =
  /** Made in the page, in one edit. */
  | "applied"
  /** The page does not hold every block the edits need yet (a later part still being read). */
  | "wait"
  /** A block the edits need is not the same block in the page: nothing was made. */
  | "refused";

function alignKey(type: string | undefined, text: string): string {
  return `${type ?? ""}|${text.replace(/\s+/g, " ").trim().slice(0, 240)}`;
}

/**
 * Which page block each block of the preview's first pages is: the two
 * readings' blocks paired by kind and words, in order (longest common run),
 * so a block one reading has and the other does not (a reading of the first
 * pages alone differs from the whole file's here and there) shifts nothing.
 * Only the page's leading blocks are looked at.
 */
function alignToPage(initial: readonly JSONContent[], blocks: readonly PageBlock[]): Map<number, number> {
  const a = initial.map((node) => alignKey(node.type, textOfJson(node)));
  const b = blocks.slice(0, a.length * 2 + 64).map((block) => alignKey(block.node.type.name, block.text));
  const cols = b.length + 1;
  const table = new Uint32Array((a.length + 1) * cols);
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      table[i * cols + j] = a[i] === b[j] ? table[(i + 1) * cols + j + 1]! + 1 : Math.max(table[(i + 1) * cols + j]!, table[i * cols + j + 1]!);
    }
  }
  const pairs = new Map<number, number>();
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) {
      pairs.set(i, j);
      i += 1;
      j += 1;
    } else if (table[(i + 1) * cols + j]! >= table[i * cols + j + 1]!) {
      i += 1;
    } else {
      j += 1;
    }
  }
  return pairs;
}

/**
 * Pages a first-pages preview's edits are being handed over to
 * (DocxFirstPagesPreview's hand-over, by page id, counted). The page's own
 * type-ahead (NoteEditor: the keys its window held while it opened) waits for
 * them: a held key typed into the page first changed the block the preview's
 * edits were planned against, and the hand-over refused them all (R507-D23,
 * sp41: the cover table read "⑲D1.3…" in the page, "D1.3…" in the preview;
 * ①–⑱ given back). The preview's edits go in first, its caret placed, and the
 * held keys after them. ``window.__docsPreviewHandOverFirstOff``: as before.
 */
const handOversPending = new Map<string, number>();

export function notePreviewHandOver(pageId: string, pending: boolean): void {
  const count = (handOversPending.get(pageId) ?? 0) + (pending ? 1 : -1);
  if (count > 0) handOversPending.set(pageId, count);
  else handOversPending.delete(pageId);
}

export function previewHandOverPending(pageId: string | null | undefined): boolean {
  if (!pageId || !handOversPending.has(pageId)) return false;
  try {
    return (window as Window & { __docsPreviewHandOverFirstOff?: boolean }).__docsPreviewHandOverFirstOff !== true;
  } catch {
    return true;
  }
}

/**
 * Pages whose hand-over ended with the author typing in the first pages and
 * no place found for their caret in the page (the caret's block cut by a page
 * break and not read back, its words not the page's: `previewCaretBlock`,
 * `pageCaretForUnplaced` gave none). The page's own caret is then nobody's
 * choice -- the document's start, or the end of the last block made -- and the
 * keys the window held typed there stood before the title, stored (import-speed
 * 144, R548-D43). While it stands the page's type-ahead types none of them
 * (NoteEditor: they wait in its hold, then are kept to insert or copy). It
 * ends with the author's own press in the page (the caret is theirs from
 * then on), a new hand-over, or a minute.
 * ``window.__docsPreviewCaretUnplacedKeepOff``: as before, typed at the page's caret.
 */
export const PREVIEW_CARET_UNPLACED_MS = 60_000;
const caretsUnplaced = new Map<string, { at: number; forget: () => void }>();

export function notePreviewCaretUnplaced(pageId: string | null | undefined, page: HTMLElement | null): void {
  if (!pageId) return;
  caretsUnplaced.get(pageId)?.forget();
  caretsUnplaced.delete(pageId);
  if (!page) return;
  const pressed = () => {
    if (caretsUnplaced.get(pageId) === mark) caretsUnplaced.delete(pageId);
    mark.forget();
  };
  const mark = {
    at: Date.now(),
    forget: () => page.removeEventListener("pointerdown", pressed, true),
  };
  page.addEventListener("pointerdown", pressed, true);
  caretsUnplaced.set(pageId, mark);
}

export function previewCaretUnplaced(pageId: string | null | undefined): boolean {
  const mark = pageId ? caretsUnplaced.get(pageId) : undefined;
  if (!pageId || !mark) return false;
  if (Date.now() - mark.at > PREVIEW_CARET_UNPLACED_MS) {
    mark.forget();
    caretsUnplaced.delete(pageId);
    return false;
  }
  try {
    return (window as Window & { __docsPreviewCaretUnplacedKeepOff?: boolean }).__docsPreviewCaretUnplacedKeepOff !== true;
  } catch {
    return true;
  }
}

/**
 * Makes `edits` (of the preview's first pages `initial`) in the page's
 * `editor`, in one transaction from the last block back, or nothing at all.
 */
export function applyPreviewEdits(
  editor: Editor,
  initial: readonly JSONContent[],
  edits: readonly PreviewEdit[],
  /** Filled, when made, with where the last edited block ends in the page (the caret's place to go on). */
  out?: { focusAt?: number; reason?: string; madeBy?: string[] },
  /** The author's caret in the preview: the body block it is in (by its order
   * among the preview's blocks) and its place inside that block. */
  caret?: { at: number; offset: number } | null,
  /** Only tried: "applied" says the page would take them, and nothing is made. */
  dry = false,
): PreviewEditsOutcome {
  if (edits.length === 0) return "applied";
  const pageBlocks = pageBodyBlocks(editor);
  const pairs = alignToPage(initial, pageBlocks);
  const needed = new Set<number>();
  for (const edit of edits) {
    if (edit.kind === "insert") {
      if (edit.after >= 0) needed.add(edit.after);
      else if (initial.length > 0) needed.add(0);
    } else {
      needed.add(edit.at);
    }
  }
  // Every block the edits need, paired with its page block; one not paired yet
  // waits while the page may still be reading the part that holds it.
  const unpaired = [...needed].filter((at) => !pairs.has(at));
  if (unpaired.length) {
    // One the page has passed already (a later block of the preview is in it)
    // is another block there, not one still to come.
    const lastPaired = Math.max(-1, ...pairs.keys());
    if (out) out.reason = `unpaired ${unpaired.join(",")} (last paired ${lastPaired}, page ${pageBlocks.length})`;
    if (unpaired.some((at) => at < lastPaired)) return "refused";
    return pageBlocks.length < initial.length + 16 ? "wait" : "refused";
  }
  // The page's block for each of the preview's: by the pairing.
  const blocks: PageBlock[] = [];
  for (const [at, to] of pairs) blocks[at] = pageBlocks[to]!;
  for (const at of needed) {
    const page = blocks[at]!;
    const read = initial[at];
    if (!read || page.node.type.name !== read.type || !sameText(page.text, textOfJson(read))) {
      if (out) out.reason = `not the same block ${at}: ${page.node.type.name}/${read?.type}`;
      return "refused";
    }
  }
  const schema = editor.schema;
  const tr = editor.state.tr;
  try {
    // From the last block back, so every earlier position still holds.
    const ordered = [...edits].sort((x, y) => anchorOf(y) - anchorOf(x) || orderOf(y) - orderOf(x));
    for (const edit of ordered) {
      if (edit.kind === "change") {
        const page = blocks[edit.at]!;
        const from = tr.mapping.map(page.pos);
        const read = initial[edit.at]!;
        const attrs: Record<string, unknown> = { ...(page.node.attrs as Record<string, unknown>) };
        // Only the attrs the author changed, over the page's own.
        const before = withoutIdentity(read.attrs);
        for (const [key, value] of Object.entries(withoutIdentity(edit.node.attrs))) {
          if (JSON.stringify(before[key]) !== JSON.stringify(value)) attrs[key] = value;
        }
        for (const key of Object.keys(before)) if (!(key in (edit.node.attrs ?? {}))) delete attrs[key];
        const made = schema.nodeFromJSON({ ...edit.node, attrs });
        const current = tr.doc.nodeAt(from);
        // The same block with other words (what typing makes): only the words
        // that differ are replaced, as typing them in the page would. Replaced
        // whole, a page that tracks changes marked every word of the block
        // deleted and inserted a whole second copy; the caret then stood in
        // the deleted copy and the next keys went into the deletion (R404,
        // which tracks changes: sp19 a12c3 lost a key and typed the rest into
        // the deleted copy).
        //
        // Never a structure the author did not make (sp57 fin507l2, R507-D23:
        // the page's cover table rows are marked otherwise than the preview's
        // read of them, the difference was fitted in with new cells, and every
        // row of the table was saved a cell more -- a column more in the Word
        // file downloaded). What the author did not reshape keeps the page's
        // shape: the difference is made where it fits as it is, else in the
        // paragraphs the author typed in alone, else not at all.
        const readNode = schema.nodeFromJSON(freshJson(read));
        const reshaped = blockShape(readNode) !== blockShape(made);
        const start = current && current.sameMarkup(made) ? made.content.findDiffStart(current.content) : undefined;
        if (current && start === null) {
          // Nothing of it differs here.
          continue;
        }
        if (current && typeof start === "number") {
          let { a: endMade, b: endPage } = made.content.findDiffEnd(current.content)!;
          const overlap = start - Math.min(endMade, endPage);
          if (overlap > 0) {
            endMade += overlap;
            endPage += overlap;
          }
          const slice = made.slice(start, endMade);
          let fits = false;
          try {
            const trial = new Transform(tr.doc).replace(from + 1 + start, from + 1 + endPage, slice);
            const result = trial.doc.nodeAt(from);
            fits = Boolean(result) && sameText(result!.textContent, made.textContent) &&
              blockShape(result!) === (reshaped ? blockShape(made) : blockShape(current));
          } catch {
            fits = false;
          }
          if (fits) {
            tr.replace(from + 1 + start, from + 1 + endPage, slice);
            continue;
          }
        }
        if (current && !reshaped) {
          const trial = new Transform(tr.doc);
          if (typedInParagraphs(trial, from, current, readNode, made)) {
            const result = trial.doc.nodeAt(from);
            if (result && blockShape(result) === blockShape(current) && sameText(result.textContent, made.textContent)) {
              typedInParagraphs(tr, from, current, readNode, made);
              if (out) out.madeBy = [...(out.madeBy ?? []), `paragraphs ${edit.at}`];
              continue;
            }
          }
        } else if (current && blockShape(current) === blockShape(readNode) && sameBlockAttrs(current, readNode)) {
          // Reshaped by the author (a paragraph more, a row less), on a page
          // block read as the preview read it, nothing of the page's own on it.
          tr.replaceWith(from, tr.mapping.map(page.end, -1), made);
          if (out) out.madeBy = [...(out.madeBy ?? []), `whole ${edit.at}`];
          continue;
        }
        // Neither: the page's block stays as it is, and the words typed are
        // given back (the hand-over refused), never made into another shape.
        if (out) out.reason = `kept the page's block ${edit.at}: ${reshaped ? "reshaped" : "typed"} words would not fit its ${current?.type.name ?? "-"} as it is`;
        return "refused";
      } else if (edit.kind === "delete") {
        const page = blocks[edit.at]!;
        const from = tr.mapping.map(page.pos);
        tr.delete(from, tr.mapping.map(page.end, -1));
      } else {
        const made = edit.nodes.map((node) => schema.nodeFromJSON(freshJson(node)));
        const at = edit.after >= 0
          ? tr.mapping.map(blocks[edit.after]!.end)
          : tr.mapping.map(blocks[0]!.pos);
        tr.insert(at, made);
      }
    }
  } catch (error) {
    if (out) out.reason = `not made: ${String(error).slice(0, 120)}`;
    return "refused";
  }
  if (dry) return "applied";
  tr.setMeta(PREVIEW_EDITS_META, true);
  if (out) {
    const last = edits.reduce((a, b) => (anchorOf(b) > anchorOf(a) ? b : a));
    const block = blocks[last.kind === "insert" ? Math.max(0, last.after) : last.at];
    // The end of what the edit made there: a replaced block's end maps to the
    // start of its replacement read backwards (`-1`), which put the caret
    // before the block, and the next keys went before the words typed in the
    
    if (block) out.focusAt = Math.max(0, tr.mapping.map(block.end, 1) - 1);
    // The caret's own block, changed or not, among however many edits: the
    
    // than one block changed it went to the end of the last, and the keys
    // typed on after the hand-over stood there, apart from those before it).
    const target = caret ? blocks[caret.at] : undefined;
    if (caret && target && caret.offset > 0 && !edits.some((edit) => edit.kind === "delete" && edit.at === caret.at)) {
      const change = edits.find((edit) => edit.kind === "change" && edit.at === caret.at);
      const want = change && change.kind === "change" ? textOfJson(change.node) : target.text;
      let placed = false;
      for (const side of [-1, 1]) {
        const start = tr.mapping.map(target.pos, side);
        const made = tr.doc.nodeAt(start);
        if (made && sameText(made.textContent, want) && caret.offset < made.nodeSize) {
          out.focusAt = start + caret.offset;
          placed = true;
          break;
        }
      }
      // One block changed, read otherwise by the page (its own marks in it): as before.
      if (!placed && change && edits.length === 1) {
        const start = tr.mapping.map(target.pos, -1);
        const made = tr.doc.nodeAt(start);
        if (made && caret.offset < made.nodeSize) out.focusAt = start + caret.offset;
      }
    }
  }
  // The caret goes there in this very transaction, so that what the page
  // appends to it (a tracked change's kept deletion, a rebalance) carries it
  // along; the place read back after is where the author goes on.
  if (out?.focusAt !== undefined) {
    try {
      tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(out.focusAt, tr.doc.content.size))));
    } catch {
      // A place the page cannot hold a caret at: its own selection stays.
    }
  }
  editor.view.dispatch(tr);
  if (out?.focusAt !== undefined) out.focusAt = editor.state.selection.head;
  return "applied";
}

/** How `pageCaretForUnplaced` found its place (for the trace). */
export type PageCaretFound = {
  /** The block of the first pages as read the caret was counted in. */
  at?: number;
  /** The caret's place in that block (1: its start). */
  offset?: number;
  how?: "words" | "empty-beside" | "nearest-before-end" | "nearest-after-start" | "none";
};














export function caretThroughChange(
  before: ProseMirrorNode,
  after: ProseMirrorNode,
  map: (pos: number, assoc: number) => number,
  pos: number,
): number | null {
  try {
    const $from = before.resolve(Math.max(0, Math.min(pos, before.content.size)));
    if (!$from.parent.isTextblock) return null;
    const mapped = map($from.pos, 1);
    const $to = after.resolve(Math.max(0, Math.min(mapped, after.content.size)));
    const words = $from.parent.textContent;
    if ($to.parent.isTextblock && $to.parent.type === $from.parent.type && $to.parentOffset === $from.parentOffset && $to.parent.textContent === words) {
      return $to.pos;
    }
    // The change put the block anew (taken out and set again): the one block
    // with its words, as long, at the same place in them.
    if (words === "") return null;
    const found: number[] = [];
    after.descendants((node, at) => {
      if (!node.isTextblock) return true;
      if (node.type === $from.parent.type && node.textContent === words && node.content.size === $from.parent.content.size) found.push(at);
      return false;
    });
    return found.length === 1 ? found[0]! + 1 + $from.parentOffset : null;
  } catch {
    return null;
  }
}












export function pageCaretForUnplaced(
  editor: Editor,
  initial: readonly JSONContent[],
  live: ProseMirrorNode,
  pos: number,
  /** Filled for the trace: the block read the caret was counted in, its place in it, and how the page's place was found. */
  out?: PageCaretFound,
): number | null {
  const all = planPreviewEdits(initial, previewBodyBlocks(live.toJSON() as JSONContent));
  const place = previewCaretBlock(live, pos, all, initial);
  const read = place ? initial[place.at] : undefined;
  if (out) {
    out.at = place?.at;
    out.offset = place?.offset;
    out.how = "none";
  }
  if (!place || !read) return null;
  const pageBlocks = pageBodyBlocks(editor);
  const pairs = alignToPage(initial, pageBlocks);
  const to = pairs.get(place.at);
  const page = to === undefined ? undefined : pageBlocks[to];
  const before = textOfJson(read);
  // An empty block reads as every other empty block: the page's is the one
  // read only when a block beside it reads, word for word, as the block
  // beside the one read does. Else the caret goes by the nearest block with
  // words, read and in the page alike: after it when it stands before the
  
  // R507-D23 S6a: pressed in "Copyright Statement", the 80 keys typed on
  // stood whole in the empty paragraph before it, stored block 22 for 23).
  if (before === "") {
    const wordsBeside = (readAt: number, pageAt: number): boolean => {
      const beside = initial[readAt];
      const there = pageBlocks[pageAt];
      if (!beside || !there || there.node.type.name !== beside.type) return false;
      const words = textOfJson(beside);
      return words !== "" && there.text === words;
    };
    const besideSame = Boolean(page) && to !== undefined && (wordsBeside(place.at - 1, to - 1) || wordsBeside(place.at + 1, to + 1));
    if (page && besideSame && page.node.type.name === read.type && page.node.isTextblock && page.node.content.size === 0) {
      if (out) out.how = "empty-beside";
      return page.pos + 1;
    }
    for (let far = 1; far < initial.length; far += 1) {
      for (const at of [place.at - far, place.at + far]) {
        const near = initial[at];
        if (!near) continue;
        const words = textOfJson(near);
        if (words === "") continue;
        const nearTo = pairs.get(at);
        const there = nearTo === undefined ? undefined : pageBlocks[nearTo];
        // The nearest with words is not in the page as read: no place (a farther one says less).
        if (!there || there.node.type.name !== near.type || !there.node.isTextblock) return null;
        if (there.node.textContent !== words || there.node.content.size !== words.length) return null;
        if (out) out.how = at < place.at ? "nearest-before-end" : "nearest-after-start";
        return at < place.at ? there.pos + 1 + words.length : there.pos + 1;
      }
    }
    return null;
  }
  if (!page || page.node.type.name !== read.type || !page.node.isTextblock) return null;
  if (page.node.textContent !== before || page.node.content.size !== before.length) return null;
  if (out) out.how = "words";
  let offset = place.offset - 1;
  const change = all.find((edit) => edit.kind === "change" && edit.at === place.at);
  if (change && change.kind === "change") {
    const after = textOfJson(change.node);
    try {
      if (editor.schema.nodeFromJSON(freshJson(change.node)).content.size !== after.length) return null;
    } catch {
      return null;
    }
    let start = 0;
    while (start < before.length && start < after.length && before[start] === after[start]) start += 1;
    let endBefore = before.length;
    let endAfter = after.length;
    while (endBefore > start && endAfter > start && before[endBefore - 1] === after[endAfter - 1]) {
      endBefore -= 1;
      endAfter -= 1;
    }
    // Before what they typed: as it is. After it: as far from the end. In it: where it began.
    if (offset >= endAfter) offset = endBefore + (offset - endAfter);
    else if (offset > start) offset = start;
  }
  if (offset < 0 || offset > before.length) return null;
  return page.pos + 1 + offset;
}

/**
 * A refused hand-over's second try: the author's changed and added blocks
 * alone (no removal), together, and where the page still refuses them, block
 * by block -- what the page takes is made, in one edit of the page. The edits that stand on one block of the first pages (it changed, and
 * blocks added after it) go together or not at all: an added block made
 * without the block it followed would stand in another place. Returns the
 * edits the page would not take (none: everything typed is in the page);
 * their words are kept and given back, never dropped.
 */
export function applyAuthorsBlocksApart(
  editor: Editor,
  initial: readonly JSONContent[],
  edits: readonly PreviewEdit[],
  out?: { focusAt?: number; reason?: string; madeBy?: string[] },
  caret?: { at: number; offset: number } | null,
): PreviewEdit[] {
  const tries = edits.filter((edit) => edit.kind !== "delete");
  if (tries.length === 0) return [];
  if (tries.length !== edits.length && applyPreviewEdits(editor, initial, tries, out, caret) === "applied") return [];
  // By the block of the first pages each stands on.
  const chains = new Map<number, PreviewEdit[]>();
  for (const edit of tries) {
    const on = edit.kind === "insert" ? Math.max(0, edit.after) : (edit as { at: number }).at;
    chains.set(on, [...(chains.get(on) ?? []), edit]);
  }
  // One chain, refused just now as it is: nothing else to try.
  if (chains.size === 1 && tries.length === edits.length) return tries;
  // Each chain tried by itself with nothing made; those the page would take
  // are then made in one edit of the page: one step of its Undo takes back
  // everything the author typed, as it does after typing it there.
  const taken: PreviewEdit[] = [];
  const left: PreviewEdit[] = [];
  for (const on of [...chains.keys()].sort((x, y) => x - y)) {
    const chain = chains.get(on)!;
    if (applyPreviewEdits(editor, initial, chain, undefined, caret, true) === "applied") taken.push(...chain);
    else left.push(...chain);
  }
  if (taken.length === 0) return left;
  if (applyPreviewEdits(editor, initial, taken, out, caret) !== "applied") return tries;
  return left;
}

/** A block's shape as JSON reads it: its node kinds down to the blocks that hold words. */
function jsonShape(node: JSONContent): string {
  const kids = node.content ?? [];
  if (kids.length === 0 || kids.some((kid) => typeof kid.text === "string")) return node.type ?? "";
  return `${node.type ?? ""}(${kids.map(jsonShape).join(" ")})`;
}











export function withoutEditorsReshaping(
  kept: readonly PreviewEdit[],
  all: readonly PreviewEdit[],
  initial: readonly JSONContent[],
): { edits: PreviewEdit[]; words: string } {
  const keptAdded = new Map<number, number>();
  const keptRemoved = new Set<number>();
  for (const edit of kept) {
    if (edit.kind === "insert") keptAdded.set(edit.after, edit.nodes.length);
    else if (edit.kind === "delete") keptRemoved.add(edit.at);
  }
  const notTheirsBeside = (at: number) => all.some((edit) =>
    (edit.kind === "insert" && edit.after === at && (keptAdded.get(at) ?? 0) < edit.nodes.length) ||
    (edit.kind === "delete" && (edit.at === at + 1 || edit.at === at - 1) && !keptRemoved.has(edit.at)));
  const edits: PreviewEdit[] = [];
  const words: string[] = [];
  const dropped = new Set<number>();
  for (const edit of kept) {
    const read = edit.kind === "change" ? initial[edit.at] : undefined;
    if (edit.kind === "change" && read && jsonShape(read) !== jsonShape(edit.node) && notTheirsBeside(edit.at)) {
      dropped.add(edit.at);
      const text = textOfJson(edit.node);
      if (text.trim()) words.push(text);
    } else {
      edits.push(edit);
    }
  }
  if (dropped.size === 0) return { edits, words: "" };
  // What stood on a block not handed over goes with it.
  const rest: PreviewEdit[] = [];
  for (const edit of edits) {
    if (edit.kind === "insert" && dropped.has(edit.after)) words.push(...edit.nodes.map(textOfJson).filter((text) => text.trim()));
    else rest.push(edit);
  }
  return { edits: rest, words: words.join("\n\n") };
}

/** Why a hand-over was refused, as a counter's token (of `applyPreviewEdits`' reason). */
export function refusalWhy(reason: string | null | undefined): string {
  if (!reason) return "other";
  if (reason.startsWith("unpaired")) return "unpaired";
  if (reason.startsWith("not the same block")) return "other_block";
  if (reason.startsWith("kept the page's block")) return "would_not_fit";
  if (reason.startsWith("not made")) return "not_made";
  return "other";
}

/** A block's shape: its node kinds down to its paragraphs (text blocks), no
 * attrs, no words. The hand-over keeps it unless the author changed it. */
export function blockShape(node: ProseMirrorNode): string {
  if (node.isTextblock || node.isLeaf) return node.type.name;
  const kids: string[] = [];
  node.forEach((child) => kids.push(blockShape(child)));
  return `${node.type.name}(${kids.join(" ")})`;
}

function textblocksOf(node: ProseMirrorNode): { node: ProseMirrorNode; pos: number }[] {
  // A paragraph block is its own one paragraph (-1: its own place, before its content).
  if (node.isTextblock) return [{ node, pos: -1 }];
  const out: { node: ProseMirrorNode; pos: number }[] = [];
  node.descendants((child, pos) => {
    if (child.isTextblock) {
      out.push({ node: child, pos });
      return false;
    }
    return true;
  });
  return out;
}

/** The block-level nodes of two blocks of one shape carry the same attrs
 * (identity aside): made whole, the page's block loses none of its own. */
function sameBlockAttrs(a: ProseMirrorNode, b: ProseMirrorNode): boolean {
  const attrsOf = (node: ProseMirrorNode) => {
    const out: string[] = [JSON.stringify(withoutIdentity(node.attrs as Record<string, unknown>))];
    node.descendants((child) => {
      if (child.isInline) return false;
      out.push(JSON.stringify(withoutIdentity(child.attrs as Record<string, unknown>)));
      return !child.isTextblock;
    });
    return out;
  };
  const x = attrsOf(a);
  const y = attrsOf(b);
  return x.length === y.length && x.every((value, index) => value === y[index]);
}

/**
 * The author's typing in `made` (the preview's block, of `read`'s shape) made
 * in the page's `current` block at `from`, paragraph by paragraph: only the
 * words (and paragraph attrs) of the paragraphs the author changed, each in
 * the page's paragraph that reads as the preview's did -- by place where the
 * page's block is of the read's shape, else by the words of the paragraphs
 * that have words (one the page splits off later sheets ends the count).
 * False, and nothing done, when a changed paragraph has no such page paragraph.
 */
function typedInParagraphs(target: Transform, from: number, current: ProseMirrorNode, read: ProseMirrorNode, made: ProseMirrorNode): boolean {
  const readParas = textblocksOf(read);
  const madeParas = textblocksOf(made);
  const pageParas = textblocksOf(current);
  if (readParas.length !== madeParas.length) return false;
  const toPage = new Map<number, number>();
  if (blockShape(current) === blockShape(read)) {
    readParas.forEach((_para, index) => toPage.set(index, index));
  } else {
    const readWords = readParas.map((para, index) => ({ index, text: para.node.textContent })).filter((para) => para.text.trim());
    const pageWords = pageParas.map((para, index) => ({ index, text: para.node.textContent })).filter((para) => para.text.trim());
    if (pageWords.length > readWords.length) return false;
    for (let k = 0; k < pageWords.length; k += 1) {
      if (!sameText(pageWords[k]!.text, readWords[k]!.text)) return false;
      toPage.set(readWords[k]!.index, pageWords[k]!.index);
    }
  }
  const changes: { page: { node: ProseMirrorNode; pos: number }; made: ProseMirrorNode; read: ProseMirrorNode }[] = [];
  for (let index = 0; index < madeParas.length; index += 1) {
    const before = readParas[index]!.node;
    const after = madeParas[index]!.node;
    const sameWords = before.content.eq(after.content);
    const sameAttrs = JSON.stringify(withoutIdentity(before.attrs as Record<string, unknown>)) === JSON.stringify(withoutIdentity(after.attrs as Record<string, unknown>));
    if (sameWords && sameAttrs && before.type === after.type) continue;
    const at = toPage.get(index);
    if (at === undefined || before.type !== after.type) return false;
    changes.push({ page: pageParas[at]!, made: after, read: before });
  }
  // From the last back, so every earlier place still holds.
  changes.sort((x, y) => y.page.pos - x.page.pos);
  // A container's own attrs the author changed (made carries the page's with them).
  if (!current.isTextblock && !current.hasMarkup(made.type, made.attrs, current.marks)) target.setNodeMarkup(from, undefined, made.attrs);
  for (const change of changes) {
    const at = from + 1 + change.page.pos;
    const page = change.page.node;
    const stepsBefore = target.steps.length;
    const start = change.made.content.findDiffStart(page.content);
    if (start !== null) {
      let { a: endMade, b: endPage } = change.made.content.findDiffEnd(page.content)!;
      const overlap = start - Math.min(endMade, endPage);
      if (overlap > 0) {
        endMade += overlap;
        endPage += overlap;
      }
      target.replace(at + 1 + start, at + 1 + endPage, change.made.slice(start, endMade));
    }
    const before = withoutIdentity(change.read.attrs as Record<string, unknown>);
    const changed = Object.entries(withoutIdentity(change.made.attrs as Record<string, unknown>))
      .filter(([key, value]) => JSON.stringify(before[key]) !== JSON.stringify(value));
    if (changed.length) target.setNodeMarkup(target.mapping.slice(stepsBefore).map(at), undefined, { ...(page.attrs as Record<string, unknown>), ...Object.fromEntries(changed) });
  }
  return true;
}

function anchorOf(edit: PreviewEdit): number {
  return edit.kind === "insert" ? edit.after + 0.5 : edit.at;
}

function orderOf(edit: PreviewEdit): number {
  return edit.kind === "insert" ? 1 : 0;
}
