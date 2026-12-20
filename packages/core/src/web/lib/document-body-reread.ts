/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { matchKeyed } from "./collab/block-text-merge";
import { mergeCanonicalBlocks, sameAuthoredBlock, type MergeBlock } from "./collab/canonical-block-merge";



export function rereadInPlaceOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsRereadInPlaceOff?: boolean }).__docsRereadInPlaceOff === true;
}

/** The server's body under one that shows an unsent draft in its place. A page
 * opened with a draft kept in the tab carries the server's version and the
 * draft's body: taken for the body of that version, what the draft holds reads
 * as agreed, and its absence from the server's as somebody's deletion. */
const underDraft = new WeakMap<object, unknown>();
export function noteBodyUnderDraft(shown: unknown, server: unknown): void {
  if (shown && typeof shown === "object" && shown !== server) underDraft.set(shown, bodyUnderDraft(server) ?? server);
}
/** Null when `body` is the server's own, as far as is known. */
export function bodyUnderDraft(body: unknown): Readonly<Record<string, unknown>> | null {
  const server = body && typeof body === "object" ? underDraft.get(body) : null;
  return server && typeof server === "object" ? server as Record<string, unknown> : null;
}

export interface BodyRereadMerge {
  readonly blocks: MergeBlock[];
  /** The blocks both sides changed that could not be read as one: both kept. */
  readonly conflictPairs: ReadonlyArray<{ readonly kept: string | null; readonly copy: string | null }>;
  /** The blocks (their ids, or their place) whose change is not in `blocks`:
   * empty, or the merge is not to be shown. */
  readonly missing: readonly string[];
}

const idOf = (block: MergeBlock): string | null => {
  const id = block.attrs?.block_id;
  return typeof id === "string" && id ? id : null;
};

/** A value as its author wrote it: nothing unset, a record's keys in order.
 * (`false` is said: a run made not bold against a bold style, a setting that
 * is on unless it says it is off.) */
function plain(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(plain);
  if (!value || typeof value !== "object") return value;
  return Object.fromEntries(Object.entries(value as Record<string, unknown>)
    .filter(([, item]) => item !== undefined && item !== null)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)).map(([key, item]) => [key, plain(item)]));
}

/** A block's letters (each with its formatting) and atoms in order, the end of
 * each node inside it one of them (a word typed into one cell is not found run
 * into the next one's). */
function tokensOf(block: unknown, out: Array<{ key: string }> = []): Array<{ key: string }> {
  const node = block as { type?: unknown; text?: unknown; marks?: unknown; content?: unknown };
  if (node?.type === "text") {
    const marks = Array.isArray(node.marks) && node.marks.length
      ? node.marks.map((mark) => JSON.stringify(plain(mark))).sort().join("") : "";
    for (const ch of typeof node.text === "string" ? node.text.split("") : []) out.push({ key: ch + marks });
    return out;
  }
  if (Array.isArray(node?.content)) for (const child of node.content) tokensOf(child, out);
  else out.push({ key: `\u0001${String(node?.type)}` });
  out.push({ key: "\u0002" });
  return out;
}

/** Whether every run of letters `side` put into `base` stands in `merged`, in
 * order, and what it only took out is not back. */
function holdsTyping(base: MergeBlock, side: MergeBlock, merged: MergeBlock): boolean {
  const before = tokensOf(base), after = tokensOf(side), held = tokensOf(merged);
  const match = matchKeyed(before, after);
  if (!match) return false;
  const kept = new Set<number>();
  for (const index of match) if (index >= 0) kept.add(index);
  const text = held.map((token) => token.key);
  let from = 0, put = false;
  for (let at = 0; at < after.length; at += 1) {
    if (kept.has(at)) continue;
    let end = at;
    while (end < after.length && !kept.has(end)) end += 1;
    put = true;
    const run = after.slice(at, end).map((token) => token.key);
    let found = -1;
    for (let start = from; start + run.length <= text.length && found < 0; start += 1) {
      if (run.every((key, index) => text[start + index] === key)) found = start;
    }
    if (found < 0) return false;
    from = found + run.length;
    at = end;
  }
  if (put || kept.size === before.length) return true;
  // Only a deletion: the block does not read as it did.
  return text.join("") !== before.map((token) => token.key).join("");
}

/** The blocks of `side` changed from `base` whose change `merged` lacks. */
function changesMissing(
  base: readonly MergeBlock[], side: readonly MergeBlock[], other: readonly MergeBlock[], merged: readonly MergeBlock[],
  copyOf: ReadonlyMap<string, string>,
): string[] {
  const byId = (blocks: readonly MergeBlock[]) => {
    const map = new Map<string, MergeBlock>();
    for (const block of blocks) { const id = idOf(block); if (id) map.set(id, block); }
    return map;
  };
  const inBase = byId(base), inSide = byId(side), inOther = byId(other), inMerged = byId(merged);
  const missing: string[] = [];
  side.forEach((block, index) => {
    const id = idOf(block);
    if (!id) {
      if (!merged.some((item) => sameAuthoredBlock(item, block))) missing.push(`#${index}`);
      return;
    }
    const was = inBase.get(id);
    if (was && sameAuthoredBlock(was, block)) return;
    const copy = copyOf.get(id);
    const held = [inMerged.get(id), copy ? inMerged.get(copy) : undefined];
    const there = held.some((item) => item !== undefined && (
      sameAuthoredBlock({ ...item, attrs: { ...item.attrs, block_id: id } }, block) ||
      (was !== undefined && holdsTyping(was, block, item))));
    if (!there) missing.push(id);
  });
  for (const [id, was] of inBase) {
    if (inSide.has(id)) continue;
    const theirs = inOther.get(id);
    // Taken out here: back only where the other side changed it meanwhile.
    if (theirs && sameAuthoredBlock(theirs, was) && inMerged.has(id)) missing.push(id);
  }
  return missing;
}

/** The merge reads an attribute that says `false` as one that says nothing
 * (canonical-block-merge, block-text-merge): a run made not bold against a bold
 * style is no change to it, and the server's block is taken. Where the server's
 * reads as the base does, the reader's is put back. (Where its words changed
 * too, the switch-off is still lost: that is the shared merge's to mend.) */
function keepSwitchedOff(
  base: readonly MergeBlock[], view: readonly MergeBlock[], stored: readonly MergeBlock[], merged: readonly MergeBlock[],
): MergeBlock[] {
  const byId = (blocks: readonly MergeBlock[]) => new Map(blocks.map((block) => [idOf(block), block] as const));
  const was = byId(base), mine = byId(view), theirs = byId(stored);
  return merged.map((block) => {
    const id = idOf(block), before = was.get(id), here = mine.get(id), there = theirs.get(id);
    if (!id || !before || !here || !there || !sameAuthoredBlock(before, here) || !sameAuthoredBlock(before, there)) return block;
    const said = JSON.stringify(plain(before));
    return JSON.stringify(plain(here)) !== said ? here : JSON.stringify(plain(there)) !== said ? there : block;
  });
}












export function typedNotHeld(
  typed: ReadonlySet<string> | null, opened: readonly MergeBlock[], view: readonly MergeBlock[], merged: BodyRereadMerge,
): string[] {
  const asOpened = new Map(opened.flatMap((block) => { const id = idOf(block); return id ? [[id, block] as const] : []; }));
  const held = new Map(merged.blocks.flatMap((block) => { const id = idOf(block); return id ? [[id, block] as const] : []; }));
  const copyOf = new Map(merged.conflictPairs.flatMap((pair) => (pair.kept && pair.copy ? [[pair.kept, pair.copy] as const] : [])));
  const lacking: string[] = [];
  view.forEach((block, index) => {
    const id = idOf(block);
    if (!id) {
      if (!merged.blocks.some((item) => sameAuthoredBlock(item, block))) lacking.push(`#${index}`);
      return;
    }
    if (typed && !typed.has(id)) return;
    const was = asOpened.get(id);
    if (was && sameAuthoredBlock(was, block)) return;
    const copy = copyOf.get(id);
    const there = [held.get(id), copy ? held.get(copy) : undefined].some((item) => item !== undefined && (
      sameAuthoredBlock({ ...item, attrs: { ...item.attrs, block_id: id } }, block) ||
      holdsTyping(was ?? { ...block, content: [] }, block, item)));
    if (!there) lacking.push(id);
  });
  return lacking;
}

/**
 * `view` (this reader's body) and `stored` (the server's), both made from
 * `base`, as one body. A block both changed is merged letter by letter; where
 * that would drop a letter, or its formatting, of either, it is kept twice
 * instead. (A setting of the block itself that both changed -- its alignment
 * -- is the server's, as in a room.)
 */
export function mergeBodyRereadUnderView(
  base: readonly MergeBlock[], view: readonly MergeBlock[], stored: readonly MergeBlock[],
  mine: { readonly typed: ReadonlySet<string> | null; readonly opened: readonly MergeBlock[] } | null = null,
): BodyRereadMerge {
  const read = (mergeText: boolean): BodyRereadMerge => {
    const merged = mergeCanonicalBlocks(base, view, stored, mergeText ? { typedIntoBoth: true, mergeText: true } : {});
    const copyOf = new Map(merged.conflictPairs.flatMap((pair) => (pair.kept && pair.copy ? [[pair.kept, pair.copy] as const] : [])));
    const made = { blocks: keepSwitchedOff(base, view, stored, merged.blocks), conflictPairs: merged.conflictPairs, missing: [] as string[] };
    return {
      ...made,
      missing: [...new Set([
        ...changesMissing(base, view, stored, made.blocks, copyOf),
        ...changesMissing(base, stored, view, made.blocks, copyOf),
        ...(mine ? typedNotHeld(mine.typed, mine.opened, view, made) : []),
      ])],
    };
  };
  const merged = read(true);
  return merged.missing.length ? read(false) : merged;
}

const unstated = (value: unknown): boolean => value === null || value === undefined || value === "" ||
  (Array.isArray(value) ? value.length === 0 : typeof value === "object" && Object.keys(value as object).length === 0);

const sameValue = (left: unknown, right: unknown): boolean =>
  (unstated(left) && unstated(right)) || JSON.stringify(plain(left)) === JSON.stringify(plain(right));

const keyOfItem = (item: unknown): string | null => {
  const id = item && typeof item === "object" ? (item as { id?: unknown }).id : null;
  return typeof id === "string" || typeof id === "number" ? String(id) : null;
};

/** A list of the document's (its notes, its comments) both sides changed:
 * merged item by item where every item says which it is; null where not. */
function mergeLists(base: unknown, view: unknown, stored: unknown): unknown[] | null {
  const lists = [base ?? [], view ?? [], stored ?? []];
  if (!lists.every((list): list is unknown[] => Array.isArray(list) && list.every((item) => keyOfItem(item) !== null))) return null;
  const [was, mine, theirs] = lists.map((list) => new Map((list as unknown[]).map((item) => [keyOfItem(item) as string, item])));
  const out: unknown[] = [];
  for (const [id, item] of theirs) {
    const own = mine.get(id);
    if (own === undefined) { if (!was.has(id) || !sameValue(was.get(id), item)) out.push(item); continue; }
    out.push(was.has(id) && sameValue(was.get(id), own) ? item : own);
  }
  for (const [id, item] of mine) if (!theirs.has(id) && (!was.has(id) || !sameValue(was.get(id), item))) out.push(item);
  return out;
}

/**
 * What the document's own attributes take from the server's: each one changed
 * there since `base` and not here. One both changed stays this reader's, as
 * the last writer's does; a list whose items have ids is merged item by item.
 * `asOpened` is the view's own reading of `base`, its defaults filled in.
 */
export function bodyAttrsToTake(
  base: Readonly<Record<string, unknown>> | null, asOpened: Readonly<Record<string, unknown>> | null,
  view: Readonly<Record<string, unknown>>, stored: Readonly<Record<string, unknown>> | null, leaveOut: readonly string[],
): Record<string, unknown> {
  const take: Record<string, unknown> = {};
  const was = base ?? asOpened ?? {};
  for (const key of new Set([...Object.keys(was), ...Object.keys(stored ?? {})])) {
    if (leaveOut.includes(key)) continue;
    const theirs = stored?.[key];
    // The store leaves out what it has nothing of; the editor's reading fills
    
    // c1: eight defaults went into the view as null); a list left out is empty.
    if (theirs === undefined && !(Array.isArray(was[key]) && mergeLists(was[key], view[key], []))) continue;
    if (sameValue(theirs, was[key]) || sameValue(theirs, view[key])) continue;
    if (sameValue(view[key], was[key]) || (asOpened !== null && sameValue(view[key], asOpened[key]))) {
      take[key] = theirs === undefined ? [] : theirs;
      continue;
    }
    const merged = mergeLists(was[key], view[key], theirs);
    if (merged && !sameValue(merged, view[key])) take[key] = merged;
  }
  return take;
}

/** Whether the view's own attributes say anything none of `known` says (the
 * server's, the last agreed, the view's as it opened). */
export function bodyAttrsEdited(
  view: unknown, known: ReadonlyArray<Readonly<Record<string, unknown>> | null>, leaveOut: readonly string[],
): boolean {
  if (!view || typeof view !== "object") return false;
  return Object.entries(view as Record<string, unknown>).some(([key, value]) =>
    !leaveOut.includes(key) && !known.some((attrs) => attrs !== null && sameValue(value, attrs[key])));
}
