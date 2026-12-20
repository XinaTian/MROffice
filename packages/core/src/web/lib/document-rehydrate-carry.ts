/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { mergeBodyRereadUnderView } from "./document-body-reread";
import { sameAuthoredBlock, sameAuthoredBody, type MergeBlock } from "./collab/canonical-block-merge";
import { splitDocumentParts } from "./document-page-parts";



export function rehydrateCarriesEditsOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsRehydrateCarriesEditsOff?: boolean }).__docsRehydrateCarriesEditsOff === true;
}

export type RehydrateCarry =
  /** The view holds nothing beyond the content it was last given. */
  | { readonly kind: "none" }
  /** The view's edits are in `blocks` (the new content with them); `carried`
   * names the blocks that say something the new content does not (empty: the
   * new content already holds every edit, and is put in as it is). */
  | {
      readonly kind: "merged";
      readonly blocks: MergeBlock[];
      readonly carried: readonly string[];
      readonly conflictPairs: ReadonlyArray<{ readonly kept: string | null; readonly copy: string | null }>;
      readonly changedBlocks: number;
      readonly changedChars: number;
    }
  /** Not to be merged: the view is set aside whole, and offered. */
  | { readonly kind: "set-aside"; readonly why: string; readonly changedBlocks: number; readonly changedChars: number };

const idOf = (block: unknown): string | null => {
  const id = block && typeof block === "object" ? (block as { attrs?: { block_id?: unknown } | null }).attrs?.block_id : null;
  return typeof id === "string" && id ? id : null;
};

const textOf = (node: unknown): string => {
  if (!node || typeof node !== "object") return "";
  const { text, content } = node as { text?: unknown; content?: unknown };
  if (typeof text === "string") return text;
  return Array.isArray(content) ? content.map(textOf).join("") : "";
};

/** How much the view changed from `base`: blocks new, changed or gone, and
 * letters put in or taken out of them (roughly: the length each changed by). */
export function viewChangesFrom(base: readonly MergeBlock[], view: readonly MergeBlock[]): { blocks: number; chars: number } {
  const was = new Map(base.flatMap((block) => { const id = idOf(block); return id ? [[id, block] as const] : []; }));
  const seen = new Set<string>();
  let blocks = 0, chars = 0;
  for (const block of view) {
    const id = idOf(block);
    if (id) seen.add(id);
    const before = id ? was.get(id) : undefined;
    if (before && sameAuthoredBlock(before, block)) continue;
    if (!before && !id && base.some((item) => !idOf(item) && sameAuthoredBlock(item, block))) continue;
    blocks += 1;
    chars += Math.abs(textOf(block).length - (before ? textOf(before).length : 0)) || (before ? 0 : 1);
  }
  for (const [id, block] of was) {
    if (seen.has(id)) continue;
    blocks += 1;
    chars += textOf(block).length;
  }
  return { blocks, chars };
}

/**
 * `view` (the blocks the view holds of the content it was given), `base`
 * (that content) and `next` (the content about to be given it), all in the
 * editor's own form. `typed`: the blocks typed into since `base` (null: not
 * known -- every changed block is asked for).
 */
export function carryViewEditsIntoRehydration(input: {
  readonly base: readonly MergeBlock[];
  /** Null: the view's body could not be read out of it (a parts view not cut
   * into its parts). */
  readonly view: readonly MergeBlock[] | null;
  readonly next: readonly MergeBlock[];
  readonly typed: ReadonlySet<string> | null;
}): RehydrateCarry {
  const { base, view, next, typed } = input;
  if (!view) return { kind: "set-aside", why: "view-unread", changedBlocks: 0, changedChars: 0 };
  if (sameAuthoredBody({ content: base }, { content: view })) return { kind: "none" };
  const changed = viewChangesFrom(base, view);
  if (changed.blocks === 0) return { kind: "none" };
  const merged = mergeBodyRereadUnderView(base, view, next, { typed, opened: base });
  if (merged.missing.length) {
    return { kind: "set-aside", why: "unproven", changedBlocks: changed.blocks, changedChars: changed.chars };
  }
  // A block the two only write differently stays the view's own.
  const own = new Map(view.flatMap((block) => { const id = idOf(block); return id ? [[id, block] as const] : []; }));
  const blocks = merged.blocks.map((block) => {
    const mine = own.get(idOf(block) ?? "");
    return mine && sameAuthoredBlock(mine, block) ? mine : block;
  });
  const inNext = new Map(next.flatMap((block) => { const id = idOf(block); return id ? [[id, block] as const] : []; }));
  const carried: string[] = [];
  blocks.forEach((block, index) => {
    const id = idOf(block);
    const there = id ? inNext.get(id) : undefined;
    if (!there || !sameAuthoredBlock(there, block)) carried.push(id ?? `#${index}`);
  });
  // Taken out here and still in the new content: the merge left it out.
  const kept = new Set(blocks.map(idOf));
  for (const id of inNext.keys()) if (!kept.has(id)) carried.push(id);
  return {
    kind: "merged", blocks, carried, conflictPairs: merged.conflictPairs,
    changedBlocks: changed.blocks, changedChars: changed.chars,
  };
}

/** The body's blocks of a view of a page held as parts (each block's part in
 * `owner`, parts 0..`loaded` in the view); null where the view cannot be cut
 * into its parts. */
export function bodyBlocksOfPartsView(
  view: unknown, owner: ReadonlyMap<string, number>, loaded: number,
): MergeBlock[] | null {
  const split = splitDocumentParts(view, owner, loaded);
  return split.ok ? split.parts[0] as MergeBlock[] : null;
}
