/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { fillsDerivedIdentitiesOnly, sameAuthoredBlock } from "../collab/canonical-block-merge";

/**
 * The edits of a document its page took no more (write access withdrawn while
 * they were unsaved): which blocks this reader changed, and whether the page as
 * the server holds it has them. Only for deciding whether a kept copy may go,
 * so every doubt answers "not held".
 */

type Block = Record<string, unknown>;

function blocksOf(body: unknown): Block[] | null {
  const blocks = body && typeof body === "object" ? (body as { content?: unknown }).content : null;
  return Array.isArray(blocks) ? (blocks as Block[]) : null;
}

/** The blocks by id, in order; null when one has no id or shares it. */
function byId(blocks: readonly Block[]): Map<string, Block> | null {
  const found = new Map<string, Block>();
  for (const block of blocks) {
    const id = (block as { attrs?: { block_id?: unknown } } | null)?.attrs?.block_id;
    if (typeof id !== "string" || !id || found.has(id)) return null;
    found.set(id, block);
  }
  return found;
}

const same = (left: unknown, right: unknown) =>
  left === right || JSON.stringify(left) === JSON.stringify(right) || sameAuthoredBlock(left, right);

export interface RefusedDocumentEdits {
  /** Blocks changed or added, by id, in the document's order. */
  readonly changed: ReadonlyMap<string, unknown>;
  /** Ids of blocks taken out. */
  readonly removed: readonly string[];
  /** Blocks stand in another order than they did. */
  readonly moved: boolean;
}

/** What `content` changed of `base`, or null when it cannot be told block by block. */
export function refusedDocumentEdits(content: unknown, base: unknown): RefusedDocumentEdits | null {
  const now = blocksOf(content), before = blocksOf(base);
  const mine = now && byId(now), was = before && byId(before);
  if (!mine || !was) return null;
  const changed = new Map<string, unknown>();
  for (const [id, block] of mine) {
    const old = was.get(id);
    // An anchor the view filled in by itself is no edit.
    if (old === undefined || !(same(old, block) || fillsDerivedIdentitiesOnly(old, block))) changed.set(id, block);
  }
  const removed = [...was.keys()].filter((id) => !mine.has(id));
  const order = (from: Map<string, unknown>, also: Map<string, unknown>) => [...from.keys()].filter((id) => also.has(id)).join("\n");
  return { changed, removed, moved: order(mine, was) !== order(was, mine) };
}

/**
 * Whether the page `stored` holds every edit `content` made of `base`: each
 * block this reader changed is there under its id, word for word as they left
 * it; each they took out is gone; none was moved. Blocks they did not touch
 * are not looked at: what others changed meanwhile is no loss of theirs.
 * Anything that cannot be told is "no".
 */
export function pageHoldsRefusedEdits(content: unknown, base: unknown, stored: unknown): boolean {
  const edits = refusedDocumentEdits(content, base);
  const blocks = blocksOf(stored);
  const held = blocks && byId(blocks);
  if (!edits || !held || edits.moved) return false;
  for (const [id, block] of edits.changed) if (!held.has(id) || !same(held.get(id), block)) return false;
  return edits.removed.every((id) => !held.has(id));
}

function wordsOf(node: unknown): string {
  if (!node || typeof node !== "object") return "";
  const { type, text, content } = node as { type?: unknown; text?: unknown; content?: unknown };
  if (type === "text") return typeof text === "string" ? text : "";
  if (type === "hardBreak") return "\n";
  if (!Array.isArray(content)) return "";
  const inline = content.every((child) => ["text", "hardBreak"].includes(String((child as { type?: unknown } | null)?.type)));
  return content.map(wordsOf).filter((words) => words !== "" || inline).join(inline ? "" : "\n");
}

/** The words of what was changed, to copy; of the whole document when that cannot be told. */
export function refusedEditsText(content: unknown, base: unknown): string {
  const edits = refusedDocumentEdits(content, base);
  const blocks = edits && edits.changed.size > 0 ? [...edits.changed.values()] : blocksOf(content) ?? [];
  return blocks.map(wordsOf).filter(Boolean).join("\n");
}
