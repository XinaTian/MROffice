/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import type { EditorState, Transaction } from "@tiptap/pm/state";

import { documentWordRangeAt } from "../../../../lib/document-word-at";










export type CommentDraftAnchor = Readonly<{ from: number; to: number; text: string }>;

/** One character per inline leaf, so offsets in the text are positions. */
const LEAF_TEXT = "￼";

function anchorText(doc: ProseMirrorNode, from: number, to: number): string {
  return doc.textBetween(from, to, "\n", LEAF_TEXT);
}

/** The anchor a comment started now would have, or null when there is no text. */
export function commentDraftAnchorAt(state: EditorState): CommentDraftAnchor | null {
  const { selection, doc } = state;
  const range =
    selection.to > selection.from
      ? { from: selection.from, to: selection.to }
      : documentWordRangeAt(selection.$from);
  if (!range || range.to <= range.from) return null;
  return { from: range.from, to: range.to, text: anchorText(doc, range.from, range.to) };
}

/** The textblock occurrence of `text` nearest to `near`, or null. */
function relocate(doc: ProseMirrorNode, text: string, near: number): CommentDraftAnchor | null {
  if (!text || text.includes("\n")) return null;
  let best: CommentDraftAnchor | null = null;
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const content = node.textBetween(0, node.content.size, undefined, LEAF_TEXT);
    for (let index = content.indexOf(text); index >= 0; index = content.indexOf(text, index + 1)) {
      const from = pos + 1 + index;
      if (!best || Math.abs(from - near) < Math.abs(best.from - near)) {
        best = { from, to: from + text.length, text };
      }
    }
    return false;
  });
  return best;
}

/**
 * The anchor after `transaction`, or null when its text is gone.
 *
 * A local edit maps the range through the steps (typing inside it keeps the
 * comment on the edited text, as Word's anchor grows with it). A
 * collaborator's update arrives as one replacement of the whole document,
 * which no mapping survives: the anchored text is found again near where it
 * was instead.
 */
export function mapCommentDraftAnchor(
  anchor: CommentDraftAnchor,
  transaction: Transaction,
  remote: boolean,
): CommentDraftAnchor | null {
  if (!transaction.docChanged) return anchor;
  const doc = transaction.doc;
  const from = transaction.mapping.map(anchor.from, 1);
  const to = transaction.mapping.map(anchor.to, -1);
  if (remote) {
    if (to > from && to <= doc.content.size && anchorText(doc, from, to) === anchor.text) {
      return { from, to, text: anchor.text };
    }
    return relocate(doc, anchor.text, from);
  }
  if (to <= from) return sameBlocksAfter(anchor, transaction);
  return { from, to, text: anchorText(doc, from, to) };
}











function sameBlocksAfter(anchor: CommentDraftAnchor, transaction: Transaction): CommentDraftAnchor | null {
  const refs = commentDraftAnchorRefs(transaction.before, anchor);
  if (!refs || anchorText(transaction.before, anchor.from, anchor.to) !== anchor.text) return null;
  const doc = transaction.doc;
  const from = positionOfBlockRef(doc, refs.from);
  const to = positionOfBlockRef(doc, refs.to);
  return from !== null && to !== null && to > from && anchorText(doc, from, to) === anchor.text ? { from, to, text: anchor.text } : null;
}

/** Whether `anchor` still names the text it holds in `doc`. */
export function commentDraftAnchorIntact(doc: ProseMirrorNode, anchor: CommentDraftAnchor): boolean {
  return (
    anchor.from < anchor.to &&
    anchor.to <= doc.content.size &&
    anchorText(doc, anchor.from, anchor.to) === anchor.text
  );
}

/** A position named by the block holding it (its `block_id`) and the offset in it. */
export type CommentDraftBlockRef = Readonly<{ blockId: string; offset: number }>;

/**
 * A new comment's anchor named by its blocks, not by document positions: what
 * a draft carries over the page read again in place (a split, a refused save,
 * an ended session -- NoteEditor's forced `discardLocalAndReload`), after which
 * the positions of before name other text. `near` is where it was, for finding
 * `text` again when its blocks are not there.
 */
export type CommentDraftAnchorRefs = Readonly<{ from: CommentDraftBlockRef; to: CommentDraftBlockRef; text: string; near: number }>;

function blockRefAt(doc: ProseMirrorNode, pos: number): CommentDraftBlockRef | null {
  if (pos < 0 || pos > doc.content.size) return null;
  const $pos = doc.resolve(pos);
  for (let depth = $pos.depth; depth >= 1; depth -= 1) {
    const blockId = $pos.node(depth).attrs?.block_id;
    if (typeof blockId === "string" && blockId) return { blockId, offset: pos - $pos.start(depth) };
  }
  return null;
}

function positionOfBlockRef(doc: ProseMirrorNode, ref: CommentDraftBlockRef): number | null {
  let found: number | null = null;
  doc.descendants((node, pos) => {
    if (found !== null) return false;
    if (node.attrs?.block_id !== ref.blockId) return true;
    const at = pos + 1 + ref.offset;
    found = ref.offset >= 0 && at <= pos + node.nodeSize - 1 ? at : -1;
    return false;
  });
  return found === null || found < 0 ? null : found;
}

/** `anchor` named by its blocks in `doc`, or null when a block of it has no id. */
export function commentDraftAnchorRefs(doc: ProseMirrorNode, anchor: CommentDraftAnchor): CommentDraftAnchorRefs | null {
  const from = blockRefAt(doc, anchor.from);
  const to = blockRefAt(doc, anchor.to);
  return from && to ? { from, to, text: anchor.text, near: anchor.from } : null;
}

/**
 * The anchor `refs` name in `doc`, only when its very blocks hold its very text
 * at the same offsets; else null -- never the same words found elsewhere (the
 * new-comment layer: a view still filling in has not its blocks yet, and is
 * asked again as it fills).
 */
export function commentDraftAnchorFromRefsExact(doc: ProseMirrorNode, refs: CommentDraftAnchorRefs): CommentDraftAnchor | null {
  const from = positionOfBlockRef(doc, refs.from);
  const to = positionOfBlockRef(doc, refs.to);
  return from !== null && to !== null && to > from && anchorText(doc, from, to) === refs.text ? { from, to, text: refs.text } : null;
}

/** The anchor `refs` name in `doc` (the page read again), when its text is still there; else null. */
export function commentDraftAnchorFromRefs(doc: ProseMirrorNode, refs: CommentDraftAnchorRefs): CommentDraftAnchor | null {
  const from = positionOfBlockRef(doc, refs.from);
  const to = positionOfBlockRef(doc, refs.to);
  if (from !== null && to !== null && to > from && anchorText(doc, from, to) === refs.text) {
    return { from, to, text: refs.text };
  }
  return relocate(doc, refs.text, from ?? refs.near);
}
