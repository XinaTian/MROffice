/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useLayoutEffect, useRef } from "react";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { TextSelection } from "@tiptap/pm/state";
import type { Editor } from "@tiptap/core";

interface EditorPlace {
  readonly pageId: string;
  readonly doc: ProseMirrorNode;
  readonly from: number;
  readonly to: number;
  readonly hadFocus: boolean;
  readonly scroller: HTMLElement | null;
  readonly scrollTop: number;
  readonly at: number;
}

/** How long after the old editor went its place is still given to a new one. */
const PLACE_KEPT_MS = 10_000;
/** Frames a new editor may take to hold the document (about 10 s). */
const HYDRATION_FRAMES = 600;
 
const HYDRATION_WAIT_MS = 10_000;

















const AUTHOR_EVENTS = ["keydown", "beforeinput", "compositionstart", "mousedown", "pointerdown", "touchstart", "wheel", "mrai-held-keys-typing"] as const;
function continuityYieldsToAuthorOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsContinuityYieldsToAuthorOff?: boolean }).__docsContinuityYieldsToAuthorOff === true;
}

/** A place by the block it is in (the innermost one with an id) and the offset into it. */
interface BlockPlace { readonly blockId: string; readonly offset: number }
function blockPlaceOf(doc: ProseMirrorNode, pos: number): BlockPlace | null {
  try {
    const resolved = doc.resolve(Math.max(0, Math.min(pos, doc.content.size)));
    for (let depth = resolved.depth; depth > 0; depth -= 1) {
      const id = (resolved.node(depth).attrs as { block_id?: unknown }).block_id;
      if (typeof id === "string" && id) return { blockId: id, offset: resolved.pos - resolved.start(depth) };
    }
  } catch {
    // no place to read
  }
  return null;
}
/** Where `place` is in `doc`: null when its block is not there (never a guess). */
function positionOfBlockPlace(doc: ProseMirrorNode, place: BlockPlace): number | null {
  let found: number | null = null;
  doc.descendants((node, pos) => {
    if (found !== null) return false;
    if ((node.attrs as { block_id?: unknown }).block_id === place.blockId) {
      found = pos + 1 + Math.min(place.offset, node.content.size);
      return false;
    }
    return true;
  });
  return found;
}

const TEXT_BREAK = "\n";
const LEAF_TEXT = "￼";

function textOffset(doc: ProseMirrorNode, pos: number): number {
  return doc.textBetween(0, Math.max(0, Math.min(pos, doc.content.size)), TEXT_BREAK, LEAF_TEXT).length;
}

/** The first position of `doc` whose text before it is `offset` long (the end when it is shorter). */
export function positionAtTextOffset(doc: ProseMirrorNode, offset: number): number {
  let low = 0;
  let high = doc.content.size;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (textOffset(doc, middle) < offset) low = middle + 1;
    else high = middle;
  }
  return low;
}

function scrollerOf(element: HTMLElement): HTMLElement | null {
  const view = element.ownerDocument.defaultView;
  for (let node = element.parentElement; node && view; node = node.parentElement) {
    const overflow = view.getComputedStyle(node).overflowY;
    if ((overflow === "auto" || overflow === "scroll" || overflow === "overlay") && node.scrollHeight > node.clientHeight) {
      return node;
    }
  }
  return null;
}

function capturePlace(editor: Editor, pageId: string): EditorPlace | null {
  try {
    const dom = editor.view.dom as HTMLElement;
    const scroller = scrollerOf(dom);
    const { from, to } = editor.state.selection;
    return {
      pageId,
      doc: editor.state.doc,
      from,
      to,
      hadFocus: editor.view.hasFocus(),
      scroller,
      scrollTop: scroller?.scrollTop ?? 0,
      at: performance.now(),
    };
  } catch {
    return null;
  }
}

function restorePlace(editor: Editor, place: EditorPlace): void {
  let frames = 0;
  const began = performance.now();
  const yields = !continuityYieldsToAuthorOff();
  const dom = editor.view.dom as HTMLElement;
  // The author's first doing in the new editor ends it (AUTHOR_EVENTS).
  let authorActed = false;
  let listening = false;
  const stopListening = () => {
    if (!listening) return;
    listening = false;
    for (const type of AUTHOR_EVENTS) dom.removeEventListener(type, onAuthor, true);
  };
  function onAuthor() {
    authorActed = true;
    stopListening();
  }
  if (yields) {
    listening = true;
    for (const type of AUTHOR_EVENTS) dom.addEventListener(type, onAuthor, { capture: true, passive: true });
  }
  // The place by its block (found again by the block's id, wherever the new
  // document holds it -- a parts view holds the body alone, and a number or
  // a count of characters into the old document names another place there).
  // A document whose blocks carry no ids is read by its text, as before.
  const fromBlock = yields ? blockPlaceOf(place.doc, place.from) : null;
  const toBlock = yields ? blockPlaceOf(place.doc, place.to) : null;
  const attempt = () => {
    if (authorActed) return;
    if (editor.isDestroyed) {
      stopListening();
      return;
    }
    const { doc } = editor.state;
    const waitedOut = frames >= HYDRATION_FRAMES || (yields && performance.now() - began >= HYDRATION_WAIT_MS);
    const same = doc.eq(place.doc);
    let from: number;
    let to: number;
    if (same) {
      from = place.from;
      to = place.to;
    } else if (fromBlock) {
      // Given as soon as the new editor holds the block; a block it never
      // holds (it is in a part not read in, or gone) is no place: none given.
      const found = positionOfBlockPlace(doc, fromBlock);
      if (found === null) {
        if (!waitedOut) {
          frames += 1;
          requestAnimationFrame(attempt);
        } else stopListening();
        return;
      }
      from = found;
      to = (toBlock ? positionOfBlockPlace(doc, toBlock) : null) ?? found;
    } else {
      // Until the new binding has filled the document there is no place to
      // give: it opens on a part of it (or none) and fills the rest in after.
      const filled = doc.textContent.length >= place.doc.textContent.length * 0.9;
      if (!filled && !waitedOut) {
        frames += 1;
        requestAnimationFrame(attempt);
        return;
      }
      const fromOffset = textOffset(place.doc, place.from);
      const toOffset = textOffset(place.doc, place.to);
      // Past the end of what the new document holds: its end is not the place.
      if (yields && Math.max(fromOffset, toOffset) > textOffset(doc, doc.content.size)) {
        stopListening();
        return;
      }
      from = positionAtTextOffset(doc, fromOffset);
      to = positionAtTextOffset(doc, toOffset);
    }
    try {
      const selection = TextSelection.between(doc.resolve(Math.min(from, doc.content.size)), doc.resolve(Math.min(to, doc.content.size)));
      editor.view.dispatch(editor.state.tr.setSelection(selection).setMeta("addToHistory", false));
    } catch {
      // A place the new document cannot hold: it keeps its own caret.
    }
    const scroller = place.scroller?.isConnected ? place.scroller : scrollerOf(editor.view.dom as HTMLElement);
    if (place.hadFocus) {
      try {
        (editor.view.dom as HTMLElement).focus({ preventScroll: true });
      } catch {
        // A view that cannot take the focus is left without it.
      }
    }
    if (scroller) {
      scroller.scrollTop = place.scrollTop;
      // Once more after the frame the new editor lays itself out in.
      requestAnimationFrame(() => {
        stopListening();
        if (!authorActed && scroller.isConnected) scroller.scrollTop = place.scrollTop;
      });
    } else stopListening();
  };
  requestAnimationFrame(attempt);
}

/**
 * Keep the writer's caret, scroll and focus when `editor` is replaced by a
 * new editor of the same page (see the module note). The place is kept up to
 * date while an editor lives -- each change, focus and scroll -- so it is
 * there whichever comes first, the new editor or the old one's destruction.
 */
export function useEditorContinuity(editor: Editor | null, pageId: string): void {
  const place = useRef<(EditorPlace & { readonly editor: Editor }) | null>(null);
  useLayoutEffect(() => {
    if (!editor || editor.isDestroyed) return;
    const previous = place.current;
    if (
      previous &&
      previous.editor !== editor &&
      previous.pageId === pageId &&
      performance.now() - previous.at < PLACE_KEPT_MS
    ) {
      restorePlace(editor, previous);
    }
    let scroller: HTMLElement | null = null;
    const record = () => {
      if (editor.isDestroyed) return;
      const captured = capturePlace(editor, pageId);
      if (!captured) return;
      remember(captured);
    };
    // A transaction moves the caret and changes the document; the scroll
    // box and its offset are what the last full reading found (a scroll
    // fires the scroll event below, which reads them again). Finding the
    // scroll box read every ancestor's style and scroll height: a forced
    // layout per transaction, ~1 s in two minutes of a 298-page book's
    // background layout.
    const recordTransaction = () => {
      if (editor.isDestroyed) return;
      const last = place.current;
      if (!scroller || !scroller.isConnected || !last || last.editor !== editor) {
        record();
        return;
      }
      try {
        const { from, to } = editor.state.selection;
        place.current = { ...last, doc: editor.state.doc, from, to, hadFocus: editor.view.hasFocus(), at: performance.now() };
      } catch {
        record();
      }
    };
    const remember = (captured: EditorPlace) => {
      if (captured.scroller !== scroller) {
        scroller?.removeEventListener("scroll", record);
        scroller = captured.scroller;
        scroller?.addEventListener("scroll", record, { passive: true });
      }
      place.current = { ...captured, editor };
    };
    // The new editor's own first frames (its document filled, the place given
    // back) are not the writer's: recorded from then on.
    let inner = 0;
    const start = requestAnimationFrame(() => {
      inner = requestAnimationFrame(() => {
        editor.on("transaction", recordTransaction);
        editor.on("focus", record);
        editor.on("blur", record);
        record();
      });
    });
    return () => {
      cancelAnimationFrame(start);
      cancelAnimationFrame(inner);
      editor.off("transaction", recordTransaction);
      editor.off("focus", record);
      editor.off("blur", record);
      scroller?.removeEventListener("scroll", record);
    };
  }, [editor, pageId]);
}
