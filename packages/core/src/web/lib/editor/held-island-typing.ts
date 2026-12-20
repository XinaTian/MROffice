/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { insideEditablePreviewLayer } from "../document-import/editable-first-pages";

import {
  HELD_KEYS_ISLAND_EVENT,
  NOTE_SLICE_START_ATTR,
  type HeldIslandReplay,
  type HeldIslandTarget,
  type HeldKey,
} from "./held-keys";

function islandTrace(step: string): void {
  if (typeof window === "undefined") return;
  const holder = window as Window & { __docsIslandTrace?: string[] };
  (holder.__docsIslandTrace ??= []).push(`${Math.round(performance.now())}:${step}`);
  if (holder.__docsIslandTrace.length > 80) holder.__docsIslandTrace.shift();
}

function opensForTyping(island: HTMLElement): boolean {
  const editable = island.getAttribute("contenteditable");
  return editable === "true" || editable === "" || editable === "plaintext-only";
}

function shown(island: HTMLElement): boolean {
  try {
    const check = (island as HTMLElement & { checkVisibility?: (options?: { visibilityProperty?: boolean }) => boolean }).checkVisibility;
    if (typeof check === "function") return check.call(island, { visibilityProperty: true });
    return (island.ownerDocument.defaultView?.getComputedStyle(island).visibility ?? "visible") !== "hidden";
  } catch {
    return true;
  }
}

/** The caret of `island` after `offset` characters of its text. */
function placeCaret(island: HTMLElement, offset: number): void {
  const doc = island.ownerDocument;
  const selection = doc.getSelection();
  if (!selection) return;
  const range = doc.createRange();
  const walker = doc.createTreeWalker(island, 4 /* NodeFilter.SHOW_TEXT */);
  let left = Math.max(0, offset);
  let last: Text | null = null;
  let placed = false;
  for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null) {
    last = text;
    if (left <= text.data.length) {
      range.setStart(text, left);
      placed = true;
      break;
    }
    left -= text.data.length;
  }
  if (!placed) {
    if (last) range.setStart(last, last.data.length);
    else range.selectNodeContents(island);
  }
  range.collapse(true);
  selection.removeAllRanges();
  selection.addRange(range);
}

/** One edit at the caret of `island`, as the keyboard makes it: the browser's
 * own editing where it has one, else on the text with the `input` event told. */
function editAtCaret(island: HTMLElement, edit: { insert: string } | { remove: "back" | "forward" }): void {
  const doc = island.ownerDocument;
  const command = "insert" in edit ? "insertText" : edit.remove === "back" ? "delete" : "forwardDelete";
  try {
    if (typeof doc.execCommand === "function" && doc.execCommand(command, false, "insert" in edit ? edit.insert : undefined)) return;
  } catch {
    // no editing of its own here: on the text below
  }
  const selection = doc.getSelection();
  if (!selection || selection.rangeCount === 0 || !island.contains(selection.anchorNode)) return;
  const range = selection.getRangeAt(0);
  const caretAt = (node: Node, at: number) => {
    const caret = doc.createRange();
    caret.setStart(node, at);
    caret.collapse(true);
    selection.removeAllRanges();
    selection.addRange(caret);
  };
  if (!range.collapsed) range.deleteContents();
  const node = range.startContainer;
  const at = range.startOffset;
  if ("insert" in edit) {
    if (node.nodeType === 3) {
      (node as Text).insertData(at, edit.insert);
      caretAt(node, at + edit.insert.length);
    } else {
      const text = doc.createTextNode(edit.insert);
      node.insertBefore(text, node.childNodes[at] ?? null);
      caretAt(text, edit.insert.length);
    }
  } else {
    if (node.nodeType !== 3) return;
    const text = node as Text;
    if (edit.remove === "back" ? at === 0 : at >= text.data.length) return;
    const from = edit.remove === "back" ? at - 1 : at;
    text.deleteData(from, 1);
    caretAt(text, from);
  }
  const Input = doc.defaultView?.InputEvent ?? doc.defaultView?.Event;
  if (Input) island.dispatchEvent(new Input("input", { bubbles: true }));
}

/**
 * Types `keys` into `island` after `offset` characters of its text: the island
 * takes the focus with its caret there and each key is typed as the keyboard
 * types it, so the island's own `input` handling (its later writing to the
 * document) runs. Returns how many keys, from the first, are in: -1 when the
 * island did not take the caret (the caller holds on and asks again), -2 when
 * it is not shown yet (the page is still opening). The run ends at the first
 * key that changes nothing, at an Enter or a Tab (they leave such an island or
 * break its line: what follows is kept for the typist, not guessed), and when
 * the caret is gone from the island.
 */
export function typeHeldKeysIntoIsland(island: HTMLElement, offset: number, keys: readonly HeldKey[]): number {
  if (!island.isConnected || !opensForTyping(island)) return -1;
  if (!shown(island)) return -2;
  island.focus({ preventScroll: true });
  placeCaret(island, Math.min(Math.max(0, offset), (island.textContent ?? "").length));
  const doc = island.ownerDocument;
  const caretIn = () => {
    const selection = doc.getSelection();
    return doc.activeElement === island && !!selection && selection.rangeCount > 0 && island.contains(selection.anchorNode);
  };
  if (!caretIn()) return -1;
  let done = 0;
  for (const key of keys) {
    if (key.kind === "text") {
      if (key.text.length > 0) {
        const before = island.textContent ?? "";
        editAtCaret(island, { insert: key.text });
        if ((island.textContent ?? "") === before) break;
      }
    } else if (key.kind === "backspace") editAtCaret(island, { remove: "back" });
    else if (key.kind === "delete") editAtCaret(island, { remove: "forward" });
    else if (key.kind === "enter" || key.kind === "tab") break;
    done += 1;
    if (!caretIn()) break;
  }
  islandTrace(`island-typed done=${done}/${keys.length}`);
  return done;
}

/** The note's body in the page for `target` and the caret's place in it. */
function noteIslandFor(dom: HTMLElement, target: HeldIslandTarget): { island: HTMLElement; offset: number } | "none" | "closed" {
  const cut = target.id.lastIndexOf("@");
  const noteId = cut < 0 ? target.id : target.id.slice(0, cut);
  const sliceStart = cut < 0 ? 0 : Number(target.id.slice(cut + 1)) || 0;
  // The notes of a page are drawn on its sheet, around the editor's element.
  let root: Element = dom;
  const all = (): HTMLElement[] => Array.from(root.querySelectorAll<HTMLElement>("[data-footnote-body]"))
    .filter((body) => body.getAttribute("data-footnote-body") === noteId && !insideEditablePreviewLayer(body));
  let bodies = all();
  while (bodies.length === 0 && root.parentElement && !root.hasAttribute("data-window-id")) {
    root = root.parentElement;
    bodies = all();
  }
  if (bodies.length === 0) return "none";
  const startOf = (body: HTMLElement) => Number(body.getAttribute(NOTE_SLICE_START_ATTR) ?? "0") || 0;
  const same = bodies.find((body) => startOf(body) === sliceStart);
  const whole = sliceStart + target.offset;
  const island = same ?? bodies.find((body) => {
    const start = startOf(body);
    return whole >= start && whole <= start + (body.textContent ?? "").length;
  }) ?? null;
  if (!island) return "none";
  if (!opensForTyping(island)) return "closed";
  return { island, offset: same ? target.offset : whole - startOf(island) };
}

/** The cover's field in the page for `target`. */
function coverIslandFor(dom: HTMLElement, target: HeldIslandTarget): { island: HTMLElement; offset: number } | "none" | "closed" {
  const cut = target.id.lastIndexOf("#");
  const field = cut < 0 ? target.id : target.id.slice(0, cut);
  const index = cut < 0 ? 0 : Number(target.id.slice(cut + 1)) || 0;
  const island = Array.from(dom.querySelectorAll<HTMLElement>("[data-cover-field]"))
    .filter((copy) => copy.getAttribute("data-cover-field") === field)[index] ?? null;
  if (!island) return "none";
  if (!opensForTyping(island)) return "closed";
  return { island, offset: target.offset };
}

/**
 * The page's editor (`dom`, its element) answers for the notes ("footnote") or
 * the cover's fields ("cover") of its document when the window asks where the
 * keys held for one go (HELD_KEYS_ISLAND_EVENT). An editor that is itself the
 * first pages of an import answers nothing. Returns the way to stop.
 */
export function answerHeldKeysForIslands(
  dom: HTMLElement,
  kind: "footnote" | "cover",
  takesInput: () => boolean,
): () => void {
  const onHeldKeys = (event: Event) => {
    const replay = (event as CustomEvent<HeldIslandReplay | undefined>).detail;
    if (!replay || replay.taken || replay.target.kind !== kind) return;
    if (insideEditablePreviewLayer(dom)) return;
    // The page does not take input yet: its opening, not the island's time.
    if (!takesInput()) {
      replay.wait = true;
      replay.opening = true;
      return;
    }
    const found = kind === "footnote" ? noteIslandFor(dom, replay.target) : coverIslandFor(dom, replay.target);
    // Not in the page (now, or yet -- its sheet may not be drawn), or drawn
    // and not opened for typing yet: the window holds on for the island's
    // time; past it the keys are kept and shown to insert or copy.
    if (found === "none" || found === "closed") {
      replay.wait = true;
      return;
    }
    const done = typeHeldKeysIntoIsland(found.island, found.offset, replay.keys);
    if (done < 0) {
      replay.wait = true;
      if (done === -2) replay.opening = true;
      return;
    }
    replay.taken = true;
    replay.typed = done;
  };
  dom.addEventListener(HELD_KEYS_ISLAND_EVENT, onHeldKeys);
  return () => dom.removeEventListener(HELD_KEYS_ISLAND_EVENT, onHeldKeys);
}
