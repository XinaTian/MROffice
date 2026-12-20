"use client";





















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { reportInputOutsideDocument } from "../../../lib/input-outside-document";
import { keepWordsForPage } from "../../../lib/editor/held-keys";

export const NEW_COMMENT_STRAY_SOURCE = "comment";

export function newCommentStrayKeysOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentStrayKeysOff?: boolean }).__docsNewCommentStrayKeysOff === true;
}

/** `window.__docsNewCommentGiveBackOff = true`: the keyboard is not given back to the box (the keys are still held back from the page). */
function giveBackOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentGiveBackOff?: boolean }).__docsNewCommentGiveBackOff === true;
}

/** `window.__docsNewCommentGiveBackMidCompositionOff = true`: the keyboard is given back as before, even in the middle of a word
 * being composed in the page. */
function giveBackMidCompositionOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentGiveBackMidCompositionOff?: boolean }).__docsNewCommentGiveBackMidCompositionOff === true;
}

/** `window.__docsNewCommentEscapeLeavesOff = true`: Escape is not taken as the author's own way out of the box (as before). */
function escapeLeavesOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentEscapeLeavesOff?: boolean }).__docsNewCommentEscapeLeavesOff === true;
}

/** `window.__docsNewCommentGuardArmsOnUseOff = true`: the guard holds keys back and gives the keyboard back from the moment
 * the box opens, as before (also for the pane's standing box no author has entered). */
function guardArmsOnUseOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentGuardArmsOnUseOff?: boolean }).__docsNewCommentGuardArmsOnUseOff === true;
}

/** The keyboard is given back to the box at most this often for one box, and not twice within this gap. */
const GIVE_BACK_MAX = 2;
const GIVE_BACK_GAP_MS = 300;

const HELD_INPUT_TYPES = new Set(["insertText", "insertFromPaste", "insertFromDrop", "insertReplacementText"]);

/**
 * Hold back what is typed into the page while the box `box` is open and its
 * author has not left it. `windowId` and `pageId` say where it is kept. Returns
 * the release (the box closed or unmounted).
 */
export function guardNewCommentStrayKeys(box: HTMLElement, pageId: string | null, windowId: string | null, isOpen: () => boolean = () => true,
  options: { armedAtStart?: boolean } = {}): () => void {
  const doc = box.ownerDocument;
  if (newCommentStrayKeysOff() || !pageId) return () => undefined;
  let moved = false;
  // Whether the author has used this box: it had the keyboard once since it opened. The pane's standing box (opened with
  // focus:false on a page with no comment yet, CommentsPanel) is nobody's until the author enters it: until then the guard
  
  // without comments and the keyboard put in the page by the application -- the page's own focus as it opens, a caret handed
  // back -- what the author typed was kept beside the page as typing not placed instead of going into the document, and the
  
  let armed = options.armedAtStart !== false || guardArmsOnUseOff() ||
    // (the author is in the box already: a guard set up again around a box that has the keyboard)
    (doc.activeElement instanceof Node && box.contains(doc.activeElement));
  let held = 0;
  let gaveBack = 0;
  let lastGaveBack = 0;
  // A word being composed with an input method in the page (between its compositionstart and compositionend), and a give-back
  // that came while it was: moving the keyboard then ends the composition where it stands and commits the pinyin as text
  
  // decided again on the next frame.
  let composingInPage = false;
  let giveBackWaiting = false;
  const inBox = (target: EventTarget | null) => target instanceof Node && box.contains(target);
  const author = (event: Event) => {
    if (!inBox(event.target)) moved = true;
  };
  const key = (event: KeyboardEvent) => {
    // The author's own way out by keyboard (Tab, Shift+Tab, F6), from the box or from elsewhere: the page takes the keyboard and keeps it.
    if (event.key === "Tab" || event.key === "F6") moved = true;
    // Escape is the author's own way out too (the box put away, or Escape used in the page): the caret the layer hands back to
    // the page afterwards is not taken back into the box, and the page's keys are not held back from it. Not an Escape that
    // only cancels a word being composed (the input method's own use of it).
    if (event.key === "Escape" && !event.isComposing && event.keyCode !== 229 && !escapeLeavesOff()) moved = true;
  };
  const back = (event: Event) => {
    if (inBox(event.target)) { moved = false; armed = true; return; }
    if (!armed) return;
    
    
    if (moved || giveBackOff()) return;
    const target = event.target;
    if (!(target instanceof Element) || !target.closest(".ProseMirror")) return;
    const area = box.querySelector<HTMLTextAreaElement>("textarea");
    if (!area || !area.isConnected) return;
    // At most twice for one box, and not twice within GIVE_BACK_GAP_MS: a page that keeps taking the keyboard back is the page's (no
    // tug of war, no key landing half way); and never once the box is put away or posted (Esc, Ctrl+Enter: the page takes the keyboard then).
    const now = Date.now();
    if (gaveBack >= GIVE_BACK_MAX || now - lastGaveBack < GIVE_BACK_GAP_MS) return;
    window.setTimeout(() => giveBack(area), 0);
  };
  const giveBack = (area: HTMLTextAreaElement) => {
    if (moved || !isOpen() || !area.isConnected || doc.activeElement === area) return;
    if (composingInPage && !giveBackMidCompositionOff()) { giveBackWaiting = true; return; }
    gaveBack += 1; lastGaveBack = Date.now();
    area.focus();
  };
  const composeStart = (event: Event) => {
    const target = event.target;
    if (inBox(target) || !(target instanceof Element) || !target.closest(".ProseMirror")) return;
    composingInPage = true;
  };
  const composeEnd = () => {
    if (!composingInPage) return;
    composingInPage = false;
    if (!giveBackWaiting) return;
    giveBackWaiting = false;
    // Decided again once the editor has read the composed word back: still the page's keyboard, the box still open, the author
    // still not moved away (their own press in the page meanwhile keeps the keyboard where it is).
    window.requestAnimationFrame(() => {
      if (composingInPage) { giveBackWaiting = true; return; }
      const area = box.querySelector<HTMLTextAreaElement>("textarea");
      const active = doc.activeElement;
      if (!area || !(active instanceof Element) || !active.closest(".ProseMirror")) return;
      giveBack(area);
    });
  };
  const before = (event: Event) => {
    if (!armed || moved || inBox(event.target)) return;
    const target = event.target;
    if (!(target instanceof Element) || !target.closest(".ProseMirror")) return;
    const input = event as InputEvent;
    if (!HELD_INPUT_TYPES.has(input.inputType)) return;
    const text = typeof input.data === "string" && input.data !== ""
      ? input.data : input.dataTransfer?.getData("text/plain") ?? "";
    if (!text) return;
    event.preventDefault();
    event.stopPropagation();
    keepWordsForPage(doc, pageId, [text]);
    held += 1;
    if (windowId) reportInputOutsideDocument(windowId, NEW_COMMENT_STRAY_SOURCE, held);
  };
  doc.addEventListener("pointerdown", author, true);
  doc.addEventListener("mousedown", author, true);
  doc.addEventListener("touchstart", author, true);
  doc.addEventListener("keydown", key, true);
  doc.addEventListener("focusin", back, true);
  doc.addEventListener("beforeinput", before, true);
  doc.addEventListener("compositionstart", composeStart, true);
  doc.addEventListener("compositionend", composeEnd, true);
  return () => {
    doc.removeEventListener("compositionstart", composeStart, true);
    doc.removeEventListener("compositionend", composeEnd, true);
    doc.removeEventListener("pointerdown", author, true);
    doc.removeEventListener("mousedown", author, true);
    doc.removeEventListener("touchstart", author, true);
    doc.removeEventListener("keydown", key, true);
    doc.removeEventListener("focusin", back, true);
    doc.removeEventListener("beforeinput", before, true);
    // The kept words stand in their own notice (insert, copy, discard): the window is not "Saved" while it does.
    if (windowId && held > 0) {
      const id = windowId;
      const look = window.setInterval(() => {
        if (doc.querySelector("[data-held-keys-notice]")) return;
        window.clearInterval(look);
        reportInputOutsideDocument(id, NEW_COMMENT_STRAY_SOURCE, 0);
      }, 1000);
    }
  };
}
