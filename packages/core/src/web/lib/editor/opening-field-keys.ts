/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { heldKeyOf, keepKeysForFieldNotOpened, keyWorksAControl, noteFieldOpening, type HeldKey } from "./held-keys";

/** How long a field is waited for before what was held for it is kept aside. */
export const OPENING_FIELD_WAIT_MS = 10_000;

/** `window.__docsOpeningFieldKeysOff = true`: the keys go where they fall, as before (A/B). */
export function openingFieldKeysOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsOpeningFieldKeysOff?: boolean }).__docsOpeningFieldKeysOff === true;
}

export interface OpeningFieldKeysOptions {
  /** The document's editor surface (its ProseMirror element). */
  dom: HTMLElement;
  /** Whether `element` is the field being opened. */
  isField: (element: Element) => boolean;
  waitMs?: number;
  /** Where keys no field took go; by default the document's notice. */
  keep?: (keys: HeldKey[]) => void;
}

const TEXT_FIELD_SELECTOR = "input, textarea, select, [contenteditable]:not([contenteditable='false'])";

/** A key aimed at `target` is the document's: its editor, or the page with nothing focused. */
function aimedAtDocument(target: EventTarget | null, dom: HTMLElement): boolean {
  if (!(target instanceof Element)) return true;
  const doc = dom.ownerDocument;
  if (target === doc.body || target === doc.documentElement) return true;
  if (!dom.contains(target)) return false;
  // A field of its own inside the body (an equation's, a control's) keeps its keys.
  const field = target.closest(TEXT_FIELD_SELECTOR);
  return field === null || field.contains(dom);
}

function add(keys: HeldKey[], key: HeldKey): void {
  const last = keys[keys.length - 1];
  // A Backspace takes back the character held just before it.
  if (key.kind === "backspace" && last?.kind === "text") {
    if (last.text.length > 1) last.text = last.text.slice(0, -1);
    else keys.pop();
    return;
  }
  if (key.kind === "text" && last?.kind === "text") {
    last.text += key.text;
    return;
  }
  keys.push(key);
}

/**
 * Holds the document's keys for a field about to open; returns stop (the keys
 * held so far are kept, as on a timeout). A second hold for the same surface
 * replaces the first, which hands what it held on to it.
 */
export function holdKeysForOpeningField(options: OpeningFieldKeysOptions): () => void {
  const { dom, isField } = options;
  const doc = dom.ownerDocument;
  const win = doc.defaultView;
  if (!win || openingFieldKeysOff()) return () => {};
  const previous = HOLDS.get(dom);
  const keys: HeldKey[] = previous ? previous.handOver() : [];
  let ended = false;
  const keep = options.keep ?? ((held: HeldKey[]) => keepKeysForFieldNotOpened(dom, held));
  const end = (into: HTMLElement | null) => {
    if (ended) return;
    ended = true;
    win.removeEventListener("keydown", onKey, true);
    win.removeEventListener("focusin", onFocus, true);
    win.removeEventListener("pointerdown", onPress, true);
    win.clearTimeout(timer);
    forgetOpening();
    if (HOLDS.get(dom) === hold) HOLDS.delete(dom);
    const held = keys.splice(0);
    if (!held.length) return;
    if (into) typeKeysIntoField(into, held);
    else keep(held);
  };
  const onKey = (event: KeyboardEvent) => {
    if (event.defaultPrevented || event.isComposing) return;
    const target = event.target;
    if (target instanceof Element && isField(target)) {
      end(fieldElement(target));
      return;
    }
    if (!aimedAtDocument(target, dom) || keyWorksAControl(target)) return;
    // Escape, or an arrow moving about the body: the typist left the comment
    // before it opened. What was held is kept aside, not typed into the box
    // that opens after nor into the body; the key itself goes where it would.
    if (event.key === "Escape" || event.key.startsWith("Arrow")) {
      end(null);
      return;
    }
    const key = heldKeyOf(event);
    if (!key) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    add(keys, key);
  };
  const onFocus = (event: FocusEvent) => {
    const target = event.target;
    if (!(target instanceof Element) || !isField(target)) return;
    const field = fieldElement(target);
    // After the focus has landed: the field's own focus handlers run first.
    queueMicrotask(() => end(field));
  };
  const onPress = (event: PointerEvent) => {
    const target = event.target;
    // A press on the field gives it the keyboard (onFocus); anywhere else the
    // typist moved on, and nothing held is typed where they pressed.
    if (target instanceof Element && isField(target)) return;
    end(null);
  };
  const hold = {
    handOver: () => {
      ended = true;
      forgetOpening();
      win.removeEventListener("keydown", onKey, true);
      win.removeEventListener("focusin", onFocus, true);
      win.removeEventListener("pointerdown", onPress, true);
      win.clearTimeout(timer);
      return keys.splice(0);
    },
  };
  HOLDS.set(dom, hold);
  // Keys held with the command that opened this field (the opening's hold,
  // typed as the page took input: lib/editor/held-keys typeHeldKeys) come
  // here too, before any typed since.
  const forgetOpening = noteFieldOpening(dom, (given) => {
    if (ended) return;
    keys.unshift(...given);
  });
  win.addEventListener("keydown", onKey, true);
  win.addEventListener("focusin", onFocus, true);
  win.addEventListener("pointerdown", onPress, true);
  const timer = win.setTimeout(() => end(null), options.waitMs ?? OPENING_FIELD_WAIT_MS);
  return () => end(null);
}

const HOLDS = new WeakMap<HTMLElement, { handOver: () => HeldKey[] }>();

/** The element that takes the text: the focused text field itself, or the editable around it. */
function fieldElement(target: Element): HTMLElement | null {
  const field = target.closest<HTMLElement>(TEXT_FIELD_SELECTOR);
  return field ?? (target instanceof HTMLElement ? target : null);
}

/** `keys` typed into `field` as the typist's own keys would: through the
 * browser's editing (one undo step each, the field's input events), else
 * written into a text field's value with an input event. */
export function typeKeysIntoField(field: HTMLElement, keys: readonly HeldKey[]): void {
  const doc = field.ownerDocument;
  const text = field instanceof HTMLTextAreaElement || field instanceof HTMLInputElement ? field : null;
  const editing = (command: string, value?: string): boolean => {
    if (doc.activeElement !== field && !field.contains(doc.activeElement)) return false;
    try {
      return doc.execCommand?.(command, false, value) === true;
    } catch {
      return false;
    }
  };
  const write = (insert: string, before: number, after: number) => {
    if (!text) return;
    const start = text.selectionStart ?? text.value.length;
    const end = text.selectionEnd ?? start;
    const from = start === end ? Math.max(0, start - before) : start;
    const to = start === end ? Math.min(text.value.length, end + after) : end;
    text.setRangeText(insert, from, to, "end");
    text.dispatchEvent(new InputEvent("input", {
      bubbles: true,
      inputType: insert ? "insertText" : before ? "deleteContentBackward" : "deleteContentForward",
      data: insert || null,
    }));
  };
  for (const key of keys) {
    if (key.kind === "text") {
      if (!editing("insertText", key.text)) write(key.text, 0, 0);
    } else if (key.kind === "backspace") {
      if (!editing("delete")) write("", 1, 0);
    } else if (key.kind === "delete") {
      if (!editing("forwardDelete")) write("", 0, 1);
    } else if (key.kind === "enter") {
      // The field's own Enter first (a box may post on it); a new line otherwise.
      const pressed = new KeyboardEvent("keydown", { key: "Enter", code: "Enter", shiftKey: key.shift, bubbles: true, cancelable: true });
      if (field.dispatchEvent(pressed) && !(text instanceof HTMLInputElement)) {
        if (!editing("insertLineBreak")) write("\n", 0, 0);
      }
    }
  }
}
