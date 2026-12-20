/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Selection, TextSelection } from "@tiptap/pm/state";
import type { EditorView } from "@tiptap/pm/view";

import { wordShortcutCommand } from "../../components/console/editor/native-document/wordKeyboardShortcuts";
import { insideEditablePreviewLayer } from "../document-import/editable-first-pages";
import { onRecountInputOutsideDocument, registerInputOutsideDocumentActions, reportInputOutsideDocument, type InputOutsideDocumentActions } from "../input-outside-document";
import { isMacPlatform } from "../mac-platform";
import { reportOfficeExperience } from "../office-experience-report";
import { autoRecoverKeptTypingStands, forgetAutoRecoverKeptTyping, keepAutoRecoverKeptTyping, listAutoRecoverKeptTyping } from "../autorecover-store";

/**
 * What is typed into a document window before its editor exists goes in when the
 * pages show (Word's type-ahead): a window opens at once and its editor a moment
 * later, and the keys of that moment reached nothing.
 *
 * Only plain characters, only in the window in front, and only while nothing else
 * has the focus: a key meant for another field is that field's.
 */
const LONGEST_HOLD_MS = 30_000;

/** Whether `event` types a character, with nothing else (the holder's rule). */
export function keyTypesCharacter(event: KeyboardEvent): boolean {
  return (
    !event.defaultPrevented &&
    !event.isComposing &&
    !event.metaKey &&
    !event.ctrlKey &&
    !event.altKey &&
    event.key.length === 1
  );
}

/** Whether the keys of this moment belong to `host` (its window, or the page). */
export function hostHasTheKeyboard(host: Element | null | undefined, doc: Document): boolean {
  if (!host) return false;
  const active = doc.activeElement;
  return !active || active === doc.body || host.contains(active);
}







const EDITABLE_SELECTOR = "[contenteditable]:not([contenteditable='false'])";
/** A field of a window's own, whose keys are its own. */
const OWN_FIELD_SELECTOR = `input, textarea, select, ${EDITABLE_SELECTOR}, [role='dialog']`;







const CONTROL_SELECTOR = [
  "button", "a[href]", "[role='button']", "[role='menu']", "[role='menuitem']", "[role='menuitemcheckbox']",
  "[role='menuitemradio']", "[role='tab']", "[role='combobox']", "[role='listbox']", "[role='option']",
].join(", ");
type ControlKeysSwitch = Window & { __docsHeldKeysSkipControlsOff?: unknown };

/** Whether a key aimed at `target` works a control of the window's own (see
 * CONTROL_SELECTOR) rather than the document. On by default;
 * `window.__docsHeldKeysSkipControlsOff = true` holds them for the page again. */
export function keyWorksAControl(target: EventTarget | null): boolean {
  if (!(target instanceof Element)) return false;
  if (typeof window !== "undefined" && (window as ControlKeysSwitch).__docsHeldKeysSkipControlsOff) return false;
  return target.closest(CONTROL_SELECTOR) !== null;
}

/**
 * The window hold (a document window opening: a file double-clicked, an import's
 * window, a page's window before its editor exists). It starts as soon as the window
 * is up -- before the page exists, while the file is still being read -- and holds
 * the keys a typist uses (characters, Enter, Backspace, Delete, Tab, the arrows, the
 * formatting shortcuts) in the order typed, until the document's editor takes them
 * (`takeHeldKeysForWindow`) once it takes input. A window that becomes another (an
 * import's window swapped for its page's, `in_place_of`) passes its keys on.
 * Nothing it held is ever dropped silently: past its time it stops listening and
 * keeps what it has for the editor, or for the window to show (`heldKeysText`).
 * While nothing else has the focus the window gets a capture field of its own, so an
 * input method composes into it and its committed text is held whole.
 */



type WindowHold = {
  windowId: string;
  keys: HeldKey[];
  listening: boolean;
  stop: () => void;
  /** The capture field placed again in the window that holds now. */
  placeCapture: () => void;
  /** An input method composing in the hold's field as it ends: the field is
   * left to finish (not taken from under the typist), and its word, whole at
   * the commit, goes to `deliver` (true); false when nothing is composing. */
  handOffComposition: (deliver: (keys: HeldKey[]) => void) => boolean;
  /** Listens again, for another LONGEST_HOLD_MS. */
  relisten: () => void;
  /** Its window is not the one in front now: its listeners, field and timers go,
   * its keys, copy and notice stay (`heldBehind`); `resume` takes it up again. */
  suspend: () => void;
  resume: () => void;
  /** Held until an editor takes the keys, while its window is there. */
  untilTaken: boolean;
  /** Held while its shared document window checks its write verdict
   * (`beginVerdictHold`): it listens until the check ends (`endVerdictHold`). */
  verdictCheck?: boolean;
  /** What began such a hold: the verdict check, or the window's editor not
   * taking input (`watchDocumentWindowInput`, which ends its own). */
  pausedBy?: "verdict" | "input";
  /** Holds one more key, as its own listener would have. */
  take: (key: HeldKey) => void;
  /** Its window was not there at the last look. */
  goneOnce: boolean;
  /** What its keys were kept as when it stopped listening with them untaken. */
  keptAtExpiry?: KeptRecord | { readonly pageId: null } | null;
  /** When the first of its keys not yet placed nor kept was held (`UNPLACED_KEEP_MS`). */
  unplacedSince?: number | null;
  /** The window element last seen holding (`holdHost`): a window renamed under
   * it (the server's desk names it its page's window) is still this element. */
  host: HTMLElement | null;
  /** The page of the window it holds for, as that window said (`data-page-id`). */
  pageId: string | null;
  /** When its window was first looked for and not there, until one is again (`swapCatching`). */
  goneAt: number | null;
  /** When it went on in a window that took the gone one's place (`swappedWindow`). */
  swappedAt: number | null;
};
let held: WindowHold | null = null;

/** A held shortcut that could not be typed safely later (Undo, Save, ...): not
 * typed, and recorded here (and on `window.__heldKeysDropped`). */
const droppedShortcuts: string[] = [];
export function heldShortcutsDropped(): readonly string[] {
  return droppedShortcuts;
}

/** The shortcuts typed again after the hold: formatting at the caret, nothing that
 * reaches past it (Undo would undo the opening's own steps, Save has no page yet). */
const SAFE_HELD_SHORTCUTS = new Set(["Mod-b", "Mod-i", "Mod-u"]);
const ARROW_KEYS = new Set(["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"]);

const PLACE_KEYS: ReadonlySet<string> = new Set<PlaceKey>(["Escape", "F2", "Enter", "Home", "End", "PageUp", "PageDown",
  "ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown", "Backspace", "Delete"]);
const MODIFIER_KEYS = new Set(["Shift", "Control", "Alt", "AltGraph", "Meta", "CapsLock", "NumLock", "ScrollLock", "Fn", "FnLock", "Hyper", "Super", "Symbol", "SymbolLock"]);
/** The key held for `event` in a window whose editor says where its keys are
 * pressed: what `openingKeyOf` holds, the keys that move or end an entry there,
 * and for any other an "unhandled" in its place (never prevented: the app's and
 * the browser's own keys act). Null: nothing is kept of it -- a modifier alone, a
 * composition's key, a copy or a save (they change nothing that is typed). */
function placedKeyOf(event: KeyboardEvent): HeldKey | null {
  if (event.defaultPrevented || event.isComposing || event.key === "Process" || event.key === "Dead" || event.keyCode === 229) return null;
  if (MODIFIER_KEYS.has(event.key)) return null;
  const mod = event.metaKey || event.ctrlKey;
  const plain = openingKeyOf(event);
  // (An arrow with Ctrl or Cmd is a jump there, not `openingKeyOf`'s arrow.)
  // (A Word command held for a document is not this window's: it stays "unhandled" here, as before.)
  if (plain !== null && plain !== "drop" && plain.kind !== "command" && !(mod && plain.kind === "arrow")) return plain;
  if (PLACE_KEYS.has(event.key) && !event.altKey) return { kind: "key", key: event.key as PlaceKey, shift: event.shiftKey, mod };
  if (mod && !event.altKey && !event.shiftKey && (event.key.toLowerCase() === "c" || event.key.toLowerCase() === "s")) return null;
  return { kind: "unhandled", name: shortcutName(event) };
}
/** Something typed is among `keys`, not only the places of what was not held. */
function holdsTyping(keys: readonly HeldKey[]): boolean {
  return keys.some((key) => key.kind !== "unhandled" && key.kind !== "pointer" && key.kind !== "command");
}

function shortcutName(event: KeyboardEvent): string {
  const mod = event.metaKey || event.ctrlKey ? "Mod-" : "";
  const alt = event.altKey ? "Alt-" : "";
  const shift = event.shiftKey && event.key.length !== 1 ? "Shift-" : "";
  return `${mod}${alt}${shift}${event.key.length === 1 ? event.key.toLowerCase() : event.key}`;
}

/** The key an opening window holds for `event`: "drop" for a shortcut it will not
 * type later (recorded), null for one it leaves alone (a composition's own keys, a
 * modifier alone, a function key). */
export function openingKeyOf(event: KeyboardEvent): HeldKey | "drop" | null {
  if (event.defaultPrevented || event.isComposing || event.key === "Process" || event.keyCode === 229) return null;
  const command = heldCommandOf(event);
  if (command) return command;
  if (event.metaKey || event.ctrlKey) {
    if (event.key.length !== 1 && !ARROW_KEYS.has(event.key) && event.key !== "Backspace" && event.key !== "Delete") return null;
    const name = shortcutName(event);
    return SAFE_HELD_SHORTCUTS.has(name) ? { kind: "shortcut", name } : "drop";
  }
  if (event.key === "Tab" && !event.altKey) return { kind: "tab", shift: event.shiftKey };
  if (ARROW_KEYS.has(event.key) && !event.altKey && !event.shiftKey) return { kind: "arrow", key: event.key as ArrowKey };
  return heldKeyOf(event);
}












export function heldCommandsOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsHeldCommandsOff?: boolean }).__docsHeldCommandsOff === true;
}
function heldCommandOf(event: KeyboardEvent): HeldKey | null {
  if (heldCommandsOff() || typeof event.code !== "string") return null;
  const command = wordShortcutCommand(event, isMacPlatform());
  return command ? { kind: "command", command } : null;
}

/** What runs a held Word command for a document editor (its toolbar's own
 * shortcut runner, `registerHeldCommandRunner`): true when it ran. */
export type HeldCommandRunner = (command: string) => boolean;
const commandRunners = new WeakMap<object, HeldCommandRunner>();
/** `run` runs the Word commands held for the editor whose surface is `dom`. */
export function registerHeldCommandRunner(dom: object, run: HeldCommandRunner): () => void {
  commandRunners.set(dom, run);
  return () => {
    if (commandRunners.get(dom) === run) commandRunners.delete(dom);
  };
}
/** A field a command opened for the editor whose surface is `dom` (a new
 * comment's box, a new note's body: lib/editor/opening-field-keys), waiting
 * for the keyboard: what was typed after the command goes there. */
const openingFields = new WeakMap<object, (keys: HeldKey[]) => void>();
export function noteFieldOpening(dom: object, take: (keys: HeldKey[]) => void): () => void {
  openingFields.set(dom, take);
  return () => {
    if (openingFields.get(dom) === take) openingFields.delete(dom);
  };
}

function windowElement(doc: Document, windowId: string): HTMLElement | null {
  return doc.querySelector<HTMLElement>(`.wm-window[data-window-id="${CSS.escape(windowId)}"]`);
}










function holdHost(doc: Document, follow = true): HTMLElement | null {
  if (!held || held.windowId === OPENING_WINDOW) return null;
  const byId = windowElement(doc, held.windowId);
  const host = byId ?? (held.host?.isConnected ? held.host : null) ?? (follow ? swappedWindow(doc) : null);
  if (host) {
    held.host = host;
    held.pageId = host.dataset.pageId || held.pageId;
    held.goneAt = null;
    return host;
  }
  held.goneAt ??= Date.now();
  return null;
}












function swappedWindow(doc: Document): HTMLElement | null {
  if (!held?.pageId) return null;
  const same = Array.from(doc.querySelectorAll<HTMLElement>(`.wm-window[data-page-id="${CSS.escape(held.pageId)}"]`))
    .filter((element) => element.dataset.windowId);
  const next = same.find((element) => element.classList.contains("wm-window--focused")) ?? (same.length === 1 ? same[0] : null);
  if (!next) return null;
  islandTrace(`hold-swapped from=${held.windowId.slice(-6)} to=${next.dataset.windowId!.slice(-6)} keys=${held.keys.length}`);
  held.host = next;
  held.swappedAt = Date.now();
  moveHeldKeysToWindow(held.windowId, next.dataset.windowId!);
  return next;
}

/**
 * How long after its window went, with none of its page there yet, the hold
 * still takes the keys that reach the page itself (nothing focused): the window
 * that takes its place is a moment away. Past it, the page's keys are the
 * page's again (a window closed is not waited for).
 */
const SWAP_CATCH_MS = 5_000;
/** Whether `host`, the hold's window, has the keyboard's window: focused, or
 * just come in place of the hold's window while no window is focused yet. */
function inFront(doc: Document, host: HTMLElement): boolean {
  if (host.classList.contains("wm-window--focused")) return true;
  return held !== null && held.swappedAt !== null && Date.now() - held.swappedAt < SWAP_CATCH_MS &&
    !doc.querySelector(".wm-window--focused");
}
function swapCatching(doc: Document): boolean {
  if (!held || held.windowId === OPENING_WINDOW || holdHost(doc)) return false;
  return held.goneAt !== null && Date.now() - held.goneAt < SWAP_CATCH_MS;
}

/** Window ids a window was renamed from, to the id it has now (`moveHeldKeysToWindow`). */
const renamedWindows = new Map<string, string>();
function windowIdNow(windowId: string): string {
  let id = windowId;
  for (let i = 0; i < 8 && renamedWindows.has(id); i++) id = renamedWindows.get(id)!;
  return id;
}

/**
 * Window `from` is window `to` from now on (renamed to its page's window from
 * the server's desk, its tree kept). A hold of `from` that no editor has taken
 * yet holds for `to`: its keys, its field and its notice go on there. Nothing
 * is held anew: a hold already taken, or another window's, is left as it is.
 */
export function moveHeldKeysToWindow(from: string, to: string): void {
  if (!from || !to || from === to) return;
  renamedWindows.set(from, to);
  renamedWindows.delete(to);
  if (lastHeldWindowId === from) lastHeldWindowId = to;
  holdBehindGoesTo(from, to);
  if (!held || held.windowId !== from) return;
  islandTrace(`hold-moved from=${from.slice(-6)} to=${to.slice(-6)} keys=${held.keys.length} ${held.listening ? "on" : "off"}`);
  held.windowId = to;
  held.goneOnce = false;
  if (held.listening) held.placeCapture();
}

/** The window's capture field (see `held`): only while nothing else has the focus. */
const CAPTURE_ATTR = "data-held-keys-capture";

/** The window id of a hold started before its window exists. */
const OPENING_WINDOW = "";
/** The window the last hold ended in (its editor took the keys). */
let lastHeldWindowId = "";

/**
 * Starts holding the keys typed for a document handed to the app (a Word file
 * double-clicked) before any window shows it: the shell hands the file over,
 * and the window that will show it is made a moment later -- a key typed in
 * between reached the window in front (the home) or nothing (the 1-second
 * keygate under load: 5 of 40 typed in the ~0.3 s before the import's window had
 * mounted, all lost). The first window that opens and holds keys
 * (holdKeysWhileWindowOpens) takes these over with everything held since.
 */
export function holdKeysForOpeningDocument(): void {
  holdKeysWhileWindowOpens(OPENING_WINDOW);
  // The app held what was typed between its hand-over of the document and this
  // hold (apps/desktop src/classic/handover-keys.ts): asked now that this hold
  // listens -- the app keeps every key from the page until the ask reaches it,
  // and every key after it reaches this hold -- and put before what this hold
  // has (typed earlier). Taken once: the app forgets them as it answers.
  const bridge = typeof window === "undefined" ? null
    : (window as Window & { mraiDesktop?: { takeHandoverKeys?: () => Promise<unknown> } }).mraiDesktop;
  if (typeof bridge?.takeHandoverKeys !== "function") return;
  void bridge.takeHandoverKeys().then((value) => {
    const keys = heldKeysFrom(value);
    if (keys && keys.length) keepKeysTypedBefore(keys);
  }, () => undefined);
}

/** `keys`, typed before what the hold has, put in front of it (in the window it
 * passed to by now); held again for that window when its editor took the rest. */
function keepKeysTypedBefore(keys: readonly HeldKey[]): void {
  if (!held) {
    returnHeldKeysToWindow(lastHeldWindowId || null, keys);
    return;
  }
  const merged: HeldKey[] = [];
  for (const key of [...keys, ...held.keys]) heldWithCorrection(merged, { ...key });
  held.keys = merged;
  copyHoldKeys(held, true);
}

/** The words of the hold's notices, in the window's language (set by the import window's duties). */
export interface HeldKeysNoticeLabels {
  waiting: (count: number) => string;
  readOnly: string;
  closed: string;
  copy: string;
  copied: string;
  /** Typed for a place that did not take it, and typed nowhere else: kept below, to insert or to copy. */
  notPlaced?: string;
  /** The press that types what is kept at the document's caret. */
  insert?: string;
  /** The press that forgets what is kept (the notice goes with it). */
  discard?: string;
  /** A command pressed while the keys were held did not run as they were typed (`typeHeldKeys`): what was typed after it is below. */
  notRun?: string;
  /** Typed with no press of the author's on any place that refused it (an opening nobody took, a hand-over that
   * found no place, words a save gave back): `notPlaced` says "where you clicked", which they did not. */
  noPlace?: string;
  /** Said beside Insert while it waits for a press of the author's in the body. */
  pressFirst?: string;
}
/** What is kept past the window (lib/autorecover-store AutoRecoverKeptTyping): the page and the record. */
interface KeptRecord { readonly pageId: string; id: string }
/** A kept notice's words as stored with its record, for an opening where no window set the labels. */
interface KeptWords { line: string; copy: string; copied: string; insert?: string; discard?: string; pressFirst?: string }
function keptWordsFrom(value: unknown): KeptWords | null {
  const words = value as Partial<Record<keyof KeptWords, unknown>> | null;
  if (!words || typeof words !== "object" || typeof words.line !== "string" || typeof words.copy !== "string" || typeof words.copied !== "string") return null;
  return { line: words.line, copy: words.copy, copied: words.copied,
    ...(typeof words.insert === "string" ? { insert: words.insert } : {}), ...(typeof words.discard === "string" ? { discard: words.discard } : {}),
    ...(typeof words.pressFirst === "string" ? { pressFirst: words.pressFirst } : {}) };
}
let noticeLabels: HeldKeysNoticeLabels | null = null;
export function setHeldKeysNoticeLabels(labels: HeldKeysNoticeLabels | null): void {
  noticeLabels = labels;
}










const BUILT_IN_NOTICE_LABELS: Record<"en" | "zh", HeldKeysNoticeLabels> = {
  en: {
    waiting: (count) => `Opening… ${count} characters you typed are kept and will go in at your cursor.`,
    readOnly: "This page is read-only. What you typed is below; copy what you need.",
    closed: "The page did not open. What you typed is below; copy what you need.",
    copy: "Copy",
    copied: "Copied",
    notPlaced: "What you typed could not go where you clicked. It is below; insert it at your cursor or copy it.",
    insert: "Insert at cursor",
    discard: "Delete",
    notRun: "The command you pressed did not run. What you typed after it is below; insert it at your cursor or copy it.",
    noPlace: "What you typed is not in the document yet. It is kept below; insert it at your cursor or copy it.",
    pressFirst: "Click in the text where it should go, then press Insert.",
  },
  zh: {
    waiting: (count) => `正在打开，已记下你输入的 ${count} 个字，打开后会放在光标处。`,
    readOnly: "这页只读，你输入的内容在下面。",
    closed: "页面没有打开，你输入的内容在下面。",
    copy: "复制",
    copied: "已复制",
    notPlaced: "你输入的内容没能放进点击的位置，已保留在下方。可以插入到光标处，或复制。",
    insert: "插入到光标处",
    discard: "删除",
    notRun: "刚才的操作没有执行，之后输入的内容已保留在下方。可以插入到光标处，或复制。",
    noPlace: "你输入的内容还没有放进文档，已保留在下方。可以插入到光标处，或复制。",
    pressFirst: "先在正文点一下要插入的位置，再按插入。",
  },
};
function heldNoticeLabels(): HeldKeysNoticeLabels {
  return noticeLabels ?? builtInNoticeLabels();
}
function builtInNoticeLabels(): HeldKeysNoticeLabels {
  const lang = typeof document === "undefined" ? "" : document.documentElement.lang || "";
  return BUILT_IN_NOTICE_LABELS[/^zh/i.test(lang) ? "zh" : "en"];
}


function heldNoticeWordsOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHeldNoticeWordsOff?: boolean }).__docsHeldNoticeWordsOff === true;
}







function keptLine(labels: HeldKeysNoticeLabels, pressed: boolean): string {
  const notPlaced = labels.notPlaced ?? labels.closed;
  if (pressed || heldNoticeWordsOff()) return notPlaced;
  // (A window's labels set before this line existed have none: the app's own, never the wrong one.)
  return labels.noPlace ?? (labels === noticeLabels ? builtInNoticeLabels().noPlace : undefined) ?? notPlaced;
}
/** What a waiting Insert says of its wait, in the window's language or the app's own. */
function pressFirstLine(): string | null {
  if (heldNoticeWordsOff()) return null;
  return noticeLabels?.pressFirst ?? builtInNoticeLabels().pressFirst ?? null;
}
/** A hold notice shows once a key has waited this long untaken. */
export const HELD_KEYS_NOTICE_AFTER_MS = 2_000;
















export const UNPLACED_KEEP_MS = 30_000;
function unplacedKeysKeptOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsUnplacedKeysKeptOff?: boolean }).__docsUnplacedKeysKeptOff === true;
}
const NOTICE_ATTR = "data-held-keys-notice";
const KEPT_ID_ATTR = "data-held-keys-kept";
/** A capture field refused because another element has the focus is looked at again this often, this many times. */
const CAPTURE_RETRY_MS = 50;
const CAPTURE_RETRIES = 40;

/** Text that reached a hold whole (an input method's word, a paste, a drop,
 * a dictation) as the keys that type it: its line breaks are Enter. */
export function textAsHeldKeys(text: string): HeldKey[] {
  const keys: HeldKey[] = [];
  text.replace(/\r\n?/g, "\n").split("\n").forEach((line, index) => {
    if (index > 0) keys.push({ kind: "enter", shift: false });
    if (line) keys.push({ kind: "text", text: line });
  });
  return keys;
}

function heldText(keys: readonly HeldKey[]): string {
  return keys.map((key) => (key.kind === "text" ? key.text : key.kind === "enter" ? "\n" : key.kind === "tab" ? "\t" : "")).join("");
}

/**
 * The hold says what it holds: an author typing into a window whose page is
 * still opening sees that what they type is kept (no typing blind at a screen
 * that shows nothing of it), and what the page could not take in the end (it
 * opened read-only, the window went) is copied and shown to copy, never
 * dropped without a word.
 */
/** Under this name the notices here are counted as input a window holds outside its document (lib/input-outside-document). */
export const HELD_KEYS_OUTSIDE_SOURCE = "docx-held-keys";

 
function heldNoticeReportsOutsideOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHeldNoticeReportsOutsideOff?: boolean }).__docsHeldNoticeReportsOutsideOff === true;
}

/** The places a notice was shown in and the window each was last counted for. */
const noticePlaces = new Map<Element, { watch: MutationObserver | null; windowId: string | null; release?: () => void }>();

/**
 * What the notice standing in window `windowId` can do with what it holds,
 * for the prompt that closing the window opens (lib/input-outside-document
 * InputOutsideDocumentActions). Everything is read from the notice as it
 * stands when asked, and Insert is the notice's own press: the same road,
 * the same wait for a press of the author's in the body.
 */
function heldNoticeActions(windowId: string): InputOutsideDocumentActions {
  const frame = () => (typeof document === "undefined" ? null : windowElement(document, windowIdNow(windowId)));
  const notice = () => frame()?.querySelector<HTMLElement>(`[${NOTICE_ATTR}]`) ?? null;
  const put = () => notice()?.querySelector<HTMLButtonElement>("[data-held-keys-insert]") ?? null;
  return {
    text: () => notice()?.querySelector("textarea")?.value ?? heldKeysText(windowId),
    canInsert: () => {
      const press = put();
      return Boolean(press && !press.disabled);
    },
    insert: () => {
      const shown = notice();
      const press = put();
      if (!shown || !press || press.disabled) return false;
      press.click();
      reportHeldNotices();
      return !shown.isConnected;
    },
    // A notice with an Insert waits for the author's press in the body; one without (a read-only page, a page still
    // opening) says in its own line why nothing can be typed.
    insertUnavailable: () => (put() ? pressFirstLine() ?? builtInNoticeLabels().pressFirst ?? null : notice()?.firstElementChild?.textContent ?? null),
    keptOnDevice: () => {
      const shown = notice();
      if (!shown) return false;
      const keptId = shown.getAttribute(KEPT_ID_ATTR);
      if (keptId) {
        const pageId = frame()?.dataset.pageId;
        return Boolean(pageId && autoRecoverKeptTypingStands(pageId, keptId));
      }
      // Keys a hold still has in memory (the page is opening): their running copy is written now, then looked for.
      const hold = holdOfWindow(windowId) ?? holdOfWindow(windowIdNow(windowId));
      if (!hold) return false;
      if (hold.keptAtExpiry && hold.keptAtExpiry.pageId !== null) return true;
      try { copyHoldKeys(hold, true); } catch { return false; }
      return Boolean(runningCopies.get(hold)?.record);
    },
  };
}








function reportHeldNotices(): void {
  for (const [place, state] of Array.from(noticePlaces)) {
    const frame = place.closest<HTMLElement>(".wm-window[data-window-id]");
    const windowId = place.isConnected ? frame?.dataset.windowId ?? null : null;
    const count = windowId && !heldNoticeReportsOutsideOff() ? place.querySelectorAll(`:scope > [${NOTICE_ATTR}]`).length : 0;
    if (state.windowId && state.windowId !== windowId) reportInputOutsideDocument(state.windowId, HELD_KEYS_OUTSIDE_SOURCE, 0);
    if (state.windowId !== windowId || count === 0) {
      state.release?.();
      state.release = undefined;
    }
    state.windowId = windowId;
    if (windowId && count > 0 && !state.release) state.release = registerInputOutsideDocumentActions(windowId, HELD_KEYS_OUTSIDE_SOURCE, heldNoticeActions(windowId));
    if (windowId) reportInputOutsideDocument(windowId, HELD_KEYS_OUTSIDE_SOURCE, count);
    if (count === 0) {
      state.watch?.disconnect();
      noticePlaces.delete(place);
    }
  }
}

// (A window that left the desk took its notice with it: counted again when the window manager says so.)
// (In the page only: a server module that imports this one holds lib/input-outside-document
// as a client reference, and calling it there fails the build of every route that reaches it.)
if (typeof window !== "undefined") onRecountInputOutsideDocument(reportHeldNotices);

/** A notice was shown in `place`: counted now, and again whenever a child of `place` comes or goes. */
function countNoticesIn(place: Element): void {
  if (!noticePlaces.has(place)) {
    const watch = typeof MutationObserver === "undefined" ? null : new MutationObserver(reportHeldNotices);
    watch?.observe(place, { childList: true });
    noticePlaces.set(place, { watch, windowId: null });
  }
  reportHeldNotices();
}

function showHeldNotice(
  doc: Document,
  host: Element | null,
  kind: "waiting" | "readOnly" | "closed" | "notPlaced",
  keys: readonly HeldKey[],
  insert?: () => boolean,
  kept?: KeptRecord | null,
  words?: KeptWords | null,
  gone?: () => void,
  lineText?: string,
  /** The author pressed a place that did not take the keys (an island); false: they pressed none (`keptLine`). */
  pressed = true,
): void {
  const labels: HeldKeysNoticeLabels | null = noticeLabels ?? (words
    ? { waiting: () => words.line, readOnly: words.line, closed: words.line, copy: words.copy, copied: words.copied, notPlaced: words.line,
      ...(words.insert ? { insert: words.insert } : {}), ...(words.discard ? { discard: words.discard } : {}) }
    : heldNoticeLabels());
  if (!labels) return;
  const text = heldText(keys);
  // Inserted or deleted: kept past the window no more. A copy is not an end:
  
  // window.__docsCopyEndsKept = true: it is (as before).
  const forget = () => {
    if (kept) forgetAutoRecoverKeptTyping(kept.pageId, kept.id);
  };
  const place = host ?? doc.body;
  let notice = place.querySelector<HTMLElement>(`[${NOTICE_ATTR}]`);
  if (!notice) {
    notice = doc.createElement("div");
    notice.setAttribute(NOTICE_ATTR, "");
    notice.setAttribute("role", "status");
    notice.style.cssText = `position:${host ? "absolute" : "fixed"};left:50%;bottom:16px;transform:translateX(-50%);z-index:2147483000;` +
      "max-width:min(520px,90%);padding:8px 12px;border-radius:8px;background:rgba(32,33,36,.92);color:#fff;font:13px/1.4 system-ui,sans-serif;pointer-events:auto;box-shadow:0 2px 8px rgba(0,0,0,.3);";
    place.appendChild(notice);
  }
  countNoticesIn(place);
  notice.setAttribute("data-kind", kind);
  if (kept) notice.setAttribute(KEPT_ID_ATTR, kept.id);
  else notice.removeAttribute(KEPT_ID_ATTR);
  notice.textContent = "";
  const line = doc.createElement("div");
  line.textContent = lineText ?? (kind === "waiting" ? labels.waiting(Array.from(text).length) : kind === "readOnly" ? labels.readOnly
    : kind === "notPlaced" ? (words && !noticeLabels ? words.line : keptLine(labels, pressed)) : labels.closed);
  notice.appendChild(line);
  // Said, with nothing typed to show (a command that did not run, nothing typed after it): the line and Delete to close it.
  const nothingTyped = kind === "notPlaced" && text === "" && lineText !== undefined;
  if (kind !== "waiting" && !nothingTyped) {
    const area = doc.createElement("textarea");
    area.readOnly = true;
    area.value = text;
    area.rows = 3;
    area.style.cssText = "display:block;width:100%;margin-top:6px;font-size:13px;color:#000;";
    const copy = doc.createElement("button");
    copy.type = "button";
    copy.textContent = labels.copy;
    copy.style.cssText = "margin-top:6px;";
    // Written only on the author's press (never over what they copied before,
    // never "copied" said for a write the browser refused): the field holds
    // the text either way.
    const said = doc.createElement("span");
    said.style.cssText = "margin-inline-start:8px;";
    copy.addEventListener("click", () => {
      const done = () => {
        said.textContent = labels.copied;
        if (copyEndsKept()) forget();
      };
      const viaField = () => {
        area.select();
        try { if (doc.execCommand?.("copy")) done(); } catch { /* the field still holds it */ }
      };
      // What the field holds now: keys typed on after the notice showed are in it (keepLaterKeys).
      const write = navigator.clipboard?.writeText(area.value);
      if (write) void write.then(done, viaField);
      else viaField();
    });
    notice.append(area);
    if (insert && labels.insert) {
      // Typed where the author's caret is, on their press and never before it
      
      // into another by itself). The press keeps the caret where it is.
      const put = doc.createElement("button");
      put.type = "button";
      put.textContent = labels.insert;
      put.setAttribute("data-held-keys-insert", "");
      put.style.cssText = "margin-top:6px;margin-inline-end:8px;";
      put.addEventListener("mousedown", (event) => event.preventDefault());
      const shown = notice;
      put.addEventListener("click", () => {
        // Inserted or deleted from another tab meanwhile: not typed twice.
        if (kept && !autoRecoverKeptTypingStands(kept.pageId, kept.id)) {
          shown.remove();
          gone?.();
          return;
        }
        let typed = false;
        try {
          typed = insert();
        } catch {
          typed = false;
        }
        // In the document now: the copy goes. Not typed: it stays to copy.
        if (typed) {
          forget();
          shown.remove();
          gone?.();
        }
      });
      notice.append(put);
    }
    notice.append(copy, said);
    // Every notice that shows what was typed has it, a read-only page's too:
    // a copy ends nothing, so without it the notice would come back at every
    
    const discardLabel = labels.discard ?? (copyEndsKept() ? undefined : builtInNoticeLabels().discard);
    if ((kind === "notPlaced" || !copyEndsKept()) && discardLabel) {
      // The author's own word that what is kept is wanted no more (also the
      // way to close the notice once copied).
      const drop = doc.createElement("button");
      drop.type = "button";
      drop.textContent = discardLabel;
      drop.setAttribute("data-held-keys-discard", "");
      drop.style.cssText = "margin-top:6px;margin-inline-start:8px;";
      drop.addEventListener("mousedown", (event) => event.preventDefault());
      const shown = notice;
      drop.addEventListener("click", () => {
        forget();
        shown.remove();
        gone?.();
      });
      notice.append(drop);
    }
  } else if (nothingTyped) {
    const drop = doc.createElement("button");
    drop.type = "button";
    drop.textContent = labels.discard ?? builtInNoticeLabels().discard ?? "";
    drop.setAttribute("data-held-keys-discard", "");
    drop.style.cssText = "margin-top:6px;";
    drop.addEventListener("mousedown", (event) => event.preventDefault());
    const shown = notice;
    drop.addEventListener("click", () => {
      shown.remove();
      gone?.();
    });
    notice.append(drop);
  }
}

 
function copyEndsKept(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsCopyEndsKept?: boolean }).__docsCopyEndsKept === true;
}

function clearHeldNotice(doc: Document, host: Element | null): void {
  host?.querySelector(`[${NOTICE_ATTR}][data-kind="waiting"]`)?.remove();
  // (Another window's, its keys waiting behind, is its own.)
  for (const notice of doc.querySelectorAll(`[${NOTICE_ATTR}][data-kind="waiting"]`)) {
    const windowId = notice.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
    if (!windowId || !heldBehind.has(windowId)) {
      notice.remove();
      return;
    }
  }
}

/** How long a hold's field is left to an input method still composing as the hold ends. */
const COMPOSITION_HAND_OFF_MS = 60_000;







function focusTakesNoText(host: Element, active: Element): boolean {
  if (heldTextCatchOff() || active.hasAttribute(CAPTURE_ATTR)) return false;
  if (active !== host && !host.contains(active)) return false;
  if (active.closest(OWN_FIELD_SELECTOR) || keyWorksAControl(active)) return false;
  if (readerSelectionIn(host)) return false;
  return !insideEditablePreviewLayer(active);
}

/** A reader's selection of words in `host`: theirs to copy and read, never taken by a hold's field. */
function readerSelectionIn(host: Element): boolean {
  const selection = host.ownerDocument.getSelection?.();
  return Boolean(selection && !selection.isCollapsed && selection.anchorNode && host.contains(selection.anchorNode));
}

/** The plain text a paste, a drop or an input event brings, or null for none. */
function transferredText(event: Event): string | null {
  const transfer = (event as ClipboardEvent).clipboardData ?? (event as DragEvent).dataTransfer ?? (event as InputEvent).dataTransfer ?? null;
  const text = transfer ? transfer.getData("text/plain") : (event as InputEvent).data ?? null;
  return text ? text : null;
}

/** A capture field and whether an input method is composing in it. */
interface CaptureField { area: HTMLTextAreaElement; composing: boolean }
/**
 * The capture field of a hold, and of the notice that keeps keys typed on
 * (keepLaterKeys): one unseen field with the focus while nothing else has it,
 * so an input method has a place to compose. What it commits (a composition
 * whole at its end, a character typed) is given to `take` while `live`, and
 * the field is emptied.
 */
function placeCaptureField(doc: Document, host: Element, take: (key: HeldKey) => void, live: () => boolean): CaptureField {
  const area = doc.createElement("textarea");
  const field: CaptureField = { area, composing: false };
  area.setAttribute(CAPTURE_ATTR, "");
  area.setAttribute("aria-hidden", "true");
  area.tabIndex = -1;
  area.style.cssText = "position:absolute;left:0;top:0;width:1px;height:1px;opacity:0;pointer-events:none;resize:none;border:0;padding:0;";
  const takeText = (text: string) => {
    for (const key of textAsHeldKeys(text)) take(key);
  };
  area.addEventListener("compositionstart", () => { field.composing = true; });
  area.addEventListener("compositionend", (event) => {
    field.composing = false;
    // The input method's word, whole, at its commit (what the field shows
    // then: the commit's data, or the field's text where a platform gives none).
    const text = (event as CompositionEvent).data || area.value;
    if (live() && text) takeText(text);
    area.value = "";
  });
  area.addEventListener("input", (event) => {
    const input = event as InputEvent;
    if (field.composing || input.isComposing) return;
    // Whatever was put into the field, by any road: a character, an emoji
    // picker's or a dictation's text, a spelling suggestion, a paste, a drop
    
    // field was emptied away, and nothing said so).
    // (The field's text, or the input's own data where the field shows none.)
    const text = area.value || input.data || "";
    if (live() && text) takeText(text);
    area.value = "";
  });
  host.appendChild(area);
  area.focus({ preventScroll: true });
  return field;
}

/** Starts holding the keys typed into window `windowId` until the editor takes them.
 * Held already for a window that is gone (it became this one): its keys carry over. */
export function holdKeysWhileWindowOpens(windowId: string, options: { untilTaken?: boolean } = {}): void {
  if (typeof document === "undefined") return;
  const doc = document;
  windowTakesTheHold(windowId);
  if (held) {
    if (options.untilTaken) held.untilTaken = true;
    if (held.windowId !== windowId && !windowElement(doc, held.windowId)) {
      earlierRunsGoTo(windowId, held.windowId);
      held.windowId = windowId;
      held.goneOnce = false;
      held.relisten();
      // The field went with the window it stood in: an input method composing
      // in the new window composes into a field of its own again.
      held.placeCapture();
    } else if (held.windowId === windowId) {
      // Asked again for the same window after its hold stopped listening (past
      // its time, its keys kept for the editor): it listens again. It used to
      // stay deaf: a key typed as an import's first pages handed over to the
      // page, the hold of the import's opening long past its time, reached
      // only <body> (sp22 a12c5: one of 50 keys lost).
      if (!held.listening) held.relisten();
      // Asked again (the first pages going with the focus): its field takes
      // the focus once the editor that had it is gone, so text committed with
      // no key event (an input method, a platform's insertText) lands there,
      // not on <body> (sp22 a12c6: the key typed in that gap lost).
      held.placeCapture();
    }
    return;
  }
  let capture: HTMLTextAreaElement | null = null;
  let field: CaptureField | null = null;
  let noticeTimer: ReturnType<typeof setTimeout> | null = null;
  let unplacedTimer: ReturnType<typeof setTimeout> | null = null;
  // Keys an editor has not taken UNPLACED_KEEP_MS after the first of them: kept and shown.
  const armUnplacedKeep = () => {
    if (unplacedTimer !== null || unplacedKeysKeptOff()) return;
    const since = held?.unplacedSince;
    if (!since) return;
    unplacedTimer = setTimeout(() => {
      unplacedTimer = null;
      const hold = held;
      if (!hold || !hold.untilTaken || !hold.unplacedSince || hold.keptAtExpiry || keptAtExpiryOff() || unplacedKeysKeptOff()) return;
      if (Date.now() - hold.unplacedSince < UNPLACED_KEEP_MS) {
        armUnplacedKeep();
        return;
      }
      const keys = everyKeyHeld(hold.windowId, hold.keys);
      if (!holdsTyping(keys)) return;
      islandTrace(`hold-unplaced-kept window=${hold.windowId.slice(-6)} keys=${keys.length} by=${hold.pausedBy ?? (hold.verdictCheck ? "verdict" : "opening")}`);
      if (noticeTimer !== null) clearTimeout(noticeTimer);
      noticeTimer = null;
      hold.keptAtExpiry = keepKeysAtExpiry(doc, holdHost(doc), keys, hold.pageId);
      // Kept in a notice of their own now: the running copy goes.
      if (hold.keptAtExpiry.pageId !== null) keysHeldInMemoryGone(hold);
    }, Math.max(0, since + UNPLACED_KEEP_MS - Date.now()));
  };
  // A composition the hold's end left to finish (handOffComposition).
  let late: { deliver: (keys: HeldKey[]) => void; keys: HeldKey[]; area: HTMLTextAreaElement; flushing: boolean; giveUp: ReturnType<typeof setTimeout> } | null = null;
  const endLate = () => {
    const was = late;
    if (!was) return;
    late = null;
    compositionsFinishing -= 1;
    clearTimeout(was.giveUp);
    const hadFocus = doc.activeElement === was.area;
    was.area.remove();
    if (hadFocus) (doc.activeElement as HTMLElement | null)?.blur?.();
    if (was.keys.length) was.deliver(was.keys);
  };
  const take = (key: HeldKey) => {
    if (late && (!held || late.area === field?.area)) {
      late.keys.push(key);
      if (!late.flushing) {
        late.flushing = true;
        // The whole commit (its keys come one by one in this task), then given.
        queueMicrotask(endLate);
      }
      return;
    }
    if (!held) return;
    // Kept as not placed and still listening (UNPLACED_KEEP_MS): held for the
    // editor again, all of them, as a relistening hold is.
    if (held.untilTaken && held.keptAtExpiry && !unplacedKeysKeptOff() && key.kind !== "unhandled" && key.kind !== "pointer") {
      forgetKeptAtExpiry(doc, held.keptAtExpiry);
      held.keptAtExpiry = null;
      held.unplacedSince = null;
    }
    heldWithCorrection(held.keys, withPressContext(held.windowId, key));
    // What was not held keeps its place, and is nothing to say or to keep.
    if (key.kind === "unhandled" || key.kind === "pointer") return;
    copyHoldKeys(held);
    if (held.untilTaken && !held.unplacedSince) {
      held.unplacedSince = Date.now();
      armUnplacedKeep();
    }
    const host = holdHost(doc);
    // Shown already: kept up to date; else once a key has waited a moment.
    if (host?.querySelector(`[${NOTICE_ATTR}][data-kind="waiting"]`)) {
      showHeldNotice(doc, host, "waiting", everyKeyHeld(held.windowId, held.keys));
    } else if (noticeTimer === null) {
      noticeTimer = setTimeout(() => {
        noticeTimer = null;
        if (held && holdsTyping(held.keys)) showHeldNotice(doc, holdHost(doc), "waiting", everyKeyHeld(held.windowId, held.keys));
      }, HELD_KEYS_NOTICE_AFTER_MS);
    }
  };
  const ours = (event: KeyboardEvent): HTMLElement | null => {
    // Held for a document whose window does not exist yet (holdKeysForOpeningDocument):
    // the keyboard is the opening's while nothing else has the focus.
    if ((held?.windowId ?? windowId) === OPENING_WINDOW) {
      const active = doc.activeElement;
      if (active && active !== doc.body && active !== capture) return null;
      const target = event.target;
      if (target instanceof Element && target !== capture && target !== doc.body) return null;
      return doc.body;
    }
    const host = held ? holdHost(doc) : windowElement(doc, windowId);
    if (!host) {
      // Its window went and the one taking its place is not there yet: the
      // keys that reach the page itself (nothing else focused) are held, in a
      // field on the page meanwhile (`swapCatching`).
      if (!swapCatching(doc)) return null;
      // Plain typing only: a shortcut (Cmd / Ctrl / Alt), Esc, Tab or an arrow
      
      if (event.metaKey || event.ctrlKey || event.altKey ||
        !(event.key.length === 1 || event.key === "Enter" || event.key === "Backspace" || event.key === "Delete")) return null;
      const active = doc.activeElement;
      if (active && active !== doc.body && active !== capture) return null;
      const target = event.target;
      if (target instanceof Element && target !== capture && target !== doc.body) return null;
      if (!capture?.isConnected) placeCapture();
      return doc.body;
    }
    if (!inFront(doc, host) || !hostHasTheKeyboard(host, doc)) return null;
    const target = event.target;
    // A field of the window's own (a title, a find box, a text box) keeps its keys.
    // (The field of its editor's own hold is none: what it is sent is this hold's.)
    if (target instanceof Element && !isHeldKeysCapture(target) && target !== doc.body && target.closest(OWN_FIELD_SELECTOR) &&
      !ownerOwnsField(host.dataset.windowId ?? "", target)) return null;
    if (target !== capture && keyWorksAControl(target)) return null;
    return host;
  };
  let captureRetries = 0;
  let captureRetry: ReturnType<typeof setTimeout> | null = null;
  let swapEnd: ReturnType<typeof setTimeout> | null = null;
  const placeCapture = () => {
    const opening = (held?.windowId ?? windowId) === OPENING_WINDOW;
    const host = opening || (held && swapCatching(doc)) ? doc.body : held ? holdHost(doc) : windowElement(doc, windowId);
    if (!host) {
      // Past waiting for a window in place of the one that went: the page's
      // field goes, and what reaches the page is the page's again.
      if (capture && !capture.isConnected) capture = null;
      if (capture?.parentElement === doc.body) {
        const hadFocus = doc.activeElement === capture;
        capture.remove();
        capture = null;
        field = null;
        if (hadFocus) (doc.activeElement as HTMLElement | null)?.blur?.();
      }
      return;
    }
    if (!opening && host === doc.body) {
      // The page's field stands only while a window in place of the gone one is waited for.
      if (swapEnd !== null) clearTimeout(swapEnd);
      swapEnd = setTimeout(() => {
        swapEnd = null;
        if (held) placeCapture();
      }, SWAP_CATCH_MS);
    }
    const retryLater = () => {
      // The editor that has the focus may be on its way out (an import's first
      // pages handing over): looked at again a moment later, for a while.
      if (captureRetries >= CAPTURE_RETRIES) return;
      captureRetries += 1;
      if (captureRetry !== null) clearTimeout(captureRetry);
      captureRetry = setTimeout(() => {
        captureRetry = null;
        if (held?.listening) placeCapture();
      }, CAPTURE_RETRY_MS);
    };
    if (capture && capture.isConnected) {
      if (host.contains(capture)) {
        // Placed before another element took the focus: it takes it back once
        // nothing else has it.
        const now = doc.activeElement;
        if (now === capture) return;
        if (!now || now === doc.body || focusTakesNoText(host, now)) {
          captureRetries = 0;
          capture.focus({ preventScroll: true });
        } else retryLater();
        return;
      }
      // The opening's field (in the body) gives way to the window's own; a
      // composition still going in it ends there (its committed text is held).
      capture.remove();
      capture = null;
      field = null;
    }
    const active = doc.activeElement;
    if (active && active !== doc.body && !focusTakesNoText(host, active)) {
      retryLater();
      return;
    }
    captureRetries = 0;
    const placed: CaptureField = placeCaptureField(doc, host, take,
      () => (late !== null && late.area === placed.area) ||
        (held?.listening === true && (opening || host !== doc.body || swapCatching(doc))));
    field = placed;
    capture = field.area;
  };
  const onKey = (event: KeyboardEvent) => {
    if (!held?.listening) return;
    if (!ours(event)) return;
    if (event.target === capture && (field?.composing || event.isComposing || event.key === "Process" || event.keyCode === 229)) return;
    const placed = placesKeys(held.windowId);
    const key = placed ? placedKeyOf(event) : openingKeyOf(event);
    if (key === null) return;
    if (placed && key !== "drop" && key.kind === "unhandled") {
      // (A character with Alt, aimed at the hold's field, comes as its input.)
      if (event.target !== capture || event.key.length !== 1 || event.metaKey || event.ctrlKey) {
        keysTakenByHold.add(event);
        take(key);
      }
      return;
    }
    if (key === "drop") {
      const name = shortcutName(event);
      droppedShortcuts.push(name);
      (window as Window & { __heldKeysDropped?: string[] }).__heldKeysDropped = droppedShortcuts.slice(-50);
      // Not prevented: the app's own shortcut (close the window, the menus) still acts.
      return;
    }
    // A character typed into the capture field arrives as its input (which an
    // input method's text does too): held there, once.
    if (isHeldKeysCapture(event.target) && key.kind === "text") return;
    event.preventDefault();
    keysTakenByHold.add(event);
    take(key);
  };
  let timer: ReturnType<typeof setTimeout> | null = null;
  const listenFor = () => {
    if (timer !== null) clearTimeout(timer);
    timer = setTimeout(() => {
      // A Word file's window held until its page's editor takes the keys
      // (untilTaken): a large file's page takes input past this time as a
      // rule, and a key typed then reached nothing. It goes on listening
      // while its window is there and no editor in it has opened read-only
      // (an editor that takes input takes the keys and ends the hold).
      if (held?.untilTaken) {
        const host = holdHost(doc);
        // A window checking its write verdict: the shield makes its editor
        // read-only meanwhile, and the hold is the check's until it ends.
        if (host && held.verdictCheck) {
          listenFor();
          return;
        }
        const opened = host?.querySelector('.ProseMirror[data-page-hydrated]');
        if (host && !(opened && opened.getAttribute("contenteditable") !== "true")) {
          listenFor();
          return;
        }
        // Gone a moment ago: its page's window may yet take the hold on
        // (a window swapped for another holds again): looked at once more.
        if (!host && !held.goneOnce) {
          held.goneOnce = true;
          listenFor();
          return;
        }
        // The page opened read-only, or its window went: what was typed is
        
        
        // read-only (to copy) in its window, offered to insert by an opening
        // of the page that may be written.
        const every = everyKeyHeld(held.windowId, held.keys, true);
        if (holdsTyping(every) && held.keptAtExpiry && host && !unplacedKeysKeptOff()) {
          // Kept already as not placed: the same record, now said read-only.
          showHeldNotice(doc, host, "readOnly", every, undefined, held.keptAtExpiry.pageId === null ? null : held.keptAtExpiry as KeptRecord);
        } else if (holdsTyping(every) && !held.keptAtExpiry) {
          if (!unplacedKeysKeptOff() && !keptAtExpiryOff()) {
            islandTrace(`hold-unplaced-kept window=${held.windowId.slice(-6)} keys=${every.length} by=${host ? "read-only" : "gone"}`);
            held.keptAtExpiry = keepKeysAtExpiry(doc, host ?? null, every, held.pageId, Boolean(host));
            if (held.keptAtExpiry.pageId !== null) keysHeldInMemoryGone(held);
          } else {
            clearHeldNotice(doc, host ?? null);
            showHeldNotice(doc, host ?? null, host ? "readOnly" : "closed", every);
          }
        }
      }
      // Past its time it listens no more; what it held waits for the editor.
      if (held) held.listening = false;
      capture?.remove();
      // ...and is kept meanwhile, should no editor ever take it: a copy on this
      // device and a notice to insert or copy it. Left in memory alone, keys
      // typed while a long document opened slowly were gone when its editor
      
      // the page saying Saved). Taken by an editor later: copy and notice go.
      if (held) islandTrace(`hold-expired window=${held.windowId.slice(-6)} keys=${held.keys.length} until=${held.untilTaken}`);
      if (held && !held.untilTaken && holdsTyping(held.keys) && !held.keptAtExpiry && !keptAtExpiryOff()) {
        held.keptAtExpiry = keepKeysAtExpiry(doc, holdHost(doc), held.keys);
        // Kept in a notice of their own now: the running copy goes.
        if (held.keptAtExpiry.pageId !== null) keysHeldInMemoryGone(held);
      }
    }, LONGEST_HOLD_MS);
  };
  
  // the window while it holds goes in with its keys; a focus that lands on
  // something in the window that takes no typing (its frame, a read-only
  // view) gives the hold's field the focus, so an input method, an emoji
  // picker or a dictation types into the field and not into nothing.
  const textTarget = (target: EventTarget | null): boolean => {
    if (!held?.listening || heldTextCatchOff()) return false;
    if (target === capture) return false;
    if ((held.windowId ?? windowId) === OPENING_WINDOW) return target === doc.body || target === doc.documentElement;
    const host = holdHost(doc);
    if (!host) return swapCatching(doc) && (target === doc.body || target === doc.documentElement);
    if (!inFront(doc, host) || !hostHasTheKeyboard(host, doc)) return false;
    if (!(target instanceof Element) || target === doc.body || target === doc.documentElement) return true;
    return host.contains(target) && !(target.closest(OWN_FIELD_SELECTOR) && !ownerOwnsField(host.dataset.windowId ?? "", target)) && !keyWorksAControl(target);
  };
  const onText = (event: Event) => {
    // (Prevented: the window's shield handed it over already.)
    if (event.defaultPrevented || !textTarget(event.target)) return;
    const text = transferredText(event);
    if (text === null) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    if (held && placesKeys(held.windowId)) {
      // Not typed here: its place alone (a paste's keydown has left it already).
      const last = held.keys[held.keys.length - 1];
      if (!(event.type === "paste" && last?.kind === "unhandled" && last.name === "Mod-v")) take({ kind: "unhandled", name: event.type });
      return;
    }
    for (const key of textAsHeldKeys(text)) take(key);
  };
  // A press of the mouse in the window's content while it holds keys: its place (`placesKeys`).
  const onPointer = (event: MouseEvent) => {
    if (!held?.listening || !placesKeys(held.windowId)) return;
    const host = holdHost(doc);
    const target = event.target;
    if (!host || !(target instanceof Element) || !host.contains(target) || target.closest(`.wm-titlebar, ${GUARD_LEAVES_SELECTOR}`) || keyWorksAControl(target)) return;
    take({ kind: "pointer" });
  };
  const onDragOver = (event: DragEvent) => {
    if (textTarget(event.target) && event.dataTransfer?.types.includes("text/plain")) event.preventDefault();
  };
  let refocus: ReturnType<typeof setTimeout> | null = null;
  const onFocusIn = (event: FocusEvent) => {
    if (!held?.listening || event.target === capture || field?.composing) return;
    const host = holdHost(doc);
    // (An editor focused as its verdict is checked is shut by the shield a moment after: looked at then.)
    if (!host || !(event.target instanceof Element) || !(focusTakesNoText(host, event.target) || (verdictKeepsHold(held.windowId) && host.contains(event.target)))) return;
    refocusSoon();
  };
  // The focus gone to nothing (what had it was taken away, shut or blurred):
  
  
  // selection being made): looked at as it ends.
  let pressing = false;
  const refocusSoon = () => {
    if (refocus !== null) clearTimeout(refocus);
    refocus = setTimeout(() => {
      refocus = null;
      if (held?.listening && !pressing) placeCapture();
    }, 0);
  };
  const focusLost = () => {
    if (!held?.listening || field?.composing || heldTextCatchOff()) return;
    const host = holdHost(doc);
    if (host && inFront(doc, host) && !readerSelectionIn(host)) refocusSoon();
  };
  const onFocusOut = (event: FocusEvent) => { if (!event.relatedTarget) focusLost(); };
  const onPressing = (event: MouseEvent) => {
    pressing = event.type === "mousedown";
    if (!pressing) focusLost();
  };
  listenFor();
  let goneLook: ReturnType<typeof setInterval> | null = null;
  // Its window closed with keys still held (no window of its page took its
  // place within SWAP_CATCH_MS): what was typed is kept on this device and
  // shown at once, to insert or copy -- not a whole hold's time later (it
  // waited 30 s and then 30 s more: a browser closed meanwhile left the keys
  
  // window.__docsHeldKeysCopyOff = true (as before).
  const lookWhetherGone = () => { goneLook = setInterval(() => {
    const hold = held;
    if (!hold || hold.windowId === OPENING_WINDOW || heldKeysCopyOff()) return;
    if (holdHost(doc) || hold.goneAt === null || Date.now() - hold.goneAt < SWAP_CATCH_MS) return;
    const keys = everyKeyHeld(hold.windowId, hold.keys).map((key) => ({ ...key }));
    if (!holdsTyping(keys) || hold.keptAtExpiry) return;
    const pageId = hold.pageId;
    islandTrace(`hold-window-gone window=${hold.windowId.slice(-6)} keys=${keys.length}`);
    hold.stop();
    keepKeysAtExpiry(doc, null, keys, pageId);
  }, HELD_KEYS_GONE_LOOK_MS); };
  const listen = () => {
    lookWhetherGone();
    doc.addEventListener("keydown", onKey, true);
    doc.addEventListener("paste", onText, true);
    doc.addEventListener("drop", onText, true);
    doc.addEventListener("dragover", onDragOver, true);
    doc.addEventListener("focusin", onFocusIn, true);
    doc.addEventListener("focusout", onFocusOut, true);
    doc.addEventListener("mousedown", onPointer, true);
    for (const type of ["mousedown", "mouseup"] as const) doc.addEventListener(type, onPressing, true);
  };
  /** The listeners, the timers and the field go; the keys are the caller's. */
  const unlisten = () => {
    for (const each of [timer, noticeTimer, unplacedTimer, captureRetry, swapEnd, refocus]) if (each !== null) clearTimeout(each);
    timer = noticeTimer = unplacedTimer = captureRetry = swapEnd = refocus = null;
    if (goneLook !== null) clearInterval(goneLook);
    goneLook = null;
    doc.removeEventListener("keydown", onKey, true);
    doc.removeEventListener("paste", onText, true);
    doc.removeEventListener("drop", onText, true);
    doc.removeEventListener("dragover", onDragOver, true);
    doc.removeEventListener("focusin", onFocusIn, true);
    doc.removeEventListener("focusout", onFocusOut, true);
    doc.removeEventListener("mousedown", onPointer, true);
    for (const type of ["mousedown", "mouseup"] as const) doc.removeEventListener(type, onPressing, true);
    pressing = false;
    // (A field left to finish a composition stays: handOffComposition.)
    if (late && late.area === capture) capture = null;
    const hadFocus = capture !== null && doc.activeElement === capture;
    capture?.remove();
    capture = null;
    if (hadFocus) (doc.activeElement as HTMLElement | null)?.blur?.();
  };
  listen();
  const self: WindowHold = held = {
    windowId,
    untilTaken: options.untilTaken === true,
    goneOnce: false,
    keys: [],
    listening: true,
    host: windowId === OPENING_WINDOW ? null : windowElement(doc, windowId),
    pageId: windowId === OPENING_WINDOW ? null : windowElement(doc, windowId)?.dataset.pageId || null,
    goneAt: null,
    swappedAt: null,
    stop: () => {
      if (held) keysHeldInMemoryGone(held);
      if (held?.windowId) lastHeldWindowId = held.windowId;
      // Taken by the editor: the keys are in the page, the waiting notice goes.
      clearHeldNotice(doc, held ? holdHost(doc, false) : null);
      unlisten();
      held = null;
    },
    suspend: () => {
      unlisten();
      held = null;
    },
    resume: () => {
      held = self;
      listen();
      if (self.untilTaken) {
        // (Kept as not placed meanwhile: it stands; a key more holds them all again, `take`.)
        self.listening = true;
        listenFor();
        armUnplacedKeep();
      } else self.relisten();
      captureRetries = 0;
      placeCapture();
    },
    placeCapture: () => placeCapture(),
    handOffComposition: (deliver) => {
      if (!field?.composing || !capture?.isConnected || late) return false;
      compositionsFinishing += 1;
      late = { deliver, keys: [], area: capture, flushing: false,
        // An input method that never commits (its field left, the page gone): what it committed by then is given.
        giveUp: setTimeout(endLate, COMPOSITION_HAND_OFF_MS) };
      return true;
    },
    take: (key) => take(key),
    relisten: () => {
      if (held) {
        held.listening = true;
        takeFromEditors(held);
      }
      // Kept as it ran out and listening again (its editor still takes no
      // input): the keys are held for the editor again, all of them in the
      
      // 39 s added to a hold kept at 30 s would have been kept twice).
      if (held?.keptAtExpiry && !heldKeysCopyOff()) {
        forgetKeptAtExpiry(doc, held.keptAtExpiry);
        held.keptAtExpiry = null;
        copyHoldKeys(held, true);
        if (holdsTyping(held.keys)) showHeldNotice(doc, holdHost(doc), "waiting", everyKeyHeld(held.windowId, held.keys));
      }
      listenFor();
    },
  };
  takeFromEditors(self);
  placeCapture();
}






export function unknownVerdictPressHoldOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsUnknownVerdictPressHoldOff?: boolean }).__docsUnknownVerdictPressHoldOff === true;
}











export function pressMayReadyWindowHold(window: {
  hasPage: boolean; canUse: boolean; guest: boolean; agentDraft: boolean;
  verdictKnown: boolean; writable: boolean; readOnly: boolean;
}): boolean {
  if (!window.hasPage || !window.canUse || window.guest || window.agentDraft) return false;
  if (window.verdictKnown) return window.writable && !window.readOnly;
  return !unknownVerdictPressHoldOff();
}


function sheetWindowHoldsKeysOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __sheetWindowHoldsKeysOff?: boolean }).__sheetWindowHoldsKeysOff === true;
}





export function windowHoldsKeysForPageType(pageType: string | null | undefined): boolean {
  if (pageType === "document") return true;
  return pageType === "spreadsheet" && !sheetWindowHoldsKeysOff();
}
export function verdictCheckHoldsKeysOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsVerdictCheckHoldsKeysOff?: boolean }).__docsVerdictCheckHoldsKeysOff === true;
}

/** The windows whose write verdict is being checked now (`beginVerdictHold`
 * until `endVerdictHold`): their editor is shut by the window's read-only
 * shield, whatever the editor itself says. */
const verdictChecks = new Set<string>();



function verdictHoldTakenEarlyOn(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsVerdictHoldTakenEarlyOn?: boolean }).__docsVerdictHoldTakenEarlyOn === true;
}
/** Whether window `windowId` keeps its hold from its editor: its verdict check is not over. */
function verdictKeepsHold(windowId: string): boolean {
  return verdictChecks.has(windowId) && !verdictHoldTakenEarlyOn();
}
/** The document windows watched for an editor taking no input
 * (`watchDocumentWindowInput`): `look` until the editor takes input; `ready`
 * the window's hold now, where its editor had the keyboard. */
const inputWatches = new Map<string, { look: () => void; ready: () => void }>();





export function editorWentWithKeyboard(windowId: string | null): void {
  const watch = windowId ? inputWatches.get(windowIdNow(windowId)) : null;
  // (Once the view is out of the document.)
  if (watch) setTimeout(watch.ready, 0);
}












export function beginVerdictHold(windowId: string): void {
  if (typeof document === "undefined" || !windowId) return;
  const doc = document;
  verdictChecks.add(windowId);
  windowTakesTheHold(windowId);
  const host = windowElement(doc, windowId);
  if (!host) return;
  const active = doc.activeElement;
  const editorHadFocus = active instanceof HTMLElement && host.contains(active) && Boolean(active.closest(".ProseMirror"));
  holdKeysWhileWindowOpens(windowId, { untilTaken: true });
  if (!held || held.windowId !== windowId) return;
  held.verdictCheck = true;
  held.pausedBy = "verdict";
  if (!held.listening) held.relisten();
  if (editorHadFocus) {
    (active as HTMLElement).blur();
    held.placeCapture();
  }
}



function shieldHandsInputOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsShieldHandsInputOff?: boolean }).__docsShieldHandsInputOff === true;
}

/** The events that make text, as a shield has them (`holdInputStoppedByShield`). */
const SHIELD_HANDS: ReadonlySet<string> = new Set(["keydown", "beforeinput", "textInput", "compositionend", "paste", "drop"]);

const caught = new Map<string, number>();
/** How long what the shield alone caught is counted before it is said. */
const CAUGHT_SAID_AFTER_MS = 10_000;
/** Counts an input no hold was there for (said once per page and state: a
 * number and the state, never what was typed): an order of things the holds do
 * not know yet. Zero on a page as it should be. */
function noteCaughtByShield(windowId: string, host: HTMLElement, editor: Element | null, type: string): void {
  const pageId = host.dataset.pageId;
  const active = document.activeElement;
  const hold = held === null ? (heldBehind.has(windowId) ? "behind" : "none") : held.windowId !== windowId ? "other" : held.listening ? "on" : "deaf";
  const focus = !active || active === document.body ? "body" : active === host ? "frame" : isHeldKeysCapture(active) ? "field" : active.closest(".ProseMirror") ? "editor" : "else";
  const state = `${type}.hold-${hold}.focus-${focus}.editor-${editor ? editor.getAttribute("contenteditable") ?? "unset" : "none"}`;
  islandTrace(`shield-caught window=${windowId.slice(-6)} ${state}`);
  if (!pageId) return;
  const key = `${pageId}|${state}`;
  const count = caught.get(key) ?? 0;
  caught.set(key, count + 1);
  if (count > 0) return;
  setTimeout(() => {
    const total = caught.get(key) ?? 1;
    caught.delete(key);
    reportOfficeExperience("input_caught", { pageId, pageType: "document", code: `n${total < 10 ? total : "10up"}.${state}` });
  }, CAUGHT_SAID_AFTER_MS);
}














export function holdInputStoppedByShield(windowId: string, event: Event): boolean {
  return handInputStoppedByShield(windowId, event).letBy;
}





export interface ShieldHanded { readonly letBy: boolean; readonly taken: boolean }
const NOT_HANDED: ShieldHanded = { letBy: false, taken: false };
/** The keys a listening hold took itself (its own listener runs before the
 * shield's, and prevents them): the shield is told they are taken. */
const keysTakenByHold = new WeakSet<Event>();
export function handInputStoppedByShield(windowId: string, event: Event): ShieldHanded {
  if (keysTakenByHold.has(event)) return { letBy: false, taken: true };
  if (typeof document === "undefined" || !windowId || event.defaultPrevented || shieldHandsInputOff()) return NOT_HANDED;
  if (!SHIELD_HANDS.has(event.type)) return NOT_HANDED;
  const doc = document;
  const host = windowElement(doc, windowId);
  const target = event.target;
  if (!host || !(target instanceof Element) || isHeldKeysCapture(target)) return NOT_HANDED;
  const editor = target.closest<HTMLElement & { editor?: { view?: EditorView } }>(".ProseMirror");
  // A field or a control of the window's own: not the page's typing.
  if (!editor && ((target.closest(OWN_FIELD_SELECTOR) && !ownerOwnsField(windowId, target)) || keyWorksAControl(target))) return NOT_HANDED;
  if (editor && target.closest("input, textarea, select, button")) return NOT_HANDED;
  let keys: HeldKey[] = [];
  let letBy = false;
  if (event.type === "keydown") {
    const key = openingKeyOf(event as KeyboardEvent);
    if (key === "drop") {
      const pressed = event as KeyboardEvent;
      if (!(pressed.metaKey || pressed.ctrlKey) || pressed.altKey || pressed.key.toLowerCase() !== "v") return NOT_HANDED;
      letBy = true;
    } else if (key === null) {
      return NOT_HANDED;
    } else keys = [key];
  } else {
    // A word the editor's own view commits is in the page already.
    const view = editor?.editor?.view;
    if (view?.editable && (event.type === "compositionend" || view.composing)) return NOT_HANDED;
    const text = transferredText(event);
    if (text === null) return NOT_HANDED;
    keys = textAsHeldKeys(text);
  }
  // (A hold that listens has a key, a paste or a drop itself; the shield's listener runs first.)
  if (!(held?.windowId === windowId && held.listening) || event.type === "textInput" || event.type === "beforeinput" || event.type === "compositionend") {
    noteCaughtByShield(windowId, host, editor, event.type);
  }
  beginVerdictHold(windowId);
  if (held?.windowId === windowId) {
    for (const key of keys) held.take(key);
    return { letBy, taken: keys.length > 0 };
  }
  // Another window has the hold in front: this one's waits behind with them.
  const behind = heldBehind.get(windowId);
  if (behind) {
    for (const key of keys) heldWithCorrection(behind.keys, key);
    copyHoldKeys(behind, true);
  } else if (keys.length) holdKeysBehind(windowId, host, keys);
  return { letBy: false, taken: keys.length > 0 };
}

/**
 * The check `beginVerdictHold` began is over. The page may be written: its
 * editor types the held keys at its caret, in order, and has the keyboard
 * (`HELD_KEYS_INSERT_EVENT`, as a kept notice's Insert); an editor that does
 * not take them within a moment leaves them kept. It may not (or the window
 * went): they are kept on this device and shown, to insert or to copy.
 */
export function endVerdictHold(windowId: string, writable: boolean, readOnlyKnown = false): void {
  if (typeof document === "undefined") return;
  verdictChecks.delete(windowId);
  const hold = holdOfWindow(windowId);
  if (!hold) return;
  const doc = document;
  const host = windowElement(doc, windowId);
  const watch = inputWatches.get(windowId);
  if (!hold.verdictCheck) {
    // The check began and ended with the window behind another: its hold was
    // an opening's, kept from its editor meanwhile -- given once that takes input.
    if (writable && host && watch && !verdictHoldTakenEarlyOn()) {
      hold.verdictCheck = true;
      hold.pausedBy = "input";
      watch.look();
    }
    return;
  }
  const owner = inputOwners.get(windowId);
  const editor = owner ? null : host?.querySelector<HTMLElement>(".ProseMirror") ?? null;
  // The page may be written and its editor takes no input yet (it is still
  // opening): the hold goes on as one waiting for the editor
  // (`watchDocumentWindowInput`), in order with what is typed next.
  if (writable && host && !owner && watch && !verdictHoldTakenEarlyOn() && !windowTakesInput(windowId, host)) {
    hold.pausedBy = "input";
    watch.look();
    return;
  }
  if (writable && host && (editor || owner)) {
    // (An island of the first pages waiting for its keys keeps its hold.)
    // (Another kind of editor's word still being composed in the hold's field:
    // given on its own once committed, as a document's is below.)
    const more = owner && hold === held ? hold.handOffComposition((late) => holdTakesLate(hold, late)) : false;
    const { keys, keyboard } = editor ? takeHeldKeysAndKeyboardForWindow(editor) : takeHoldOfWindow(windowId);
    if (!holdsTyping(keys)) {
      // Nothing typed: the keyboard goes back to the editor, at the selection
      // it had (its own focus, which puts its caret where its state says; a
      // DOM focus would put it where the browser likes).
      if (keyboard && editor && !editor.contains(doc.activeElement)) {
        const detail: HeldKeysInsert = { keys: [], typed: false };
        try { editor.dispatchEvent(new CustomEvent<HeldKeysInsert>(HELD_KEYS_INSERT_EVENT, { detail })); } catch { /* left unfocused */ }
      }
      return;
    }
    let tries = 0;
    const standing = editor ?? host;
    const give = () => {
      const given = standing.isConnected ? offerKeysToWindow(host, keys, more) : false;
      if (given === true) return;
      if (given !== false) {
        holdWhileGiven(host, given, pageIdAround(standing, host));
        return;
      }
      tries += 1;
      if (tries < VERDICT_KEYS_TRIES && standing.isConnected) {
        setTimeout(give, VERDICT_KEYS_TRY_MS);
        return;
      }
      keepKeysAtExpiry(doc, standing.isConnected ? host : null, keys, pageIdAround(standing, host));
    };
    give();
    return;
  }
  const keys = hold.keys.map((key) => ({ ...key }));
  const pageId = hold.pageId ?? (host ? pageIdAround(host, host) : null);
  // Kept already as not placed (UNPLACED_KEEP_MS): that record and notice stand.
  const keptAlready = hold.keptAtExpiry ?? null;
  if (hold === held) hold.stop();
  else endHoldBehind(hold);
  if (!holdsTyping(keys)) return;
  
  const readOnly = readOnlyKnown && Boolean(host) && !unplacedKeysKeptOff();
  if (!keptAlready) {
    keepKeysAtExpiry(doc, host, keys, pageId, readOnly);
  } else if (readOnly) {
    // Kept already as not placed: the same record, now said read-only.
    showHeldNotice(doc, host, "readOnly", everyKeyHeld(windowId, keys), undefined, keptAlready.pageId === null ? null : keptAlready as KeptRecord);
  }
}
 
function pressReadiesHoldOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsPressReadiesHoldOff?: boolean }).__docsPressReadiesHoldOff === true;
}




export function inputPauseHoldsKeysOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsInputPauseHoldsKeysOff?: boolean }).__docsInputPauseHoldsKeysOff === true;
}

/** The editors that hold keys of their own while they take no input (`noteEditorHolds`). */
const editorsHolding = new Map<Element, () => HeldKey[]>();







export function noteEditorHolds(dom: Element, giveUp: () => HeldKey[]): () => void {
  editorsHolding.set(dom, giveUp);
  return () => { editorsHolding.delete(dom); };
}
function takeFromEditors(hold: WindowHold): void {
  for (const [dom, giveUp] of editorsHolding) {
    if (dom.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId !== hold.windowId) continue;
    const keys = giveUp();
    if (!keys.length) continue;
    for (const key of keys) heldWithCorrection(hold.keys, { ...key });
    hold.unplacedSince ??= Date.now();
    copyHoldKeys(hold, true);
  }
}

 
function holdOfWindowBehindOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHoldOfWindowBehindOff?: boolean }).__docsHoldOfWindowBehindOff === true;
}













const heldBehind = new Map<string, WindowHold>();
let behindLook: ReturnType<typeof setInterval> | null = null;
/** How often the holds behind are looked at. */
const HELD_BEHIND_LOOK_MS = 250;

/** Window `windowId`'s hold, in front or behind. */
function holdOfWindow(windowId: string): WindowHold | null {
  return held && held.windowId === windowId ? held : heldBehind.get(windowId) ?? null;
}

/** The window whose hold listens now, when it is on the desk but not in front and `windowId` is. */
function heldForWindowBehind(windowId: string): HTMLElement | null {
  if (!held || held.windowId === windowId || held.windowId === OPENING_WINDOW || holdOfWindowBehindOff()) return null;
  const doc = document;
  const behind = windowElement(doc, held.windowId);
  if (!behind || behind.classList.contains("wm-window--focused")) return null;
  return windowElement(doc, windowId)?.classList.contains("wm-window--focused") ? behind : null;
}

/** Window `windowId` is in front: the hold listening for one behind waits there
 * (`heldBehind`), and its own, when it has one waiting, listens again. */
function windowTakesTheHold(windowId: string): void {
  if (!windowId || holdOfWindowBehindOff()) return;
  const behind = heldForWindowBehind(windowId);
  if (behind && held) {
    const hold = held;
    islandTrace(`hold-behind window=${hold.windowId.slice(-6)} keys=${hold.keys.length} for=${windowId.slice(-6)}`);
    if (pendingIsland()) {
      // Keys for a place of an import's first pages wait for that place alone
      // (waitForIsland, the hold listening): kept and shown there instead.
      if (hold.keys.length && !hold.keptAtExpiry && !keptAtExpiryOff()) hold.keptAtExpiry = keepKeysAtExpiry(document, behind, hold.keys);
      hold.stop();
    } else {
      // (A word still being composed there is its own, whenever it is committed.)
      hold.handOffComposition((late) => holdTakesLate(hold, late));
      hold.suspend();
      heldBehind.set(hold.windowId, hold);
      if (holdsTyping(hold.keys)) {
        hold.unplacedSince ??= Date.now();
        copyHoldKeys(hold, true);
        if (!behind.querySelector(`[${NOTICE_ATTR}]`)) showHeldNotice(document, behind, "waiting", everyKeyHeld(hold.windowId, hold.keys));
      }
      behindLook ??= setInterval(lookBehind, HELD_BEHIND_LOOK_MS);
    }
  }
  const own = held ? null : heldBehind.get(windowId);
  if (!own) return;
  heldBehind.delete(windowId);
  restWhenNoneBehind();
  islandTrace(`hold-front window=${windowId.slice(-6)} keys=${own.keys.length}`);
  own.resume();
}

/** Keys held for window `host`, behind, which had no hold (its editor handed
 * them back): nothing of the window in front is touched. Its window in front
 * again, a hold of the ordinary kind takes them on. */
function holdKeysBehind(windowId: string, host: HTMLElement, keys: readonly HeldKey[]): void {
  const none = () => undefined;
  const hold: WindowHold = {
    windowId, host, pageId: host.dataset.pageId || null, keys: keys.map((key) => ({ ...key })), listening: false, untilTaken: true,
    goneOnce: false, goneAt: null, swappedAt: null, unplacedSince: Date.now(),
    stop: none, suspend: none, placeCapture: none, relisten: none, take: none, handOffComposition: () => false,
    resume: () => {
      holdKeysWhileWindowOpens(hold.windowId, { untilTaken: true });
      const now = currentHold();
      if (!now || now.windowId !== hold.windowId) return;
      now.keys = [...hold.keys, ...now.keys];
      now.keptAtExpiry = hold.keptAtExpiry;
      now.unplacedSince = hold.unplacedSince;
      copyHoldKeys(now, true);
      keysHeldInMemoryGone(hold);
    },
  };
  heldBehind.set(windowId, hold);
  copyHoldKeys(hold, true);
  behindLook ??= setInterval(lookBehind, HELD_BEHIND_LOOK_MS);
}

/** A word committed in the field of a hold that went behind meanwhile. */
function holdTakesLate(hold: WindowHold, late: readonly HeldKey[]): void {
  if (holdOfWindow(hold.windowId) === hold) {
    for (const key of late) heldWithCorrection(hold.keys, { ...key });
    hold.unplacedSince ??= Date.now();
    copyHoldKeys(hold, true);
    return;
  }
  const host = windowElement(document, windowIdNow(hold.windowId));
  if (host && giveKeysToWindow(host, late)) return;
  keepKeysAtExpiry(document, host, late, hold.pageId);
}

/** A hold behind ends, its keys the caller's. */
function endHoldBehind(hold: WindowHold): void {
  heldBehind.delete(hold.windowId);
  restWhenNoneBehind();
  keysHeldInMemoryGone(hold);
  (windowElement(document, hold.windowId) ?? hold.host)?.querySelector(`[${NOTICE_ATTR}][data-kind="waiting"]`)?.remove();
}

/** A window behind renamed, or swapped for another of its page (`moveHeldKeysToWindow`, `swappedWindow`). */
function holdBehindGoesTo(from: string, to: string): void {
  const hold = heldBehind.get(from);
  if (!hold || heldBehind.has(to)) return;
  heldBehind.delete(from);
  earlierRunsGoTo(to, from);
  hold.windowId = to;
  heldBehind.set(to, hold);
}

function lookBehind(): void {
  const doc = document;
  for (const hold of [...heldBehind.values()]) {
    let host = windowElement(doc, hold.windowId) ?? (hold.host?.isConnected ? hold.host : null);
    if (!host && hold.pageId) {
      const same = doc.querySelectorAll<HTMLElement>(`.wm-window[data-window-id][data-page-id="${CSS.escape(hold.pageId)}"]`);
      if (same.length === 1) host = same[0];
    }
    if (!host) {
      hold.goneAt ??= Date.now();
      if (Date.now() - hold.goneAt < SWAP_CATCH_MS) continue;
      const keys = everyKeyHeld(hold.windowId, hold.keys).map((key) => ({ ...key }));
      const kept = hold.keptAtExpiry;
      endHoldBehind(hold);
      if (holdsTyping(keys) && !kept) keepKeysAtExpiry(doc, null, keys, hold.pageId);
      continue;
    }
    hold.goneAt = null;
    hold.host = host;
    const windowId = host.dataset.windowId;
    if (windowId && windowId !== hold.windowId) holdBehindGoesTo(hold.windowId, windowId);
    if (host.classList.contains("wm-window--focused")) {
      windowTakesTheHold(hold.windowId);
      continue;
    }
    if (!holdsTyping(hold.keys) || hold.keptAtExpiry || keptAtExpiryOff() || unplacedKeysKeptOff()) continue;
    if (Date.now() - (hold.unplacedSince ??= Date.now()) < UNPLACED_KEEP_MS) continue;
    hold.keptAtExpiry = keepKeysAtExpiry(doc, host, everyKeyHeld(hold.windowId, hold.keys), hold.pageId);
    if (hold.keptAtExpiry.pageId !== null) keysHeldInMemoryGone(hold);
  }
}

/** Nothing waits behind: nothing to look at. */
function restWhenNoneBehind(): void {
  if (heldBehind.size > 0 || behindLook === null) return;
  clearInterval(behindLook);
  behindLook = null;
}

/**
 * How a window's editor takes the keys its hold kept, whatever kind of editor
 * it is. A document's needs none given (`.ProseMirror`, HELD_KEYS_INSERT_EVENT);
 * another editor's window gives its own (`ownWindowInput`) and then watches its
 * input with `watchDocumentWindowInput` like a document's: who holds, when it
 * ends and what is kept are the same for all.
 */
export interface WindowInputOwner {
  /** Whether the window's editor takes input at this moment. */
  readonly takesInput: (host: HTMLElement) => boolean;
  





  readonly give: (host: HTMLElement, keys: readonly HeldKey[], how: WindowKeysGiven) => boolean | PromiseLike<boolean>;
  /** Asked once for each key as it is held, in the same step as its press; what
   * it answers comes back with that key (`HeldKey.context`). A window that asks
   * has every press as a key of its own: characters are not run together and
   * a Backspace takes nothing back, it is a key like the others. Throwing, it said nothing. */
  readonly pressContext?: (host: HTMLElement) => unknown;
  /** Whether `target`, a field in the window (an input, a text area, an
   * editable), is where the page itself is typed (a grid cell's own input)
   * rather than a field of the window's own (a title, a find box): its keys
   * are then held like the editor's. Absent or throwing: a field of its own. */
  readonly ownsField?: (target: Element) => boolean;
}
export interface WindowKeysGiven {
  readonly behind: boolean;
  /** More comes after these: a word an input method is still composing, given
   * on its own once it is committed. Otherwise these are all. */
  readonly more: boolean;
  /** Typed while the keys given before were still being put in (`give`
   * answered a promise): these come after them, where they left the caret. */
  readonly following?: boolean;
}
const inputOwners = new Map<string, WindowInputOwner>();
/** Window `windowId`'s editor takes held keys by `owner`. Once it takes input,
 * what an earlier window of its page kept and never placed is offered in it, as
 * a document's editor offers it as it opens (`showKeptTypingFor`). Returns its release. */
export function ownWindowInput(windowId: string, owner: WindowInputOwner): () => void {
  inputOwners.set(windowId, owner);
  const offer = setInterval(() => {
    const host = windowElement(document, windowId);
    if (!host || !windowTakesInput(windowId, host)) return;
    clearInterval(offer);
    offerKeptTypingFor(host);
  }, INPUT_PAUSE_LOOK_MS);
  return () => {
    clearInterval(offer);
    if (inputOwners.get(windowId) === owner) inputOwners.delete(windowId);
  };
}
/** Whether the editor of `host`, window `windowId`, takes input now. */
function windowTakesInput(windowId: string, host: HTMLElement): boolean {
  const owner = inputOwners.get(windowId);
  if (!owner) return windowEditorTakingInput(host) !== null;
  try { return owner.takesInput(host); } catch { return false; }
}
/** Whether `target`, a field in window `windowId`, is its editor's own typing (`ownsField`). */
function ownerOwnsField(windowId: string, target: Element): boolean {
  const owns = inputOwners.get(windowId)?.ownsField;
  if (!owns) return false;
  try { return owns(target) === true; } catch { return false; }
}
/** Whether window `windowId`'s editor says where its keys are pressed (`pressContext`). */
function placesKeys(windowId: string): boolean {
  return inputOwners.get(windowId)?.pressContext !== undefined;
}
/** `key` with what its window's editor says of this moment, when it says any (`pressContext`). */
function withPressContext(windowId: string, key: HeldKey): HeldKey {
  if (key.kind === "unhandled" || key.kind === "pointer") return key;
  const said = inputOwners.get(windowId)?.pressContext;
  const host = said ? windowElement(document, windowId) : null;
  if (!said || !host) return key;
  try { return { ...key, context: said(host) }; } catch { return key; }
}
/** `keys` as they are written to this device and shown in a notice: what is
 * typed, without the moments they were pressed at, characters run together. */
function withoutContext(keys: readonly HeldKey[]): HeldKey[] {
  if (!keys.some((key) => "context" in key || key.kind === "key" || key.kind === "unhandled" || key.kind === "pointer")) return keys.map((key) => ({ ...key }));
  const plain: HeldKey[] = [];
  for (const each of keys) {
    if (each.kind === "key" || each.kind === "unhandled" || each.kind === "pointer") continue;
    const { context, ...key } = each;
    void context;
    heldWithCorrection(plain, key);
  }
  return plain;
}
/** Gives `keys` to the editor of `host`; whether it took them. */
function giveKeysToWindow(host: HTMLElement, keys: readonly HeldKey[], more = false): boolean {
  return offerKeysToWindow(host, keys, more) !== false;
}
/** `giveKeysToWindow`, a promise when the window's editor puts them in over the next frames (`WindowInputOwner.give`). */
function offerKeysToWindow(host: HTMLElement, keys: readonly HeldKey[], more = false, following = false): boolean | PromiseLike<boolean> {
  const behind = !host.classList.contains("wm-window--focused");
  const owner = inputOwners.get(host.dataset.windowId ?? "");
  if (owner) {
    try {
      const given = owner.give(host, keys, following ? { behind, more, following } : { behind, more });
      return typeof given === "boolean" ? given : given && typeof given.then === "function" ? given : false;
    } catch { return false; }
  }
  const editor = host.querySelector<HTMLElement>(".ProseMirror");
  return Boolean(editor && insertKeptKeysAtCaret(editor, keys, behind));
}



function heldGiveFollowOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __sheetHeldGiveFollowOff?: boolean }).__sheetHeldGiveFollowOff === true;
}
/** The longest a window's editor is waited for to put held keys in before what was typed meanwhile is kept and shown. */
const FOLLOW_GIVE_CAP_MS = 10_000;









function holdWhileGiven(host: HTMLElement, pending: PromiseLike<boolean>, pageId: string | null): void {
  if (heldGiveFollowOff()) return;
  const view = host.ownerDocument.defaultView;
  if (!view) return;
  const caught: HeldKey[] = [];
  const catcher = (event: KeyboardEvent) => {
    if (!host.isConnected || !(event.target instanceof Node) || !host.contains(event.target)) return;
    const key = openingKeyOf(event);
    if (key === null || key === "drop") return;
    event.preventDefault();
    event.stopImmediatePropagation();
    caught.push(key);
  };
  let done = false;
  const finish = () => {
    if (done) return;
    done = true;
    clearTimeout(cap);
    view.removeEventListener("keydown", catcher, true);
    if (!caught.length) return;
    const next = host.isConnected ? offerKeysToWindow(host, caught, false, true) : false;
    if (next === true) return;
    if (next === false) {
      keepKeysAtExpiry(host.ownerDocument, host.isConnected ? host : null, caught, pageId);
      return;
    }
    holdWhileGiven(host, next, pageId);
  };
  const cap = setTimeout(finish, FOLLOW_GIVE_CAP_MS);
  view.addEventListener("keydown", catcher, true);
  pending.then(finish, finish);
}

/** The hold now (read past a call that may have begun one). */
function currentHold(): WindowHold | null {
  return held;
}

/** The window's document editor, when it takes input now. */
function windowEditorTakingInput(host: Element): HTMLElement | null {
  const editor = host.querySelector<HTMLElement>(".ProseMirror.note-editor-content") ?? host.querySelector<HTMLElement>(".ProseMirror");
  return editor && editor.isConnected && editor.getAttribute("contenteditable") === "true" ? editor : null;
}
/** How often a window holding keys for an editor that does not take input looks again. */
const INPUT_PAUSE_LOOK_MS = 250;


















export function watchDocumentWindowInput(
  windowId: string, pageWritable: () => boolean,
  // Whether a click may ready the hold: the page known to be writable by this
  // member (not a read-only page, a guest's, an AI draft's, nor one whose
  // verdict is still being checked). Without it no click readies one.
  pressMayReady: () => boolean = () => false,
): () => void {
  if (typeof document === "undefined" || !windowId) return () => undefined;
  const doc = document;
  let look: ReturnType<typeof setInterval> | null = null;
  const ours = () => {
    const hold = holdOfWindow(windowId);
    return hold !== null && hold.verdictCheck === true && hold.pausedBy === "input";
  };
  const stopLooking = () => {
    if (look !== null) clearInterval(look);
    look = null;
  };
  const lookAgain = () => {
    if (!ours()) {
      stopLooking();
      return;
    }
    const host = windowElement(doc, windowId);
    if (!host) {
      stopLooking();
      endVerdictHold(windowId, false);
      return;
    }
    if (!windowTakesInput(windowId, host)) return;
    stopLooking();
    islandTrace(`input-pause-end window=${windowId.slice(-6)} keys=${holdOfWindow(windowId)?.keys.length ?? 0}`);
    endVerdictHold(windowId, true);
  };
  // Whether a key aimed at `target` (null: at the window) is this window's to
  // hold: its editor takes no input, the window in front with the keyboard.
  const holdFor = (target: EventTarget | null): boolean => {
    // A hold listening already takes it (its own listener) -- not one of a window behind.
    if (held?.listening && !heldForWindowBehind(windowId)) return false;
    const host = windowElement(doc, windowId);
    if (!host || !inFront(doc, host) || !hostHasTheKeyboard(host, doc)) return false;
    if (windowTakesInput(windowId, host)) return false;
    if (target instanceof Element && target !== doc.body && target.closest(OWN_FIELD_SELECTOR)) return false;
    if (keyWorksAControl(target)) return false;
    let writable = false;
    try { writable = pageWritable(); } catch { writable = false; }
    if (!writable) return false;
    return true;
  };
  const begin = () => {
    windowTakesTheHold(windowId);
    if (held && held.windowId !== windowId) return null;
    if (!held) holdKeysWhileWindowOpens(windowId, { untilTaken: true });
    const hold = currentHold();
    if (!hold || hold.windowId !== windowId) return null;
    // (A hold of this window's that stopped listening, its keys kept: it takes these on, until the editor takes input.)
    if (!hold.listening) hold.relisten();
    if (!hold.verdictCheck) {
      hold.verdictCheck = true;
      hold.pausedBy = "input";
      islandTrace(`input-pause-hold window=${windowId.slice(-6)} keys=${hold.keys.length}`);
    }
    return hold;
  };
  const onKey = (event: KeyboardEvent) => {
    if (event.defaultPrevented || inputPauseHoldsKeysOff()) return;
    if (!holdFor(event.target)) return;
    const key = placesKeys(windowId) ? placedKeyOf(event) : openingKeyOf(event);
    if (key === null || key === "drop") return;
    const hold = begin();
    if (!hold) return;
    if (key.kind !== "unhandled") event.preventDefault();
    hold.take(key);
    if (look === null && ours()) look = setInterval(lookAgain, INPUT_PAUSE_LOOK_MS);
  };
  // A press in the window's own content while its editor takes no input,
  // that leaves the keyboard on the page or the window's frame: the window's
  // hold begins there and then, its field taking the keyboard, so what comes
  // next is kept whatever road it takes -- a key, an input method's word, or
  // text with no key of its own (a symbol or emoji picker, dictation, a test's
  // typing of a character the keyboard has none for), which a frame or the page
  
  // read-only view left the keyboard on its frame; the leading "ʘ" of the
  // string typed next reached nothing, the keys after it began the hold and
  // went in). The same press notes as the focus guard's (off fields, controls,
  // menus, dialogs, notices), read at its click, on a page this member is
  // known to be able to write (`pressMayReady`): a single click that leaves
  // nothing selected (a drag that selects, a double click on a word, keep the
  // selection they made and the keyboard where it is: copying from a page
  // still opening is theirs). The field has the keyboard only while the hold
  // lasts: once the editor takes input the hold ends and the keyboard goes to
  // the editor, nothing typed or not (endVerdictHold), the field gone with it.
  // `window.__docsPressReadiesHoldOff = true`: as before.
  let pressTimer: ReturnType<typeof setTimeout> | null = null;
  const readyAfterPress = () => {
    pressTimer = null;
    if (inputPauseHoldsKeysOff() || pressReadiesHoldOff()) return;
    const host = windowElement(doc, windowId);
    if (!host || !host.classList.contains("wm-window--focused")) return;
    // The keyboard on the page, the frame or a part of it that takes no typing.
    const active = doc.activeElement;
    if (active && active !== doc.body && active !== doc.documentElement &&
        !(host.contains(active) && !active.closest(OWN_FIELD_SELECTOR) && !active.closest(EDITABLE_SELECTOR))) return;
    if (doc.getSelection()?.isCollapsed === false) return;
    let mayReady = false;
    try { mayReady = pressMayReady(); } catch { mayReady = false; }
    if (!mayReady || !holdFor(null)) return;
    const readied = begin();
    if (!readied) return;
    // (A hold of the window's verdict check already on: its field takes the
    // keyboard now, so text with no key lands there too.)
    readied.placeCapture();
    islandTrace(`input-pause-press window=${windowId.slice(-6)}`);
    if (look === null && ours()) look = setInterval(lookAgain, INPUT_PAUSE_LOOK_MS);
  };
  const onPress = (event: MouseEvent) => {
    if (event.button !== 0 || event.detail > 1 || inputPauseHoldsKeysOff() || pressReadiesHoldOff()) return;
    const host = windowElement(doc, windowId);
    const target = event.target;
    if (!host || !(target instanceof Element) || !host.contains(target)) return;
    if (target.closest(GUARD_LEAVES_SELECTOR) || keyWorksAControl(target)) return;
    if (pressTimer !== null) clearTimeout(pressTimer);
    // After the click's own defaults (the focus and the selection it gives) have run.
    pressTimer = setTimeout(readyAfterPress, 0);
  };
  const watch = {
    look: () => { look ??= setInterval(lookAgain, INPUT_PAUSE_LOOK_MS); },
    ready: () => {
      if (inputWatches.get(windowId) !== watch) return;
      // (Its hold on already, with what the editor handed back: its field takes the keyboard.)
      if (held?.windowId === windowId && held.listening) held.placeCapture();
      else readyAfterPress();
    },
  };
  inputWatches.set(windowId, watch);
  // Its editor shut with the keyboard in it (the room away, the page being
  // prepared): the hold has the keyboard from there, as after a press.
  const shut = new MutationObserver((records) => {
    const editor = records.map((record) => record.target as HTMLElement).find((target) => target.classList.contains("note-editor-content"));
    if (!editor) return;
    // Open again: what was held goes in now, before anything typed into it next.
    if (editor.getAttribute("contenteditable") === "true") {
      if (look !== null) lookAgain();
    } else if (doc.activeElement === editor) readyAfterPress();
  });
  const watched = windowElement(doc, windowId);
  if (watched) shut.observe(watched, { subtree: true, attributes: true, attributeFilter: ["contenteditable"] });
  doc.addEventListener("keydown", onKey, true);
  doc.addEventListener("click", onPress, true);
  return () => {
    if (inputWatches.get(windowId) === watch) inputWatches.delete(windowId);
    shut.disconnect();
    doc.removeEventListener("keydown", onKey, true);
    doc.removeEventListener("click", onPress, true);
    if (pressTimer !== null) clearTimeout(pressTimer);
    stopLooking();
    if (ours()) endVerdictHold(windowId, false);
    // The window's content is going: a notice that went with its frame is
    // counted for it no more (once the frame has left the document).
    setTimeout(reportHeldNotices, 0);
    setTimeout(reportHeldNotices, 1_000);
  };
}




export function focusGuardOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsFocusGuardOff?: boolean }).__docsFocusGuardOff === true;
}
/** What in a window keeps the keyboard a press gives it, or gives it elsewhere. */
const GUARD_LEAVES_SELECTOR = [
  OWN_FIELD_SELECTOR, "[role='menu']", "[role='menubar']", "[role='listbox']", "[role='toolbar']", "[role='tablist']",
  "[role='dialog']", "[role='alertdialog']", "[role='tooltip']", "[data-held-keys-notice]",
].join(", ");
/** How long after a press in the window the keyboard landing on the page or its frame is read as that press's. */
const GUARD_PRESS_MS = 1_000;













export function guardDocumentWindowFocus(windowId: string): () => void {
  if (typeof document === "undefined" || !windowId) return () => undefined;
  const doc = document;
  let pressedAt = 0;
  let timer: ReturnType<typeof setTimeout> | null = null;
  const settle = () => {
    timer = null;
    if (focusGuardOff() || Date.now() - pressedAt > GUARD_PRESS_MS) return;
    const host = windowElement(doc, windowId);
    if (!host || !host.classList.contains("wm-window--focused")) return;
    const active = doc.activeElement;
    if (active && active !== doc.body && active !== doc.documentElement && active !== host) return;
    const editor = windowEditorTakingInput(host);
    if (!editor) return;
    pressedAt = 0;
    const view = (editor as HTMLElement & { editor?: { view?: { focus?: () => void } } }).editor?.view;
    islandTrace(`focus-guard window=${windowId.slice(-6)} from=${active === host ? "frame" : "body"}`);
    try {
      if (view?.focus) view.focus();
      else editor.focus({ preventScroll: true });
    } catch {
      // left where it is
    }
  };
  const onPress = (event: PointerEvent) => {
    if (event.button !== 0 || focusGuardOff()) return;
    const host = windowElement(doc, windowId);
    const target = event.target;
    if (!host || !(target instanceof Element) || !host.contains(target)) return;
    if (target.closest(GUARD_LEAVES_SELECTOR) || keyWorksAControl(target)) return;
    pressedAt = Date.now();
    if (timer !== null) clearTimeout(timer);
    // After the press's own default (the focus it gives) has run.
    timer = setTimeout(settle, 0);
  };
  const onClick = () => { if (pressedAt) settle(); };
  doc.addEventListener("pointerdown", onPress, true);
  doc.addEventListener("click", onClick, true);
  return () => {
    doc.removeEventListener("pointerdown", onPress, true);
    doc.removeEventListener("click", onClick, true);
    if (timer !== null) clearTimeout(timer);
  };
}

/** How long an editor is given to take the keys of a check that ended writable. */
const VERDICT_KEYS_TRIES = 20;
const VERDICT_KEYS_TRY_MS = 100;

/** The hold's capture field, placed again now that nothing has the focus (a view
 * that had it went after the hold began): text an input method or a platform's
 * insertText commits, with no key event, is held there too. */
export function placeHeldKeysCapture(): void {
  held?.placeCapture();
}

/**
 * Ends the hold of window `windowId` without an editor taking it: the window
 * turned out to show a page whose editor takes no held keys (a PDF, a
 * workbook, a deck, code -- only a document's editor does, `takeHeldKeysForWindow`).
 * Its keys are its own surface's from here on. Left to its 30 s, the hold
 * kept every character typed into such a window where no form field had the
 * focus, for an editor that never came.
 */
export function releaseKeysHeldForWindow(windowId: string): void {
  if (windowId) forgetEarlierRuns(windowId);
  const hold = windowId ? holdOfWindow(windowId) : null;
  if (!hold) return;
  if (hold === held) hold.stop();
  else endHoldBehind(hold);
}







export function waitingHoldTakes(dom: Element, key: HeldKey): boolean {
  const host = dom.closest<HTMLElement>(".wm-window[data-window-id]");
  const windowId = host?.dataset.windowId;
  const behind = windowId ? heldBehind.get(windowId) : undefined;
  if (!host || !windowId || !behind) return false;
  if (host.classList.contains("wm-window--focused")) windowTakesTheHold(windowId);
  if (held?.windowId === windowId) {
    held.take(key);
    return true;
  }
  heldWithCorrection(behind.keys, key);
  copyHoldKeys(behind, true);
  return true;
}

/** Whether `target` is the field of a hold (its own keys come as its input). */
export function isHeldKeysCapture(target: EventTarget | null): boolean {
  return target instanceof Element && target.hasAttribute(CAPTURE_ATTR);
}



export function heldTextCatchOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHeldTextCatchOff?: boolean }).__docsHeldTextCatchOff === true;
}

/** Whether a hold's field is left to an input method finishing its word
 * (`handOffComposition`): the editor that took the keys does not take the
 * keyboard from it meanwhile. */
export function heldCompositionFinishing(): boolean {
  return compositionsFinishing > 0;
}
let compositionsFinishing = 0;

/** What `catchTextForHeldView` gives its caller. */
export interface HeldViewTextCatch {
  






  readonly takeOver: () => void;
  /** Stops catching; true when its field had the focus (the editor takes it). */
  readonly stop: () => boolean;
  /** As a hold's `handOffComposition`: the word being composed in the field,
   * whole at its commit, goes to `deliver`; false when none is. */
  readonly handOff: (deliver: (keys: HeldKey[]) => void) => boolean;
}













export function catchTextForHeldView(dom: HTMLElement, live: () => boolean, take: (key: HeldKey) => void): HeldViewTextCatch {
  const doc = dom.ownerDocument;
  let field: CaptureField | null = null;
  let stopped = false;
  let late: { deliver: (keys: HeldKey[]) => void; keys: HeldKey[]; flushing: boolean; giveUp: ReturnType<typeof setTimeout> } | null = null;
  const frame = () => dom.closest<HTMLElement>(".wm-window") ?? dom.parentElement;
  const catching = () => !stopped && live() && !windowHoldsKeysFor(dom);
  const inFrontNow = (host: HTMLElement) => !host.classList.contains("wm-window") || host.classList.contains("wm-window--focused");
  const endLate = () => {
    const was = late;
    if (!was) return;
    late = null;
    compositionsFinishing -= 1;
    clearTimeout(was.giveUp);
    const area = field?.area ?? null;
    field = null;
    const hadFocus = area !== null && doc.activeElement === area;
    area?.remove();
    if (hadFocus) (doc.activeElement as HTMLElement | null)?.blur?.();
    if (was.keys.length) was.deliver(was.keys);
  };
  const given = (key: HeldKey) => {
    if (late) {
      late.keys.push(key);
      if (!late.flushing) {
        late.flushing = true;
        queueMicrotask(endLate);
      }
      return;
    }
    if (catching()) take(key);
    // The window's own hold began meanwhile (its verdict asked anew) and this
    // field has the keyboard still: what comes into it is that hold's, not
    
    else if (!stopped && windowHoldsKeysFor(dom)) held?.take(key);
  };
  const place = () => {
    if (!catching()) return;
    const host = frame();
    if (!host || !inFrontNow(host)) return;
    const active = doc.activeElement;
    if (active && active !== doc.body && active !== field?.area && !focusTakesNoText(host, active)) return;
    if (active !== field?.area && readerSelectionIn(host)) return;
    if (field?.area.isConnected) {
      if (active !== field.area) field.area.focus({ preventScroll: true });
      return;
    }
    field = placeCaptureField(doc, host, given, () => late !== null || catching() || (!stopped && windowHoldsKeysFor(dom)));
  };
  const textTarget = (target: EventTarget | null): boolean => {
    if (!catching() || target === field?.area) return false;
    const host = frame();
    if (!host || !inFrontNow(host) || !hostHasTheKeyboard(host, doc)) return false;
    if (!(target instanceof Element) || target === doc.body || target === doc.documentElement) return true;
    return focusTakesNoText(host, target);
  };
  const onText = (event: Event) => {
    // (Prevented: the window's shield handed it over already.)
    if (event.defaultPrevented || !textTarget(event.target)) return;
    const text = transferredText(event);
    if (text === null) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    for (const key of textAsHeldKeys(text)) take(key);
  };
  const onDragOver = (event: DragEvent) => {
    if (textTarget(event.target) && event.dataTransfer?.types.includes("text/plain")) event.preventDefault();
  };
  let refocus: ReturnType<typeof setTimeout> | null = null;
  const onFocusIn = (event: FocusEvent) => {
    if (!catching() || event.target === field?.area || field?.composing) return;
    if (refocus !== null) clearTimeout(refocus);
    refocus = setTimeout(() => {
      refocus = null;
      place();
    }, 0);
  };
  let pressing = false;
  const onFocusOut = (event: FocusEvent) => {
    if (event.relatedTarget || !catching() || field?.composing) return;
    if (refocus !== null) clearTimeout(refocus);
    refocus = setTimeout(() => {
      refocus = null;
      const host = frame();
      if (!pressing && host && !readerSelectionIn(host)) place();
    }, 0);
  };
  const onPressing = (event: MouseEvent) => { pressing = event.type === "mousedown"; };
  doc.addEventListener("paste", onText, true);
  doc.addEventListener("drop", onText, true);
  doc.addEventListener("dragover", onDragOver, true);
  doc.addEventListener("focusin", onFocusIn, true);
  doc.addEventListener("focusout", onFocusOut, true);
  for (const type of ["mousedown", "mouseup"] as const) doc.addEventListener(type, onPressing, true);
  // Looked at again for a while: the view's focus can come after it holds.
  const looks = setInterval(place, 250);
  const lookEnd = setTimeout(() => clearInterval(looks), 30_000);
  place();
  return {
    takeOver: () => {
      if ((window as Window & { __docsCatchAtHandOverOff?: boolean }).__docsCatchAtHandOverOff !== true) place();
    },
    stop: () => {
      if (stopped) return false;
      stopped = true;
      clearInterval(looks);
      clearTimeout(lookEnd);
      if (refocus !== null) clearTimeout(refocus);
      doc.removeEventListener("paste", onText, true);
      doc.removeEventListener("drop", onText, true);
      doc.removeEventListener("dragover", onDragOver, true);
      doc.removeEventListener("focusin", onFocusIn, true);
      doc.removeEventListener("focusout", onFocusOut, true);
      for (const type of ["mousedown", "mouseup"] as const) doc.removeEventListener(type, onPressing, true);
      if (late) return false;
      const area = field?.area ?? null;
      field = null;
      const hadFocus = area !== null && doc.activeElement === area;
      area?.remove();
      return hadFocus;
    },
    handOff: (deliver) => {
      if (!field?.composing || !field.area.isConnected || late) return false;
      compositionsFinishing += 1;
      late = { deliver, keys: [], flushing: false, giveUp: setTimeout(endLate, COMPOSITION_HAND_OFF_MS) };
      return true;
    },
  };
}

/** The window around `element`, for `returnKeysToWindow`. */
export function windowIdAround(element: Element): string | null {
  return element.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId ?? null;
}

/** How many keys the window around `element` holds now (a hand-over marks
 * where a press of the author's falls among the keys it queues). */
export function heldKeyCountForWindow(element: Element): number {
  const windowId = windowIdAround(element);
  return windowId ? holdOfWindow(windowIdNow(windowId))?.keys.length ?? 0 : 0;
}

/** An editor given keys it could not type before it went (a window's view is built
 * again as its document's room connects) hands them back for the next one. */
export function returnHeldKeysToWindow(windowIdGiven: string | null, keys: readonly HeldKey[]): void {
  if (!windowIdGiven || keys.length === 0) return;
  // (Under the id the window has now: an editor remembers the one it opened in.)
  const windowId = windowIdNow(windowIdGiven);
  windowTakesTheHold(windowId);
  const behind = heldBehind.get(windowId);
  if (behind) {
    behind.keys = [...keys.map((key) => ({ ...key })), ...behind.keys];
    behind.unplacedSince ??= Date.now();
    copyHoldKeys(behind, true);
    return;
  }
  if (held && held.windowId !== windowId && typeof document !== "undefined") {
    const doc = document;
    // Its window gone, the hold goes on in this one with what it has
    // (holdKeysWhileWindowOpens); stopped, what it held was dropped. Another
    // window's hold, still there, is that window's and is left as it is: what
    // comes back here waits behind for this window's next editor.
    const there = held.windowId === OPENING_WINDOW ? null : windowElement(doc, held.windowId) ?? holdHost(doc);
    const mine = windowElement(doc, windowId);
    if (there && held.windowId !== windowId) {
      if (mine && !keptAtExpiryOff() && !holdOfWindowBehindOff()) {
        holdKeysBehind(windowId, mine, keys);
        return;
      }
      if (held.keys.length && !held.keptAtExpiry && !keptAtExpiryOff()) held.keptAtExpiry = keepKeysAtExpiry(doc, there, held.keys);
      held.stop();
    }
  }
  if (held?.windowId !== windowId) holdKeysWhileWindowOpens(windowId);
  if (held?.windowId === windowId) {
    held.keys = [...keys.map((key) => ({ ...key })), ...held.keys];
    // Given back by an editor that held them: copied at once (its own copy goes as it hands them).
    copyHoldKeys(held, true);
  }
}

/** `returnHeldKeysToWindow` for plain text. */
export function returnKeysToWindow(windowId: string | null, text: string): void {
  if (text) returnHeldKeysToWindow(windowId, [{ kind: "text", text }]);
}

/** Whether the window around `element` is holding its keys already: they are not
 * to be held twice by what opens inside it. */
export function windowHoldsKeysFor(element: Element): boolean {
  const windowId = element.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
  return Boolean(held && held.listening && windowId && held.windowId === windowId);
}














export interface HeldIslandTarget {
  /** Whose island: "toc" (an entry of a table of contents), or another kind no
   * editor answers for yet (its keys are kept to insert or copy, never dropped). */
  readonly kind: string;
  /** The island among its kind: an entry's heading id. */
  readonly id: string;
  /** Characters of the island's text before the caret. */
  readonly offset: number;
}

/** What the page's editor is asked with (`HELD_KEYS_ISLAND_EVENT`, on its
 * element): the island's owner types `keys` there and sets `taken`. */
export interface HeldIslandReplay {
  readonly target: HeldIslandTarget;
  readonly keys: readonly HeldKey[];
   
  taken: boolean;
  





  typed?: number;
  /** Set by an owner whose island is there and cannot be typed into yet (the
   * page turned editable this moment and the island is not drawn so): the
   * window goes on holding -- the keys pressed meanwhile join the same run, in
   * order -- and the owner is asked again, for ISLAND_WAIT_MS at most. An
   * island nobody answers for, or that its owner does not find, waits the
   * same time (its table may not be drawn yet). */
  wait?: boolean;
  /** Set with `wait` by an owner whose page does not take input yet (its
   * editor is still read-only as it opens) or whose island is not shown yet
   * (drawn hidden while the first layout stands: nothing hidden takes the
   * focus): this part of the wait is the page's opening, not the island's,
   * and is not counted in ISLAND_WAIT_MS, which runs from the moment the
   * island is drawn, shown and its editor takes input
   * (ISLAND_OPENING_WAIT_MS at most, as long as a page's own keys wait). An
   * owner that said nothing here had the keys typed at the document's start
   * when the page took input, not in the entry pressed. */
  opening?: boolean;
}

/** How long the window goes on holding for an island that is not ready. */
export const ISLAND_WAIT_MS = 3_000;
/** How long it holds on for a page that does not take input yet. */
export const ISLAND_OPENING_WAIT_MS = 30_000;
const ISLAND_WAIT_STEP_MS = 50;

export const HELD_KEYS_ISLAND_EVENT = "mrai-held-keys-island";

/**
 * Asked of the page's editor (on its element) with keys that were kept: it
 * types them at its caret as the keyboard would and sets `typed`. Only on the
 * author's own word -- the notice's Insert press, or a press of theirs in the
 * body while the keys waited.
 */
export const HELD_KEYS_INSERT_EVENT = "mrai-held-keys-insert";
export interface HeldKeysInsert {
  readonly keys: readonly HeldKey[];
  typed: boolean;
  /** Another window is in front: typed with no focus and no scroll. */
  readonly behind?: boolean;
}

function insertKeptKeysAtCaret(element: Element, keys: readonly HeldKey[], behind = false): boolean {
  if (!element.isConnected || keys.length === 0) return false;
  const detail: HeldKeysInsert = { keys, typed: false, ...(behind ? { behind } : {}) };
  try {
    element.dispatchEvent(new CustomEvent<HeldKeysInsert>(HELD_KEYS_INSERT_EVENT, { detail }));
  } catch {
    return false;
  }
  return detail.typed;
}











/** A press of the typist's own in the body of the page whose editor is
 * `element`: on its text, not on an island of it (an entry of a table has its
 * own editable host) and not outside it. */
function pressInBody(element: Element, event: Event): boolean {
  const target = event.target;
  // (Another kind of editor's window, its own place: anywhere in it but the notice, a field or a control.)
  if (element instanceof HTMLElement && inputOwners.has(element.dataset.windowId ?? "")) {
    return target instanceof Element && element.contains(target) && !target.closest(`[${NOTICE_ATTR}], ${OWN_FIELD_SELECTOR}`) && !keyWorksAControl(target);
  }
  return target instanceof Element && element.contains(target) && target.closest("[contenteditable]") === element;
}

function pageIdAround(element: Element, host: Element | null): string | null {
  return (host as HTMLElement | null)?.dataset?.pageId || element.closest<HTMLElement>(".wm-window[data-page-id]")?.dataset.pageId || null;
}

/** On the line a waiting Insert says its wait in. */
const PRESS_FIRST_ATTR = "data-held-keys-press-first";
/** The Insert press of a kept notice waits for a press of the typist's in the body. */
function insertWaitsForBodyPress(element: Element, host: Element | null): void {
  const put = (host ?? element.ownerDocument.body).querySelector<HTMLButtonElement>(`[${NOTICE_ATTR}][data-kind="notPlaced"] [data-held-keys-insert]`);
  if (!put) return;
  put.disabled = true;
  
  // up -- no place is chosen for the author -- so the notice says what opens it).
  const notice = put.closest<HTMLElement>(`[${NOTICE_ATTR}]`);
  const why = pressFirstLine();
  notice?.querySelector(`[${PRESS_FIRST_ATTR}]`)?.remove();
  let hint: HTMLElement | null = null;
  if (notice && why) {
    hint = element.ownerDocument.createElement("div");
    hint.setAttribute(PRESS_FIRST_ATTR, "");
    hint.style.cssText = "margin-top:6px;font-weight:600;";
    hint.textContent = why;
    notice.insertBefore(hint, put);
  }
  const onPress = (event: Event) => {
    if (!put.isConnected) {
      element.removeEventListener("mousedown", onPress, true);
      return;
    }
    if (!pressInBody(element, event)) return;
    put.disabled = false;
    hint?.remove();
    element.removeEventListener("mousedown", onPress, true);
  };
  element.addEventListener("mousedown", onPress, true);
}

/**
 * Words of the reader's a save could not keep in the page (a part room's
 * save refused because the stored part was written by a save it was not
 * told of: lib/collab/document-part-room onMissedWrite), given back: kept on
 * this device under the page and the account as typing kept for it, and
 * shown in the page's window when this tab has it open, to insert or to
 * copy (the next opening shows them otherwise). Each text one paragraph.
 * False when they could not be kept.
 */
export function keepWordsForPage(doc: Document, pageId: string, texts: readonly string[]): boolean {
  const keys: HeldKey[] = [];
  for (const text of texts) {
    if (!text.trim()) continue;
    if (keys.length) keys.push({ kind: "enter", shift: false });
    text.split("\n").forEach((line, index) => {
      if (index) keys.push({ kind: "enter", shift: false });
      if (line) keys.push({ kind: "text", text: line });
    });
  }
  if (!keys.length) return false;
  const labels = heldNoticeLabels();
  const words = labels ? { line: keptLine(labels, false), copy: labels.copy, copied: labels.copied, insert: labels.insert, discard: labels.discard } : null;
  const id = keepAutoRecoverKeptTyping(pageId, { keys, where: null, words });
  const host = [...doc.querySelectorAll<HTMLElement>(".wm-window[data-window-id]")].find((win) => win.dataset.pageId === pageId) ?? null;
  const editor = host?.querySelector<HTMLElement>(".ProseMirror.note-editor-content") ?? host?.querySelector<HTMLElement>(".ProseMirror") ?? null;
  if (id && editor) {
    try { showKeptTypingFor(editor); } catch { /* shown at the next opening */ }
  }
  return id !== null;
}

const keptLookedFor = new WeakSet<Element>();
/** Editors waiting to offer what was kept (`offerKeptTypingFor`). */
const keptOfferWaiting = new WeakSet<Element>();
const KEPT_OFFER_RETRY_MS = 1_000;
const KEPT_OFFER_TRIES = 300;


function keptOfferWaitsOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsKeptOfferWaitsOff?: boolean }).__docsKeptOfferWaitsOff === true;
}












function offerKeptTypingFor(element: Element, tries = 0): void {
  if (keptLookedFor.has(element) || !element.isConnected || insideEditablePreviewLayer(element)) return;
  const windowId = element.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
  const host = element.closest<HTMLElement>(".wm-window[data-window-id]");
  const islandPending = Boolean(held && held.windowId === windowId && pendingIsland());
  const noticeStands = Boolean((host ?? element.ownerDocument.body).querySelector(`[${NOTICE_ATTR}]`));
  if (islandPending || noticeStands) {
    if (keptOfferWaitsOff()) {
      // As before: the pending island defers it to the next asking, a notice ends it.
      if (!islandPending) keptLookedFor.add(element);
      return;
    }
    if (keptOfferWaiting.has(element) && tries === 0) return;
    if (tries >= KEPT_OFFER_TRIES) {
      keptOfferWaiting.delete(element);
      return;
    }
    keptOfferWaiting.add(element);
    setTimeout(() => offerKeptTypingFor(element, tries + 1), KEPT_OFFER_RETRY_MS);
    return;
  }
  keptOfferWaiting.delete(element);
  keptLookedFor.add(element);
  try { showKeptTypingFor(element); } catch { /* nothing shown */ }
}
/**
 * What was typed for a place of this page that did not take it, and was still
 * in its notice when the window went (a reload, the tab closed): shown again
 * in the same notice by the page's next editor, for the same account only
 * (lib/autorecover-store AutoRecoverKeptTyping), one run at a time, oldest
 * first. Nothing is typed by itself: Insert waits for a press in the body.
 */
export function showKeptTypingFor(element: Element): void {
  if (!element.isConnected || insideEditablePreviewLayer(element)) return;
  const doc = element.ownerDocument;
  const host = element.closest<HTMLElement>(".wm-window[data-window-id]");
  const pageId = pageIdAround(element, host);
  if (!pageId) return;
  // A notice stands there already (the keys waiting now, or a run shown): after it.
  if ((host ?? doc.body).querySelector(`[${NOTICE_ATTR}]`)) return;
  for (const record of listAutoRecoverKeptTyping(pageId)) {
    // Keys this tab still holds for an editor (`noteKeysHeldInMemory`): not offered beside them.
    if (runningCopyIds.has(record.id)) continue;
    const keys = heldKeysFrom(record.keys);
    if (!keys || keys.length === 0) {
      forgetAutoRecoverKeptTyping(pageId, record.id);
      continue;
    }
    // The notice its closed window left on the page itself (keepKeysAtExpiry without a window) goes: the window's is
    
    if (host && !keptOfferWaitsOff()) {
      doc.querySelectorAll(`[${NOTICE_ATTR}][${KEPT_ID_ATTR}]`).forEach((notice) => {
        if (notice.getAttribute(KEPT_ID_ATTR) === record.id && !notice.closest(".wm-window")) notice.remove();
      });
    }
    showHeldNotice(doc, host, "notPlaced", keys,
      () => (host && inputOwners.has(host.dataset.windowId ?? "") ? giveKeysToWindow(host, keys) : insertKeptKeysAtCaret(element, keys)), { pageId, id: record.id }, keptWordsFrom(record.words),
      () => showKeptTypingFor(element), undefined, record.where !== null && record.where !== undefined);
    insertWaitsForBodyPress(element, host);
    return;
  }
}
















function keepLaterKeys(element: Element, host: Element | null, kept: HeldKey[], record: KeptRecord | null, where: unknown, words: unknown): void {
  const doc = element.ownerDocument;
  const notice = (host ?? doc.body).querySelector<HTMLElement>(`[${NOTICE_ATTR}][data-kind="notPlaced"]`);
  if (!notice) return;
  // The same capture field a hold has (placeCaptureField): with the focus on
  // nothing an input method has no place to compose, and what it would have
  // committed was nowhere. It is there while these keys are kept and goes in
  // the step that ends the keeping (a press of the mouse takes the focus
  // where it lands, as if the field had never been).
  let field: CaptureField | null = null;
  let stopped = false;
  const standing = () => !stopped && notice.isConnected && notice.getAttribute("data-kind") === "notPlaced";
  const stop = () => {
    stopped = true;
    doc.removeEventListener("keydown", onKey, true);
    doc.removeEventListener("mousedown", stop, true);
    doc.removeEventListener("focusin", onFocus, true);
    const area = field?.area ?? null;
    field = null;
    if (!area) return;
    const hadFocus = doc.activeElement === area;
    area.remove();
    if (hadFocus) (doc.activeElement as HTMLElement | null)?.blur?.();
  };
  const onFocus = (event: FocusEvent) => {
    // The focus in any place of the typist's or the page's choosing ends it.
    if (event.target !== field?.area) stop();
  };
  const add = (key: HeldKey) => {
    if (!standing()) {
      stop();
      return;
    }
    // Its record gone, the notice still there (dealt with in another tab): a new run.
    if (record && !autoRecoverKeptTypingStands(record.pageId, record.id)) kept.length = 0;
    // Backspace takes what is kept, from its end, and nothing of the page.
    if (key.kind === "backspace" && kept.length === 0) return;
    heldWithCorrection(kept, key);
    const area = notice.querySelector("textarea");
    if (area) area.value = heldText(kept);
    if (!record) return;
    const again = keepAutoRecoverKeptTyping(record.pageId, { keys: kept, where, words });
    if (!again) return;
    forgetAutoRecoverKeptTyping(record.pageId, record.id);
    record.id = again;
    notice.setAttribute(KEPT_ID_ATTR, again);
  };
  const onKey = (event: KeyboardEvent) => {
    const active = doc.activeElement;
    if (!standing() || (active && active !== doc.body && active !== field?.area)) {
      stop();
      return;
    }
    const frame = host ?? element.closest(".wm-window");
    if (frame && !frame.classList.contains("wm-window--focused")) return;
    const inField = field !== null && event.target === field.area;
    // A composition's own keys are the input method's: its text comes whole at its end.
    if (inField && (field?.composing || event.isComposing || event.key === "Process" || event.keyCode === 229)) return;
    if (event.metaKey || event.ctrlKey) return;
    const key = openingKeyOf(event);
    if (key === null || key === "drop") return;
    // A character typed into the field arrives as its input, once.
    if (inField && key.kind === "text") return;
    event.preventDefault();
    add(key);
  };
  doc.addEventListener("keydown", onKey, true);
  doc.addEventListener("mousedown", stop, true);
  // (The hold's own field may still have the focus in this step: the hold is
  // stopping and takes it away.)
  const active = doc.activeElement;
  if (!active || active === doc.body || active.hasAttribute(CAPTURE_ATTR)) {
    field = placeCaptureField(doc, host ?? doc.body, add, () => !stopped);
    doc.addEventListener("focusin", onFocus, true);
  }
}

/** `window.__docsKeptKeysGoToAuthorsCaretOff = true`: keys with no place are
 * kept in the notice whatever caret the author has in the body, as before. */
function keptKeysGoToAuthorsCaretOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsKeptKeysGoToAuthorsCaretOff?: boolean }).__docsKeptKeysGoToAuthorsCaretOff === true;
}

/**
 * The last thing the author did with their own hands, and where: the editable
 * it was in (a body, an island of it, a view of an import's first pages), or
 * null for anything else pressed (a control, another window's frame). Keys a
 * hold takes are stopped before they reach the document and are not seen
 * here; keys in a hold's own field or on the page with nothing focused are
 * not a place chosen and leave it as it was.
 */
let lastAuthorPlace: { readonly editable: Element | null } | null = null;
const AUTHOR_PLACE_EVENTS = ["keydown", "beforeinput", "compositionstart", "mousedown"] as const;
function noteAuthorPlace(event: Event): void {
  const target = event.target;
  if (!(target instanceof Element)) return;
  const pressed = event.type === "mousedown";
  if (!pressed && (isHeldKeysCapture(target) || target === target.ownerDocument.body || target === target.ownerDocument.documentElement)) return;
  if (target.closest(`[${NOTICE_ATTR}]`)) return;
  const editable = target.closest("[contenteditable]");
  // A key on something that takes no text (a button with the focus) chooses no place.
  if (!pressed && !editable) return;
  lastAuthorPlace = { editable: editable && editable.getAttribute("contenteditable") !== "false" ? editable : null };
}
if (typeof document !== "undefined") {
  for (const type of AUTHOR_PLACE_EVENTS) document.addEventListener(type, noteAuthorPlace, true);
}

/**
 * The body of the window around `element`, when keys with no place may be
 * typed at its caret: it takes input now, and the last thing the author did
 * with their own hands was in this very editor (typing there, or a press on
 * its text) -- so its caret is where they chose to be, on this page, and
 * nothing they chose since is elsewhere. An editor built anew since (its
 * caret is the document's start, or one put back for them) is not it, nor one
 * whose author last pressed an island, the first pages or another window.
 */
function bodyWithAuthorsCaret(element: Element, host: Element | null): HTMLElement | null {
  if (keptKeysGoToAuthorsCaretOff() || !host || !lastAuthorPlace?.editable) return null;
  const editor = windowEditorTakingInput(host);
  if (!editor || lastAuthorPlace.editable !== editor) return null;
  if (element !== editor && !editor.contains(element) && !element.contains(editor)) return null;
  return editor;
}

function keepIslandKeys(element: Element, windowId: string, keys: readonly HeldKey[], atCaret: boolean, where: HeldIslandTarget | null = null, line?: string, authorsCaret = false): void {
  // (A command kept with them is not run by an Insert press: their text is what is kept.)
  keys = keys.filter((key) => key.kind !== "command");
  if (keys.length === 0 && line === undefined) return;
  const typed = atCaret && insertKeptKeysAtCaret(element, keys);
  islandTrace(`island-keys-left keys=${heldCharacters(keys)} caret=${typed}`);
  if (typed) return;
  const doc = element.ownerDocument;
  const host = element.closest<HTMLElement>(".wm-window[data-window-id]") ?? windowElement(doc, windowIdNow(windowId));
  // Keys with no place of their own (not an island's, not a command's line):
  // before a notice starts keeping them and everything typed after them
  // outside the document, the author's own caret in this page's body is
  // asked -- there they are typed as the keyboard would, and the keyboard is
  
  
  // the page saying Saved).
  // Asked only for keys that were the body's own to begin with (a hand-over's,
  // `keepKeysWithoutPlace`). Keys typed for another field that never took them
  // (a comment's box, `keepKeysForFieldNotOpened`) and an earlier island's
  // run are not typed into the body by themselves: the author's caret there
  // is the word they were commenting on, not where those keys were going.
  if (authorsCaret && !atCaret && where === null && line === undefined && keys.length > 0) {
    const body = bodyWithAuthorsCaret(element, host);
    if (body && insertKeptKeysAtCaret(body, keys)) {
      islandTrace(`kept-keys-typed-at-authors-caret keys=${heldCharacters(keys)}`);
      return;
    }
  }
  clearHeldNotice(doc, host);
  // Kept past the window too (a reload or a closed tab took the notice and
  // what it held): one small record of the page and the account, forgotten
  // on Insert, Copy or Delete. Not kept (no account, no storage, no page
  // named yet): the notice stands as it did.
  const pageId = pageIdAround(element, host);
  const labels = heldNoticeLabels();
  const words = labels ? { line: line ?? keptLine(labels, where !== null), copy: labels.copy, copied: labels.copied, insert: labels.insert, discard: labels.discard } : null;
  const kept: HeldKey[] = keys.map((key) => ({ ...key }));
  const id = pageId && words && holdsTyping(kept) ? keepAutoRecoverKeptTyping(pageId, { keys: kept, where, words }) : null;
  const record: KeptRecord | null = pageId && id ? { pageId, id } : null;
  showHeldNotice(doc, host, "notPlaced", kept, () => insertKeptKeysAtCaret(element, kept), record, null, () => showKeptTypingFor(element), line, where !== null);
  keepLaterKeys(element, host, kept, record, where, words);
  // Insert types at the caret the typist put in the body. With no press of
  // theirs there yet the editor's caret is nobody's choice (the document's
  // start): the button waits for one, and the copy stays.
  if (!atCaret) insertWaitsForBodyPress(element, host);
}

/**
 * Keys held for the document around `element` that have no place of the
 * author's choosing in it (a first-pages hand-over that found none for their
 * caret): kept as an island's untaken keys are -- in the notice, to insert at
 * a caret they put in the body or to copy, on this device under the page and
 * the account -- and what is typed on while nothing has the focus joins them.
 * Never typed by itself.
 */
export function keepKeysWithoutPlace(element: Element, keys: readonly HeldKey[]): void {
  keepIslandKeys(element, windowIdAround(element) ?? "", keys, false, null, undefined, true);
}

/**
 * Keys typed for a field of its own over the document around `element` (a new
 * comment's box, a band's) that never took the keyboard: kept in the notice
 * to insert or copy, as `keepKeysWithoutPlace` keeps them, but never typed at
 * the author's caret in the body -- they were not typing there, and that
 * caret is the selection the field was opened for (typed over it, the keys
 * would replace the word being commented on).
 */
export function keepKeysForFieldNotOpened(element: Element, keys: readonly HeldKey[]): void {
  keepIslandKeys(element, windowIdAround(element) ?? "", keys, false, null);
}

/** `window.__docsPreviewIslandsHeldOff = true`: the first pages' islands take
 * their own keys as before (A/B). */
export function previewIslandsHeld(): boolean {
  return !(typeof window !== "undefined" &&
    (window as Window & { __docsPreviewIslandsHeldOff?: boolean }).__docsPreviewIslandsHeldOff === true);
}

/** Counts only, never what was typed (`window.__docsIslandTrace`). */
function islandTrace(step: string): void {
  if (typeof window === "undefined") return;
  const holder = window as Window & { __docsIslandTrace?: string[] };
  (holder.__docsIslandTrace ??= []).push(`${Math.round(performance.now())}:${step}`);
  if (holder.__docsIslandTrace.length > 80) holder.__docsIslandTrace.shift();
}

/** A row of a table of contents (TableOfContents: the heading it stands for). */
const PREVIEW_TOC_ROW_SELECTOR = "[data-toc-row-id]";
/** The words of an entry in such a row: the island typed into. */
const PREVIEW_TOC_ENTRY_SELECTOR = "[data-toc-entry-text]";

/** A field of a cover page (DocumentCoverPageScene: the property it shows). */
const PREVIEW_COVER_FIELD_SELECTOR = "[data-cover-field]";
/** A footnote's or an endnote's body on its page (pagedEditingExtension), its row and its mark. */
const PREVIEW_NOTE_BODY_SELECTOR = "[data-footnote-body]";
const PREVIEW_NOTE_ROW_SELECTOR = ".paged-edit-seam__footnote";
const PREVIEW_NOTE_MARK_SELECTOR = ".paged-edit-seam__footnote-ref";
/** Where a note's slice on its page begins in the note's whole body. */
export const NOTE_SLICE_START_ATTR = "data-note-slice-start";

function opensForTyping(island: HTMLElement): boolean {
  const editable = island.getAttribute("contenteditable");
  return editable === "true" || editable === "" || editable === "plaintext-only";
}

/**
 * Which island of the first pages `island` is (previewIslandPressed), as the
 * page's editor is asked for it: an entry of a table of contents by its
 * heading; a cover's field by its property and which copy of it on the cover;
 * a note by its id and where its rows on that page begin in its whole body
 * (a note continued over pages is one body, drawn in a slice on each).
 */
export function previewIslandTarget(island: HTMLElement, offsetInIsland: number): HeldIslandTarget {
  if (island.matches(PREVIEW_COVER_FIELD_SELECTOR)) {
    const field = island.getAttribute("data-cover-field") ?? "";
    const scene = island.closest("[data-cover-scene-root]") ?? island.closest(".ProseMirror") ?? island.ownerDocument;
    const copies = Array.from(scene.querySelectorAll(PREVIEW_COVER_FIELD_SELECTOR))
      .filter((copy) => copy.getAttribute("data-cover-field") === field);
    return { kind: "cover", id: `${field}#${Math.max(0, copies.indexOf(island))}`, offset: offsetInIsland };
  }
  if (island.matches(PREVIEW_NOTE_BODY_SELECTOR)) {
    const start = Number(island.getAttribute(NOTE_SLICE_START_ATTR) ?? "0");
    return {
      kind: "footnote",
      id: `${island.getAttribute("data-footnote-body") ?? ""}@${Number.isFinite(start) && start > 0 ? start : 0}`,
      offset: offsetInIsland,
    };
  }
  return {
    kind: "toc",
    id: island.closest(PREVIEW_TOC_ROW_SELECTOR)?.getAttribute("data-toc-row-id") ?? "",
    offset: offsetInIsland,
  };
}











export function previewIslandPressed(
  host: Element,
  target: EventTarget | null,
  point?: { x: number; y: number } | null,
): { island: HTMLElement; atEnd: boolean } | null {
  if (!(target instanceof Element)) return null;
  const within = (island: HTMLElement | null): island is HTMLElement =>
    Boolean(island && host.contains(island) && island.closest(".ProseMirror"));
  const named = (element: Element): { island: HTMLElement; atEnd: boolean } | null => {
    const entry = element.closest<HTMLElement>(PREVIEW_TOC_ENTRY_SELECTOR);
    if (within(entry)) return { island: entry, atEnd: false };
    const row = element.closest<HTMLElement>(PREVIEW_TOC_ROW_SELECTOR);
    const ofRow = row?.querySelector<HTMLElement>(PREVIEW_TOC_ENTRY_SELECTOR) ?? null;
    if (row && host.contains(row) && within(ofRow)) return { island: ofRow, atEnd: true };
    // A cover's field and a note's body, where they take typing (a note that
    // is read-only is no island): what is typed there is written to the
    // document's own attrs, which no edit handed to the page carries.
    const field = element.closest<HTMLElement>(PREVIEW_COVER_FIELD_SELECTOR);
    if (field && host.contains(field) && opensForTyping(field)) return { island: field, atEnd: false };
    const note = element.closest<HTMLElement>(PREVIEW_NOTE_BODY_SELECTOR);
    if (note && host.contains(note) && opensForTyping(note)) return { island: note, atEnd: false };
    // Beside the note's words in its row: the note's end (its mark is the
    // way to its reference, not a place typed in).
    const noteRow = element.closest<HTMLElement>(PREVIEW_NOTE_ROW_SELECTOR);
    if (!noteRow || !host.contains(noteRow) || element.closest(PREVIEW_NOTE_MARK_SELECTOR)) return null;
    const ofNoteRow = noteRow.querySelector<HTMLElement>(PREVIEW_NOTE_BODY_SELECTOR);
    return ofNoteRow && opensForTyping(ofNoteRow) ? { island: ofNoteRow, atEnd: true } : null;
  };
  const direct = named(target);
  if (direct || !point) return direct;
  // Something else of the first pages lies over the row at the point pressed
  
  // still being laid out -- the press went to the note, its keys to no
  // entry): the first row of a table under the point is the one meant.
  const under = target.ownerDocument.elementsFromPoint?.(point.x, point.y) ?? [];
  for (const element of under) {
    const below = named(element);
    if (below) return below;
  }
  return null;
}

/**
 * What was typed for one island of the first pages before the typist pressed
 * another place there (the cover's title, then its author; a note, then the
 * body): each run keeps its own island, in the order typed. The window's hold
 * has the keys of the last place only. One list read as one run, the title's
 * letters were typed into the author with the author's own.
 */
interface EarlierRun { target: HeldIslandTarget; readonly keys: readonly HeldKey[] }
interface EarlierRuns {
  readonly runs: EarlierRun[];
  /** Not taken by their island, to be kept in the notice: one run a line. */
  left: HeldKey[];
  /** When the page was first asked, and since when the island's own time runs. */
  first: number | null;
  since: number;
  /** Asking for them alone (nothing is held for an island now). */
  timer: ReturnType<typeof setInterval> | null;
}
const earlierRuns = new Map<string, EarlierRuns>();

/** The window that held them became `windowId` (the import's, its page's): with its hold. */
function earlierRunsGoTo(windowId: string, from: string): void {
  const store = earlierRuns.get(from);
  if (!store || earlierRuns.has(windowId)) return;
  earlierRuns.delete(from);
  earlierRuns.set(windowId, store);
}

function forgetEarlierRuns(windowId: string): void {
  const store = earlierRuns.get(windowId);
  if (store?.timer) clearInterval(store.timer);
  earlierRuns.delete(windowId);
}

function addRun(all: HeldKey[], keys: readonly HeldKey[], lines: boolean): void {
  if (lines && all.length > 0 && keys.length > 0) all.push({ kind: "enter", shift: false });
  all.push(...keys);
}

/** The keys of every place of window `windowId`, `last` the hold's own. */
function everyKeyHeld(windowId: string, last: readonly HeldKey[], lines = false): readonly HeldKey[] {
  const store = earlierRuns.get(windowId);
  if (!store) return last;
  const all: HeldKey[] = [];
  addRun(all, store.left, lines);
  for (const run of store.runs) addRun(all, run.keys, lines);
  addRun(all, last, lines);
  return all;
}

/** The island pressed has its keys; what is typed from here is for another place. */
function closeIslandRun(): void {
  const target = pendingIsland();
  if (!target || !held || held.keys.length === 0) return;
  let store = earlierRuns.get(held.windowId);
  if (!store) earlierRuns.set(held.windowId, store = { runs: [], left: [], first: null, since: 0, timer: null });
  store.runs.push({ target, keys: held.keys });
  held.keys = [];
  heldIsland = null;
  islandTrace(`island-run-closed kind=${target.kind} runs=${store.runs.length}`);
}

/** How far `keys`, typed at one place of an island, move a place after it. */
function runMoves(keys: readonly HeldKey[]): number {
  let moves = 0;
  for (const key of keys) moves += key.kind === "text" ? key.text.length : key.kind === "backspace" ? -1 : 0;
  return moves;
}

/** The place of `target` once `keys` are typed at `typedAt`: the first pages
 * show none of them, so a later press there was read in the text without them. */
function placeAfterRun(target: HeldIslandTarget, typedAt: HeldIslandTarget, keys: readonly HeldKey[]): HeldIslandTarget {
  if (target.kind !== typedAt.kind || target.id !== typedAt.id || target.offset < typedAt.offset) return target;
  return { ...target, offset: Math.max(0, target.offset + runMoves(keys)) };
}

/** An input method composing somewhere in the document: the focus is not moved. */
let composingNow = false;
let composingWatched = false;
function watchComposing(doc: Document): void {
  if (composingWatched) return;
  composingWatched = true;
  doc.addEventListener("compositionstart", () => { composingNow = true; }, true);
  doc.addEventListener("compositionend", () => { composingNow = false; }, true);
}

/**
 * One step of giving the earlier runs to their islands in the page whose editor
 * is `element`: the first run still waiting is asked for, and one a step is
 * typed (leaving its island writes it, which may draw the page's cover or notes
 * again, the next island with them). The focus goes back where it stood: the
 * last place pressed is the typist's, not an earlier one. True once none waits.
 */
function placeEarlierRun(element: Element, store: EarlierRuns): boolean {
  const run = store.runs[0];
  if (!run) return true;
  const doc = element.ownerDocument;
  watchComposing(doc);
  const now = Date.now();
  if (store.first === null) {
    store.first = now;
    store.since = now;
  }
  const opening = now - store.first < ISLAND_OPENING_WAIT_MS;
  const before = doc.activeElement;
  // Nobody's typing is interrupted for it: an input method composing, or a
  // field, a dialog or another island with the focus, is waited for.
  const free = !composingNow && (!before || before === doc.body || before === element || before.hasAttribute(CAPTURE_ATTR));
  if (element.isConnected && free) {
    const replay = askIslandOwner(element, run.target, run.keys);
    if (replay.taken) {
      const typed = run.keys.slice(0, replay.typed ?? run.keys.length);
      const at = doc.activeElement;
      if (at instanceof HTMLElement && at !== before && at !== doc.body) at.blur();
      if (before instanceof HTMLElement && before !== doc.body && before.isConnected) before.focus({ preventScroll: true });
      store.runs.shift();
      addRun(store.left, run.keys.slice(typed.length), true);
      for (const later of store.runs) later.target = placeAfterRun(later.target, run.target, typed);
      if (heldIsland) heldIsland.target = placeAfterRun(heldIsland.target, run.target, typed);
      store.since = now;
      // The next one, and the last place's own keys, a step later.
      return false;
    }
    if (replay.wait && replay.opening && opening) store.since = now;
  } else if (opening) store.since = now;
  if (now - store.since < ISLAND_WAIT_MS) return false;
  store.runs.shift();
  addRun(store.left, run.keys, true);
  return store.runs.length === 0;
}

/** Earlier runs with nothing held for an island now (the last press was in the
 * body, or its island has had its answer): asked for until each has its place. */
function waitForEarlierRuns(element: Element, windowId: string): void {
  const store = earlierRuns.get(windowId);
  if (!store) return;
  if (store.timer) clearInterval(store.timer);
  store.timer = setInterval(() => {
    if (!placeEarlierRun(element, store)) return;
    const { left } = store;
    forgetEarlierRuns(windowId);
    keepIslandKeys(element, windowId, left, false);
  }, ISLAND_WAIT_STEP_MS);
}

/** The island the typist pressed in the first pages, and the hold its keys are in. */
let heldIsland: { target: HeldIslandTarget; hold: object } | null = null;

function pendingIsland(): HeldIslandTarget | null {
  if (heldIsland && heldIsland.hold !== held) heldIsland = null;
  return heldIsland?.target ?? null;
}

/** Whether the window's keys are being held for an island of the first pages. */
export function keysHeldForPreviewIsland(): boolean {
  return pendingIsland() !== null;
}

/**
 * The typist pressed island `target` in the first pages `element` is in: the
 * window holds every key from here until its page's editor takes them into
 * that island. False when the window cannot hold (no window around): the
 * caller leaves the press alone.
 */
export function holdKeysForPreviewIsland(element: Element, target: HeldIslandTarget): boolean {
  const windowId = windowIdAround(element);
  if (!windowId) return false;
  holdKeysWhileWindowOpens(windowId, { untilTaken: true });
  if (!held || held.windowId !== windowId) return false;
  // Typed for another place of these pages until now: those keys stay that
  // place's, and what comes now is this one's.
  const before = pendingIsland();
  if (before && (before.kind !== target.kind || before.id !== target.id || before.offset !== target.offset)) closeIslandRun();
  heldIsland = { target, hold: held };
  // The first pages' editor may have the focus (a paragraph typed in before):
  // the hold's field takes it, so the keys are the window's.
  const active = element.ownerDocument.activeElement;
  if (active instanceof HTMLElement && active !== element.ownerDocument.body && !active.hasAttribute(CAPTURE_ATTR) &&
    insideEditablePreviewLayer(active)) active.blur();
  held.placeCapture();
  // Said at once, not after a key has waited: nothing typed from here shows in
  // the first pages, and the typist is told it is kept before the first key.
  const host = windowElement(element.ownerDocument, windowId);
  if (!host?.querySelector(`[${NOTICE_ATTR}]`)) showHeldNotice(element.ownerDocument, host, "waiting", everyKeyHeld(windowId, held.keys));
  islandTrace(`island-held kind=${target.kind} offset=${target.offset}`);
  return true;
}

/** The typist pressed elsewhere in the first pages: with nothing held for the
 * island yet it is forgotten; keys already held stay meant for it, and what is
 * typed from here (held too as the first pages hand over) is not its. */
export function forgetPreviewIslandWithoutKeys(): void {
  if (!pendingIsland() || !held) return;
  if (held.keys.length > 0) {
    closeIslandRun();
    return;
  }
  heldIsland = null;
  islandTrace("island-forgotten");
}

/** Stops holding for the window around `element` and gives what was held. */
export function takeHeldKeysForWindow(element: Element): HeldKey[] {
  return takeHeldKeysAndKeyboardForWindow(element).keys;
}






















export function handOverOneQueueOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHandOverOneQueueOff?: boolean }).__docsHandOverOneQueueOff === true;
}

interface HandOverQueue { readonly windowOf: () => HTMLElement | null }
const handOverQueues = new Set<HandOverQueue>();

/** The window an active hand-over's queue is for, around `element` (or holding it). */
function handOverQueueOf(element: Element | null | undefined): HandOverQueue | null {
  if (!element || handOverQueues.size === 0) return null;
  const frame = element.closest(".wm-window");
  for (const queue of handOverQueues) {
    const host = queue.windowOf();
    if (host && (host === frame || host.contains(element))) return queue;
  }
  return null;
}

/** Whether a first-pages hand-over's one queue holds the keys of the window
 * around `element` now (nothing else is to take or hold them). */
export function handOverQueueHolds(element: Element | null | undefined): boolean {
  return handOverQueueOf(element) !== null;
}

function handOverTrace(entry: Record<string, unknown>): void {
  const sink = typeof window === "undefined" ? null : (window as Window & { __docsHandoverTrace?: unknown[] }).__docsHandoverTrace;
  if (Array.isArray(sink) && sink.length < 400) sink.push({ t: Math.round(performance.now()), ...entry });
}

/**
 * Begins the one queue for the window `windowOf` gives (it may be replaced by
 * the page's own as the import goes on: asked at each key). `end` stops it
 * (once); nothing is typed by it -- the keys are the window hold's, taken by
 * the hand-over (`takeHeldKeysForWindow`) after `end`.
 */
export function queueKeysThroughHandOver(windowOf: () => HTMLElement | null): { end: () => void; holding: () => boolean } {
  if (typeof document === "undefined" || handOverOneQueueOff()) return { end: () => undefined, holding: () => false };
  const doc = document;
  const queue: HandOverQueue = { windowOf: () => {
    const host = windowOf();
    return host?.isConnected ? host : null;
  } };
  let ended = false;
  let queued = 0;
  /** The window, when `event` is aimed at its page: the page's body, the hold's field, the page's editor. */
  const aimed = (event: Event): HTMLElement | null => {
    const host = queue.windowOf();
    const target = event.target;
    if (!host || !(target instanceof Element)) return null;
    // The first pages shown again (a view of the preview mounted anew): the author types there.
    if (insideEditablePreviewLayer(target) || target.closest(".local-file-preview-layer")) return null;
    if (isHeldKeysCapture(target)) return host;
    if (target === doc.body || target === doc.documentElement) {
      const front = doc.querySelector(".wm-window--focused");
      return !front || front === host ? host : null;
    }
    if (!host.contains(target)) return null;
    const editable = target.closest<HTMLElement>(EDITABLE_SELECTOR);
    return editable?.classList.contains("ProseMirror") ? host : null;
  };
  /** The window's hold, asked for again if it stopped (one per window): null when another window's stands. */
  const holdFor = (host: HTMLElement): WindowHold | null => {
    const given = host.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
    if (!given) return null;
    const windowId = windowIdNow(given);
    if (held?.windowId !== windowId || !held.listening) holdKeysWhileWindowOpens(windowId, { untilTaken: true });
    return held?.windowId === windowId ? held : null;
  };
  const queueKeys = (event: Event, host: HTMLElement, keys: readonly HeldKey[]): boolean => {
    const hold = holdFor(host);
    if (!hold || keys.length === 0) return false;
    event.preventDefault();
    event.stopImmediatePropagation();
    keysTakenByHold.add(event);
    for (const key of keys) hold.take(key);
    queued += 1;
    if (queued <= 3) handOverTrace({ step: "one-queue-held", type: event.type, keys: hold.keys.length });
    return true;
  };
  const onKey = (event: KeyboardEvent) => {
    if (ended || event.isComposing || event.key === "Process" || event.keyCode === 229) return;
    const host = aimed(event);
    if (!host) return;
    const given = host.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
    const key = given && placesKeys(windowIdNow(given)) ? placedKeyOf(event) : openingKeyOf(event);
    // A shortcut, a modifier, a key the hold does not keep: where it would go, as before.
    if (key === null || key === "drop" || key.kind === "unhandled" || key.kind === "pointer") return;
    queueKeys(event, host, [key]);
  };
  const onBeforeInput = (event: Event) => {
    const input = event as InputEvent;
    if (ended || !input.cancelable || input.isComposing) return;
    // The hold's own field takes its own input (and an input method's word).
    if (isHeldKeysCapture(input.target)) return;
    const host = aimed(input);
    if (!host) return;
    const keys: HeldKey[] = input.inputType === "insertParagraph" ? [{ kind: "enter", shift: false }]
      : input.inputType === "insertLineBreak" ? [{ kind: "enter", shift: true }]
        : input.inputType.startsWith("insert") ? textAsHeldKeys(input.data ?? input.dataTransfer?.getData("text/plain") ?? "")
          : [];
    queueKeys(input, host, keys);
  };
  const onPaste = (event: ClipboardEvent) => {
    if (ended || isHeldKeysCapture(event.target)) return;
    const host = aimed(event);
    if (!host || event.target === doc.body) return;
    const text = event.clipboardData?.getData("text/plain") ?? "";
    // (No text: a picture, left where it goes.)
    if (text) queueKeys(event, host, textAsHeldKeys(text));
  };
  window.addEventListener("keydown", onKey, true);
  window.addEventListener("beforeinput", onBeforeInput, true);
  window.addEventListener("paste", onPaste, true);
  handOverQueues.add(queue);
  handOverTrace({ step: "one-queue-begin" });
  return {
    end: () => {
      if (ended) return;
      ended = true;
      window.removeEventListener("keydown", onKey, true);
      window.removeEventListener("beforeinput", onBeforeInput, true);
      window.removeEventListener("paste", onPaste, true);
      handOverQueues.delete(queue);
      handOverTrace({ step: "one-queue-end", queued });
    },
    holding: () => !ended,
  };
}

/** Where the keyboard stood when a window's hold ended: on the hold's own
 * capture field, or on the page (nothing focused). */
export type HeldKeyboardFrom = "capture" | "body";

/** Whether the keyboard goes to the document after any window's hold (true:
 * every document window that held its keys while it opened, as Word puts the
 * insertion point in a document it opens), or only after an import's own hold
 * (`untilTaken`; set false to limit it to that road). */
const KEYBOARD_AFTER_ANY_HOLD = true;
type KeyboardAfterHoldSwitch = Window & { __docsFocusAfterHoldOff?: unknown };

/** Ends window `windowId`'s hold, in front or behind, and gives what it has;
 * the keyboard only when it was this hold's (never of one behind). */
function takeHoldOfWindow(windowId: string): { keys: HeldKey[]; keyboard: HeldKeyboardFrom | null } {
  const hold = holdOfWindow(windowId);
  if (!hold) return { keys: [], keyboard: null };
  const { keys } = hold;
  const kept = hold.keptAtExpiry;
  const active = document.activeElement;
  const keyboard: HeldKeyboardFrom | null = hold !== held ? null : !active || active === document.body ? "body" : active.hasAttribute(CAPTURE_ATTR) ? "capture" : null;
  if (hold === held) hold.stop();
  else endHoldBehind(hold);
  if (kept) forgetKeptAtExpiry(document, kept);
  return { keys, keyboard };
}












export function takeHeldKeysAndKeyboardForWindow(element: Element): { keys: HeldKey[]; keyboard: HeldKeyboardFrom | null } {
  const taken = takeWindowHoldFor(element);
  // A document's handover awaits its typing in this window: what the window's
  // hold held goes into its queue, behind what it held before, and is typed
  // with it once the page is read and merged -- not now, into a document the
  // merge has not reached (documentHandoverAround). The keyboard is given as ever.
  const handover = taken.keys.length ? documentHandoverAround(element) : null;
  if (!handover) return taken;
  handover.join(taken.keys);
  handOverTrace({ step: "window-keys-join-handover", keys: taken.keys.length });
  return { keys: [], keyboard: taken.keyboard };
}
function takeWindowHoldFor(element: Element): { keys: HeldKey[]; keyboard: HeldKeyboardFrom | null } {
  // A first-pages hand-over's one queue holds the window's keys: the page's
  // editor taking input before the hand-over is made types none of them at
  // its own caret (the document's start); the hand-over takes them, after
  // ending the queue. (A view of the first pages shown again takes them, at
  // the author's caret there.)
  if (handOverQueueHolds(element) && !insideEditablePreviewLayer(element)) {
    handOverTrace({ step: "one-queue-take-refused" });
    return { keys: [], keyboard: null };
  }
  const windowId = element.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
  // The page's editor asks for its window's keys as it opens: what an earlier
  // window of this page kept and never placed is shown again, once an editor.
  offerKeptTypingFor(element);
  // (Counts and the window's tail only: whether an editor asked, and whether it was the hold's window.)
  islandTrace(`hold-take asked=${windowId?.slice(-6) ?? "-"} held=${held ? `${held.windowId.slice(-6)}/${held.keys.length}/${held.listening ? "on" : "off"}` : "-"} editable=${element.getAttribute("contenteditable")}`);
  // The hold's window gone and this one of its page in its place (`swappedWindow`): it holds here now.
  if (held && windowId && held.windowId !== windowId && held.windowId !== OPENING_WINDOW) holdHost(element.ownerDocument);
  // The hold's own window under the id it was renamed to (`holdHost`): it is that window's.
  if (held && windowId && held.windowId !== windowId && held.windowId !== OPENING_WINDOW &&
      !windowElement(element.ownerDocument, held.windowId) && held.host?.isConnected &&
      held.host === element.closest(".wm-window[data-window-id]")) moveHeldKeysToWindow(held.windowId, windowId);
  const earlier = windowId && !insideEditablePreviewLayer(element) ? (earlierRuns.get(windowId) ?? null) : null;
  if (earlier && windowId && (held?.windowId !== windowId || !pendingIsland())) waitForEarlierRuns(element, windowId);
  if (windowId && held?.windowId !== windowId) {
    // Its hold waits behind: taken up again when its window is in front, else
    // given as it stands -- the keyboard is another window's.
    const host = element.closest<HTMLElement>(".wm-window[data-window-id]");
    for (const hold of heldBehind.values()) if (hold.host === host && hold.windowId !== windowId) holdBehindGoesTo(hold.windowId, windowId);
    if (host?.classList.contains("wm-window--focused")) windowTakesTheHold(windowId);
    if (heldBehind.has(windowId)) return verdictKeepsHold(windowId) ? { keys: [], keyboard: null } : takeHoldOfWindow(windowId);
  }
  if (!held || !windowId || held.windowId !== windowId) return { keys: [], keyboard: null };
  // The window's verdict not known yet: the hold goes on until the check ends
  // (endVerdictHold gives the keys, or keeps and shows them). An editor whose
  // pages stood ready meanwhile took it, though the window's shield lets no
  // key into it: the focus went to the shut editor and every character typed
  
  
  if (verdictKeepsHold(windowId)) return { keys: [], keyboard: null };
  const island = pendingIsland();
  // Held for an island of the first pages: no view of the first pages takes
  // them (it would type them at its own caret, and its islands write nothing).
  if (island && insideEditablePreviewLayer(element)) return { keys: [], keyboard: null };
  const { keys } = held;
  const active = element.ownerDocument.activeElement;
  const from: HeldKeyboardFrom | null = !active || active === element.ownerDocument.body ? "body"
    : active.hasAttribute(CAPTURE_ATTR) ? "capture" : null;
  const keyboard = KEYBOARD_AFTER_ANY_HOLD || held.untilTaken ? from : null;
  if (island) {
    const hold = held;
    // Keys of an earlier place go first (waitForIsland).
    const replay: HeldIslandReplay = earlier ? { target: island, keys, taken: false } : askIslandOwner(element, island, keys);
    if (!replay.taken) {
      // Not typed in the island now (not ready, not found, nobody answering
      // yet): nothing is given up and nothing goes to another place; the
      // window holds on and the owner is asked again (waitForIsland).
      // (An editor mounted anew takes the asking over from the one that went.)
      if (islandWait?.hold !== hold || islandWait.element !== element) {
        if (islandWait?.hold === hold) islandWait.cancel();
        waitForIsland(element, island, hold);
      }
      return { keys: [], keyboard: null };
    }
    if (islandWait?.hold === hold) islandWait.cancel();
    const windowIdHeld = hold.windowId;
    hold.stop();
    heldIsland = null;
    // Typed in the island, which has the focus now: the keyboard is the
    // entry's, not the document's. The keys it did not take are kept.
    keepIslandKeys(element, windowIdHeld, keys.slice(Math.min(keys.length, replay.typed ?? keys.length)), false, island);
    return { keys: [], keyboard: null };
  } else {
    // Kept as the hold ran out, and taken now after all: in the page they go.
    const kept = held.keptAtExpiry;
    
    // 66): not taken from under the typist -- the field keeps the focus until
    // the word is committed, and the word goes in at the caret after these
    // keys (kept with a notice where it cannot). The editor does not take the
    // keyboard meanwhile.
    const composing = held.handOffComposition((late) => {
      if (!insertKeptKeysAtCaret(element, late)) keepKeysWithoutPlace(element, late);
    });
    held.stop();
    if (kept) forgetKeptAtExpiry(element.ownerDocument, kept);
    if (composing) return { keys, keyboard: null };
  }
  return { keys, keyboard };
}



function keptAtExpiryOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHeldKeysKeptAtExpiryOff?: boolean }).__docsHeldKeysKeptAtExpiryOff === true;
}

/**
 * An opening's keys no editor took within the hold: kept on this device under
 * the page and the account (autorecover-store AutoRecoverKeptTyping, as an
 * island's untaken keys are) and shown to insert at the caret or to copy. The
 * keys stay the hold's too: an editor that takes them after all types them,
 * and the copy and the notice go (`forgetKeptAtExpiry`).
 */
function keepKeysAtExpiry(doc: Document, host: HTMLElement | null, keys: readonly HeldKey[],
  pageIdGiven: string | null = null, readOnly = false): KeptRecord | { readonly pageId: null } {
  const editor = host?.querySelector<HTMLElement>(".ProseMirror") ?? null;
  const pageId = host ? pageIdAround(editor ?? host, host) : pageIdGiven ?? held?.pageId ?? null;
  const labels = heldNoticeLabels();
  const words = labels ? { line: keptLine(labels, false), copy: labels.copy, copied: labels.copied, insert: labels.insert, discard: labels.discard } : null;
  const kept: HeldKey[] = withoutContext(keys);
  let id: string | null = null;
  try { id = pageId && words ? keepAutoRecoverKeptTyping(pageId, { keys: kept, where: null, words }) : null; } catch { id = null; }
  const record: KeptRecord | null = pageId && id ? { pageId, id } : null;
  clearHeldNotice(doc, host);
  if (readOnly) {
    // The page is read-only now (known): said so, to copy; the record is
    // offered to insert by an opening of the page that may be written.
    showHeldNotice(doc, host, "readOnly", kept, undefined, record);
    return record ?? { pageId: null };
  }
  showHeldNotice(doc, host, "notPlaced", kept,
    () => {
      if (host && inputOwners.has(host.dataset.windowId ?? "")) return giveKeysToWindow(host, kept);
      const now = host?.querySelector<HTMLElement>(".ProseMirror");
      return Boolean(now && insertKeptKeysAtCaret(now, kept));
    }, record, null, undefined, undefined, false);
  if (editor) insertWaitsForBodyPress(editor, host);
  return record ?? { pageId: null };
}

function forgetKeptAtExpiry(doc: Document, kept: KeptRecord | { readonly pageId: null }): void {
  if (kept.pageId !== null) forgetAutoRecoverKeptTyping(kept.pageId, (kept as KeptRecord).id);
  doc.querySelectorAll(`[${NOTICE_ATTR}][data-kind="notPlaced"]`).forEach((notice) => {
    if (kept.pageId === null ? !notice.hasAttribute(KEPT_ID_ATTR) : notice.getAttribute(KEPT_ID_ATTR) === (kept as KeptRecord).id) notice.remove();
  });
}















export const HELD_KEYS_COPY_MS = 500;
/** How often a hold looks whether its window was closed (`holdKeysWhileWindowOpens`). */
export const HELD_KEYS_GONE_LOOK_MS = 500;
interface RunningCopy {
  pageOf: () => string | null;
  keysOf: () => readonly HeldKey[];
  record: KeptRecord | null;
  timer: ReturnType<typeof setTimeout> | null;
}
const runningCopies = new Map<object, RunningCopy>();
const runningCopyIds = new Set<string>();
let runningCopyFlushOn = false;

export function heldKeysCopyOff(): boolean {
  // (The older switch, keys untaken past a hold in memory alone, means memory alone throughout.)
  return typeof window !== "undefined" &&
    ((window as Window & { __docsHeldKeysCopyOff?: boolean }).__docsHeldKeysCopyOff === true || keptAtExpiryOff());
}

function writeRunningCopy(copy: RunningCopy): void {
  if (copy.timer !== null) clearTimeout(copy.timer);
  copy.timer = null;
  const before = copy.record;
  const keys = withoutContext(copy.keysOf());
  const pageId = copy.pageOf();
  let id: string | null = null;
  if (pageId && keys.length) {
    const labels = heldNoticeLabels();
    const words = labels ? { line: labels.notPlaced ?? labels.closed, copy: labels.copy, copied: labels.copied, insert: labels.insert, discard: labels.discard } : null;
    try { id = words ? keepAutoRecoverKeptTyping(pageId, { keys, where: null, words }) : null; } catch { id = null; }
  }
  // Written anew first, the older copy forgotten after: no moment with none.
  if (id && pageId) {
    copy.record = { pageId, id };
    runningCopyIds.add(id);
  } else if (keys.length && before) {
    // Not written (no account, no storage): the older copy is the best there is.
    return;
  } else copy.record = null;
  if (before) {
    runningCopyIds.delete(before.id);
    forgetAutoRecoverKeptTyping(before.pageId, before.id);
  }
}

function flushRunningCopies(): void {
  for (const copy of runningCopies.values()) if (copy.timer !== null) writeRunningCopy(copy);
}

/**
 * The keys `owner` holds in memory changed (`keysOf` reads them as they are
 * then; `pageOf` names their page): copied to this device within
 * `HELD_KEYS_COPY_MS`, or `now`.
 */
export function noteKeysHeldInMemory(owner: object, pageOf: () => string | null, keysOf: () => readonly HeldKey[], now = false): void {
  if (typeof window === "undefined" || heldKeysCopyOff()) return;
  let copy = runningCopies.get(owner);
  if (!copy) runningCopies.set(owner, copy = { pageOf, keysOf, record: null, timer: null });
  copy.pageOf = pageOf;
  copy.keysOf = keysOf;
  if (!runningCopyFlushOn) {
    runningCopyFlushOn = true;
    // A tab hidden or closed has its copies written at once (the timer may never run).
    window.addEventListener("pagehide", flushRunningCopies);
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden") flushRunningCopies();
    });
  }
  if (now) {
    writeRunningCopy(copy);
    return;
  }
  if (copy.timer === null) copy.timer = setTimeout(() => writeRunningCopy(copy), HELD_KEYS_COPY_MS);
}

/** The keys `owner` held in memory went where they belong (typed, kept anew,
 * given to another holder that copies them itself): its copy goes. */
export function keysHeldInMemoryGone(owner: object): void {
  const copy = runningCopies.get(owner);
  if (!copy) return;
  runningCopies.delete(owner);
  if (copy.timer !== null) clearTimeout(copy.timer);
  if (copy.record) {
    runningCopyIds.delete(copy.record.id);
    forgetAutoRecoverKeptTyping(copy.record.pageId, copy.record.id);
  }
}

/** A window's hold's keys (every run of its window), copied (`noteKeysHeldInMemory`). */
function copyHoldKeys(hold: WindowHold, now = false): void {
  if (hold.keptAtExpiry && hold.keptAtExpiry.pageId !== null) return;
  noteKeysHeldInMemory(hold,
    () => hold.pageId ?? hold.host?.dataset.pageId ??
      (typeof document !== "undefined" && hold.windowId ? windowElement(document, windowIdNow(hold.windowId))?.dataset.pageId ?? null : null),
    () => everyKeyHeld(hold.windowId, hold.keys), now);
}

/** The page's id around `element` (its window's), for `noteKeysHeldInMemory`. */
export function heldKeysPageAround(element: Element): string | null {
  return pageIdAround(element, element.closest<HTMLElement>(".wm-window[data-window-id]"));
}

let lastIslandAnswer = "";

function askIslandOwner(element: Element, island: HeldIslandTarget, keys: readonly HeldKey[]): HeldIslandReplay {
  const replay: HeldIslandReplay = { target: island, keys, taken: false };
  try {
    element.dispatchEvent(new CustomEvent<HeldIslandReplay>(HELD_KEYS_ISLAND_EVENT, { detail: replay }));
  } catch {
    // No owner could be asked: the keys wait, then are kept to insert or copy.
  }
  // Asked again every 50 ms while it waits: one line for each different answer.
  const answer = `island-replay kind=${island.kind} keys=${heldCharacters(keys)} taken=${replay.taken} typed=${replay.typed ?? "-"} wait=${replay.wait === true} opening=${replay.opening === true}`;
  if (answer !== lastIslandAnswer) islandTrace(answer);
  lastIslandAnswer = answer;
  return replay;
}

/** The hold that goes on for an island not ready yet, and its asking again. */
let islandWait: { hold: object; element: Element; cancel: () => void } | null = null;

/**
 * `hold` goes on for island `island` of the page whose editor is `element`:
 * its owner is asked again every ISLAND_WAIT_STEP_MS with everything held by
 * then. Every way this ends gives each key a place: the island (`taken`), the
 * caret the typist put in the body themselves meanwhile, or the notice that
 * keeps what was typed to insert or copy (`keepIslandKeys`: the time is up,
 * the island went, the page went, the hold was ended by somebody else). None
 * is dropped unseen, and none is typed where nobody pressed.
 */
function waitForIsland(element: Element, pressed: HeldIslandTarget, hold: WindowHold): void {
  const first = Date.now();
  let started = first;
  const windowId = hold.windowId;
  // The typist's own press in the page's body while the keys wait (the last
  // press decides: one on an island again takes it back).
  let pressedBody = false;
  const onPress = (event: Event) => {
    pressedBody = pressInBody(element, event);
  };
  element.addEventListener("mousedown", onPress, true);
  // What earlier places of the first pages hold, asked for before this one's.
  const earlier = earlierRuns.get(windowId);
  if (earlier?.timer) {
    clearInterval(earlier.timer);
    earlier.timer = null;
  }
  const earlierGoOn = () => {
    if (earlierRuns.get(windowId) === earlier) waitForEarlierRuns(element, windowId);
  };
  const timer = setInterval(() => {
    const keys = hold.keys.slice();
    const island = heldIsland?.hold === hold ? heldIsland.target : pressed;
    if (held !== hold) {
      // Ended by another hand (its window went, released, held anew): the
      // keys it had were given to nobody.
      end();
      if (heldIsland?.hold === hold) heldIsland = null;
      keepIslandKeys(element, windowId, keys, pressedBody, island);
      earlierGoOn();
      return;
    }
    // The typist moved to the body: the keys follow their caret as soon as
    // the page takes input, and the island is asked no more.
    if (pressedBody && keys.length > 0 && insertKeptKeysAtCaret(element, keys)) {
      islandTrace(`island-keys-left keys=${heldCharacters(keys)} caret=true`);
      end();
      hold.stop();
      heldIsland = null;
      earlierGoOn();
      return;
    }
    if (earlier && earlierRuns.get(windowId) === earlier && !placeEarlierRun(element, earlier)) {
      started = Date.now();
      return;
    }
    const replay = askIslandOwner(element, island, keys);
    // The page's own opening is not the island's time.
    if (!replay.taken && replay.wait && replay.opening && Date.now() - first < ISLAND_OPENING_WAIT_MS) started = Date.now();
    if (!replay.taken && element.isConnected && Date.now() - started < ISLAND_WAIT_MS) return;
    end();
    hold.stop();
    heldIsland = null;
    const left: HeldKey[] = earlier ? earlier.left.slice() : [];
    if (earlier) forgetEarlierRuns(windowId);
    addRun(left, replay.taken ? keys.slice(Math.min(keys.length, replay.typed ?? keys.length)) : keys, true);
    keepIslandKeys(element, windowId, left, pressedBody, island);
  }, ISLAND_WAIT_STEP_MS);
  const end = () => {
    clearInterval(timer);
    element.removeEventListener("mousedown", onPress, true);
    if (islandWait?.hold === hold) islandWait = null;
  };
  islandWait = { hold, element, cancel: end };
  islandTrace(`island-wait kind=${pressed.kind} keys=${heldCharacters(hold.keys)}`);
}

// Windows another member opened (a shared instance the room put on this desk),
// as the window's own content says while it is mounted.
const anotherMembersWindows = new Map<string, () => boolean>();

/**
 * Says, for as long as window `windowId` shows its content, whether it is
 * another member's window that came to this desk by itself (a shared instance
 * the room opened here: nobody at this desk asked for it). Such a window never
 * takes the keyboard when its hold ends: the reader did not open it, and a
 * focus there would move their insertion point into somebody else's document
 * unasked. Returns the undo.
 */
export function tellWhetherWindowIsAnotherMembers(windowId: string, isAnothers: () => boolean): () => void {
  anotherMembersWindows.set(windowId, isAnothers);
  return () => {
    if (anotherMembersWindows.get(windowId) === isAnothers) anotherMembersWindows.delete(windowId);
  };
}

/**
 * Whether the document's surface `dom` may take the keyboard now, its window's
 * hold having ended with the keyboard its own: never from anything the reader
 * put the focus on (a title, a find box, a dialog, another window -- only the
 * page's body, or nothing, gives it up), only in the window in front, and not
 * under a finger (a focus there raises the on-screen keyboard over a document
 * that was only opened), and never in another member's window that came to this
 * desk by itself (`tellWhetherWindowIsAnotherMembers`), and never while the
 * reader has words selected outside the document (on text nothing focuses the
 * active element is the body, and a focus here would drop that selection).
 * The focus goes from the
 * body or the hold's own field (aria-hidden, out of the tab order) straight to
 * the editor's surface: one move, nothing in between for a screen reader to
 * announce. `window.__docsFocusAfterHoldOff = true` turns it off.
 *
 * `wasTyping`: not an opening but a view that took no input for a while under
 * a reader whose keyboard was in it as that began. A finger, and a surface
 * that is in no window, do not refuse it then: the on-screen keyboard was up,
 * and the next key would be lost. Everything else holds as above.
 */
export function documentTakesKeyboardAfterHold(dom: Element, { wasTyping = false } = {}): boolean {
  if (typeof window === "undefined") return false;
  if (!wasTyping && (window as KeyboardAfterHoldSwitch).__docsFocusAfterHoldOff) return false;
  if (!wasTyping && window.matchMedia?.("(pointer: coarse)").matches) return false;
  const frame = dom.closest(".wm-window");
  if (frame ? !frame.classList.contains("wm-window--focused") : !wasTyping) return false;
  const windowId = (frame as HTMLElement | null)?.dataset?.windowId;
  if (windowId && anotherMembersWindows.get(windowId)?.()) return false;
  const active = dom.ownerDocument.activeElement;
  if (active && active !== dom.ownerDocument.body && !active.hasAttribute(CAPTURE_ATTR)) return false;
  // Words selected outside the document (a chat reply, a preview: nothing
  // there takes the focus, so it is on the body): the view's focus would
  // clear the reader's selection.
  const selection = dom.ownerDocument.getSelection?.() ?? null;
  if (selection && !selection.isCollapsed && selection.rangeCount > 0) {
    const at = selection.getRangeAt(0).commonAncestorContainer;
    if (!dom.contains(at)) return false;
  }
  return true;
}

/** `takeHeldKeysForWindow`, its characters only (older callers). */
export function takeKeysHeldForWindow(element: Element): string {
  return takeHeldKeysForWindow(element).map((key) => (key.kind === "text" ? key.text : "")).join("");
}

/** What window `windowId` holds, as text (to show a typist who cannot have it
 * typed: the page did not open). Enter reads as a line break. */
export function heldKeysText(windowId: string | null | undefined): string {
  if (!windowId) return "";
  const last = holdOfWindow(windowId)?.keys ?? [];
  return everyKeyHeld(windowId, last, true).map((key) => (key.kind === "text" ? key.text : key.kind === "enter" ? "\n" : key.kind === "tab" ? "\t" : "")).join("");
}

/** A key held while a document's view is handed over (`holdKeysThroughHandover`):
 * a character, or the editing keys a typist uses between them. */
export type PlaceKey = "Escape" | "F2" | "Enter" | "Home" | "End" | "PageUp" | "PageDown" | "ArrowLeft" | "ArrowRight" | "ArrowUp" | "ArrowDown" | "Backspace" | "Delete";
type ArrowKey = "ArrowLeft" | "ArrowRight" | "ArrowUp" | "ArrowDown";
export type HeldKey = ({ kind: "text"; text: string } | { kind: "enter"; shift: boolean } |
  { kind: "backspace" } | { kind: "delete" } | { kind: "tab"; shift: boolean } |
  { kind: "arrow"; key: ArrowKey } | { kind: "shortcut"; name: string } |
  // A Word command, run again in its place when the keys are typed (`heldCommandOf`).
  { kind: "command"; command: string } |
  // Only in a window whose editor says where its keys are pressed (`WindowInputOwner.pressContext`):
  // a key that moves or ends an entry there, with its modifiers...
  { kind: "key"; key: PlaceKey; shift: boolean; mod: boolean } |
  // ...and, in their place in the order, what was pressed and is not held: a
  // key by its name (a paste, an undo), a press of the mouse in the window.
  { kind: "unhandled"; name: string } | { kind: "pointer" }) & {
  /** What the window's editor said of the moment the key was pressed
   * (`WindowInputOwner.pressContext`): handed back with it as it was, never
   * read here, never written to the device. */
  readonly context?: unknown;
};

/** The key `event` stands for, while held, or null for one that is not held
 * (a shortcut, an arrow, a composition: they go where they would). */
export function heldKeyOf(event: KeyboardEvent): HeldKey | null {
  if (event.defaultPrevented || event.isComposing || event.metaKey || event.ctrlKey) return null;
  if (event.key.length === 1) return event.altKey ? null : { kind: "text", text: event.key };
  if (event.altKey) return null;
  if (event.key === "Enter") return { kind: "enter", shift: event.shiftKey };
  if (event.shiftKey) return null;
  if (event.key === "Backspace") return { kind: "backspace" };
  if (event.key === "Delete") return { kind: "delete" };
  return null;
}

/** Whether a key aimed at `target` is the document's, not a field's of its own
 * (a title, a find box, a dialog's input). */
function keyIsTheDocuments(target: EventTarget | null, host: Element): boolean {
  if (!(target instanceof Element)) return true;
  if (target === target.ownerDocument.body || target === target.ownerDocument.documentElement) return true;
  if (!host.contains(target)) return false;
  if (target.closest("input, textarea, select, [role='dialog']")) return false;
  if (keyWorksAControl(target)) return false;
  // Another editable surface in the window (a comment, a field) keeps its keys;
  // the document's own editor (.ProseMirror) is the one being handed over.
  const editable = target.closest<HTMLElement>(EDITABLE_SELECTOR);
  // An import's editable first pages over the window (LocalFilePreviewLayer,
  // marked only while importEditableFirstPagesEnabled) take their own keys:
  // they are handed to the page with what was typed there
  
  // ta-16: typed into the first pages at 6.2 s, in neither editor after).
  if (insideEditablePreviewLayer(editable)) return false;
  return !editable || editable.classList.contains("ProseMirror");
}

/** `keys` as they read once typed: a Backspace takes back the character held
 * just before it (the typist corrected what the page did not show yet). */
function heldWithCorrection(keys: HeldKey[], key: HeldKey): void {
  const last = keys[keys.length - 1];
  // Pressed at a place its editor named: a key of its own (`pressContext`).
  if ("context" in key || (last && "context" in last)) {
    keys.push(key);
    return;
  }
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

/** The keys a document window holds while its view is handed over, until taken. */
export interface HandoverKeys {
  /** What was held, in the order typed (characters run together). */
  readonly keys: () => readonly HeldKey[];
  /** Stops holding and gives what was held. */
  readonly take: () => HeldKey[];
  /** Stops holding; what was held is dropped. */
  readonly stop: () => void;
  /** Whether it still holds what is typed (false once taken, stopped, past
   * its time or full: keys typed then go where they would). */
  readonly holding: () => boolean;
  /** Holds `event` as if it had reached the holder itself (a key whose own
   * dispatch is what began the hold: a listener added during it never hears
   * it); true when held. */
  readonly hold?: (event: KeyboardEvent) => boolean;
}

/** How many characters a handover holds at most (a typist's minutes of it):
 * past that the keys go where they would, the view refusing them in sight. */
export const HANDOVER_MOST_CHARACTERS = 20_000;

/** The inputs that bring text with no key of their own, held through a handover. */
/** How long a composition going on as a handover's keys are taken is waited for. */
const LATE_COMPOSITION_MS = 60_000;
const HANDOVER_TEXT_INPUTS = new Set(["insertText", "insertReplacementText", "insertFromPaste", "insertFromDrop", "insertFromYank", "insertFromPasteAsQuotation"]);

function heldCharacters(keys: readonly HeldKey[]): number {
  return keys.reduce((count, key) => count + (key.kind === "text" ? key.text.length : 1), 0);
}

/** Keys held before (a closed tab's, kept with its handover copy) given to
 * the handover that types them: they are taken as a live hold's are. */
export function heldKeysGiven(keys: readonly HeldKey[]): HandoverKeys {
  const held = keys.map((key) => ({ ...key }));
  return { keys: () => held, take: () => held.splice(0), stop: () => { held.length = 0; }, holding: () => false };
}

/** Whether `value` reads as held keys (one kept in storage, read back). */
export function heldKeysFrom(value: unknown): HeldKey[] | null {
  if (!Array.isArray(value)) return null;
  const keys: HeldKey[] = [];
  for (const item of value) {
    const kind = item && typeof item === "object" ? (item as { kind?: unknown }).kind : null;
    if (kind === "text" && typeof (item as { text?: unknown }).text === "string" && (item as { text: string }).text) {
      keys.push({ kind, text: (item as { text: string }).text });
    } else if (kind === "enter") keys.push({ kind, shift: (item as { shift?: unknown }).shift === true });
    else if (kind === "backspace" || kind === "delete") keys.push({ kind });
    else if (kind === "tab") keys.push({ kind, shift: (item as { shift?: unknown }).shift === true });
    else if (kind === "arrow" && ARROW_KEYS.has(String((item as { key?: unknown }).key))) keys.push({ kind, key: (item as { key: ArrowKey }).key });
    else if (kind === "shortcut" && SAFE_HELD_SHORTCUTS.has(String((item as { name?: unknown }).name))) keys.push({ kind, name: (item as { name: string }).name });
    // A command in a copy read back is not run by an Insert press: its text alone is offered.
    else if (kind === "command") continue;
    else return null;
  }
  return keys;
}























export function handoverJoinsWindowQueueOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHandoverJoinsWindowQueueOff?: boolean }).__docsHandoverJoinsWindowQueueOff === true;
}
interface DocumentHandoverQueue {
  readonly host: () => Element | null;
  /** Until its keys are taken (or dropped): past its time it holds no more itself, and still takes the window's. */
  readonly awaited: () => boolean;
  readonly join: (keys: readonly HeldKey[]) => void;
}
const documentHandoverQueues = new Set<DocumentHandoverQueue>();
/** The document handover whose keys are still to be typed in the window around `element`. */
function documentHandoverAround(element: Element): DocumentHandoverQueue | null {
  if (documentHandoverQueues.size === 0 || handoverJoinsWindowQueueOff()) return null;
  const frame = element.closest(".wm-window");
  for (const queue of documentHandoverQueues) {
    if (!queue.awaited()) continue;
    const host = queue.host();
    if (!host) continue;
    const hostFrame = host.closest(".wm-window");
    if (frame ? hostFrame === frame : host === element || host.contains(element) || element.contains(host)) return queue;
  }
  return null;
}
/** Whether a document's handover in the window around `element` still awaits its typing (its queue is the window's). */
export function documentHandoverAwaited(element: Element): boolean {
  return documentHandoverAround(element) !== null;
}

/** What a document's handover queue holds counts as input outside the document from this long after its first key. */
export const HANDOVER_KEYS_OUTSIDE_AFTER_MS = 2_000;
/** What a document's handover queue holds and has not typed this long after its first key is kept in the notice. */
export const HANDOVER_KEYS_KEEP_MS = 60_000;
/** The source the keys a document's handover holds are counted under (lib/input-outside-document). */
export const HANDOVER_KEYS_OUTSIDE_SOURCE = "docs-handover-held";


/** Counts only (office experience `handover_keys_kept`): how the handover's keys were kept, and how many. */
export function sayHandoverKeysKept(element: Element, how: "limit" | "stop" | "left", keys: number): void {
  const pageId = element.closest<HTMLElement>(".wm-window[data-page-id]")?.dataset.pageId;
  if (pageId) reportOfficeExperience("handover_keys_kept", { pageId, pageType: "document", code: `${how}.n${keys < 10 ? keys : "10up"}` });
}
export function handoverKeysKeptAtLimitOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsHandoverKeysKeptAtLimitOff?: boolean }).__docsHandoverKeysKeptAtLimitOff === true;
}

/**
 * Holds what is typed into a document while its view is handed over to another
 * (a page read again as parts: its room retired, the view built anew), from
 * the moment the old view's edits are taken until the new view has its caret.
 * Word never drops a key it was typed: neither does this. Every held key is
 * kept from the old view too (prevented): what it had was taken already, so a
 * key that reached it afterwards would be in neither view.
 *
 * Held only while the keyboard is the document's: its window in front, nothing
 * else focused (`hostHasTheKeyboard`), the key not a field's of its own. After
 * `longestMs`, or HANDOVER_MOST_CHARACTERS, it holds no more; what it held is
 * kept until taken (`onHeld` is told of each key held, to keep them past the
 * tab: autorecover-store noteAutoRecoverHandoverKeys).
 */
export function holdKeysThroughHandover(
  host: () => Element | null,
  longestMs = 180_000,
  onHeld?: (keys: readonly HeldKey[]) => void,
): HandoverKeys {
  const held: HeldKey[] = [];
  if (typeof document === "undefined") {
    return { keys: () => held, take: () => held.splice(0), stop: () => undefined, holding: () => false };
  }
  const doc = document;
  // Keys it holds are the author's typing outside the document until typed:
  // counted so from HANDOVER_KEYS_OUTSIDE_AFTER_MS after the first (the status
  // does not say Saved, closing the window asks), and kept in the notice at
  // HANDOVER_KEYS_KEEP_MS if the handover has not typed them -- not held
  
  // window's hold gave its 14 words to a handover that never came (its view
  // waited, not handed); the editor had none, nothing was kept or said, the
  // page said Saved and the window closed without a word.
  let firstHeldAt: number | null = null;
  let limitTimer: ReturnType<typeof setTimeout> | null = null;
  let countedFor: string | null = null;
  // The window it held for, as last seen: its view may be gone when it is stopped (unmounted, read again).
  let lastWindowId: string | null = null;
  const windowOfHost = (): string | null => {
    const element = host();
    const windowId = element?.isConnected ? windowIdAround(element) : null;
    if (windowId) lastWindowId = windowId;
    return windowId ?? lastWindowId;
  };
  /** Where what it held is kept in the notice: its view, else its window if still there (the view rebuilt in it). */
  const keepingPlace = (): Element | null => {
    const element = host();
    // (A notice stands in a window: a view in none -- a tab going -- leaves its record as before.)
    if (element?.isConnected && element.closest(".wm-window")) return element;
    const windowId = windowOfHost();
    return windowId ? doc.querySelector(`.wm-window[data-window-id="${CSS.escape(windowId)}"]`) : null;
  };
  const count = (n: number) => {
    const windowId = n > 0 ? windowOfHost() : countedFor;
    if (countedFor && countedFor !== windowId) reportInputOutsideDocument(countedFor, HANDOVER_KEYS_OUTSIDE_SOURCE, 0);
    if (windowId) reportInputOutsideDocument(windowId, HANDOVER_KEYS_OUTSIDE_SOURCE, n);
    countedFor = n > 0 ? windowId : null;
  };
  const clearLimit = () => {
    if (limitTimer !== null) clearTimeout(limitTimer);
    limitTimer = null;
    firstHeldAt = null;
    count(0);
  };
  const atLimit = () => {
    limitTimer = null;
    if (firstHeldAt === null) return;
    const since = Date.now() - firstHeldAt;
    if (!holdsTyping(held)) { clearLimit(); return; }
    if (since < HANDOVER_KEYS_KEEP_MS) {
      count(1);
      limitTimer = setTimeout(atLimit, HANDOVER_KEYS_KEEP_MS - since);
      return;
    }
    // Not typed by now: kept in the notice (and on this device), the queue holding on for what comes.
    const element = keepingPlace();
    if (!element) { limitTimer = setTimeout(atLimit, 1_000); return; }
    const kept = held.splice(0);
    firstHeldAt = null;
    count(0);
    handOverTrace({ step: "handover-keys-kept-at-limit", keys: kept.length });
    onHeld?.(held);
    keepKeysWithoutPlace(element, kept);
    sayHandoverKeysKept(element, "limit", kept.length);
  };
  const armLimit = () => {
    if (handoverKeysKeptAtLimitOff() || firstHeldAt !== null || !holdsTyping(held)) return;
    windowOfHost();
    firstHeldAt = Date.now();
    limitTimer = setTimeout(atLimit, HANDOVER_KEYS_OUTSIDE_AFTER_MS);
  };
  /**
   * Stopped with keys it held and never typed (its view unmounted, read again,
   * the handover withdrawn): said now, not left unsaid on this device alone --
   * kept in the notice where its view or window still is, their own record
   * written without them (`onHeld`), so the page's next view does not type
   * them again. With neither there (the window closed: closing asked, they
   * were counted), the record stays for the page's next opening, as before.
   */
  const keepOnStop = () => {
    if (handoverKeysKeptAtLimitOff() || !holdsTyping(held)) return;
    const element = keepingPlace();
    if (!element) return;
    const kept = held.splice(0);
    handOverTrace({ step: "handover-keys-kept-at-stop", keys: kept.length });
    onHeld?.(held);
    keepKeysWithoutPlace(element, kept);
    sayHandoverKeysKept(element, "stop", kept.length);
  };
  let stopped = false;
  // An input method composing in the document as the hold is taken: its word
  // is given whole at its commit to the view that has the caret then
  // (`giveLate`), never to the view that went; a composition that never
  // commits (its view taken down under it) is kept with what it showed last,
  // in a notice to insert or copy, never typed by itself.
  let composingIn: EventTarget | null = null;
  let composedSoFar = "";
  let givenLate = false;
  let lateWatch: ReturnType<typeof setInterval> | null = null;
  const listeners: [string, (event: never) => unknown][] = [];
  const stop = () => {
    if (stopped) return;
    stopped = true;
    clearTimeout(timer);
    for (const [type, listener] of listeners) {
      if (givenLate && type.startsWith("composition")) continue;
      doc.removeEventListener(type, listener as EventListener, true);
    }
  };
  const documentsNow = (target: EventTarget | null): boolean => {
    const element = host();
    if (!element) return false;
    const frame = element.closest(".wm-window");
    if (frame && !frame.classList.contains("wm-window--focused")) return false;
    return hostHasTheKeyboard(frame ?? element, doc) && keyIsTheDocuments(target, frame ?? element);
  };
  const holdKeys = (keys: readonly HeldKey[]): boolean => {
    if (heldCharacters(held) >= HANDOVER_MOST_CHARACTERS) {
      stop();
      return false;
    }
    for (const key of keys) heldWithCorrection(held, key);
    onHeld?.(held);
    armLimit();
    return true;
  };
  const onKey = (event: KeyboardEvent): boolean => {
    if (stopped) return false;
    const key = heldKeyOf(event);
    if (!key || !documentsNow(event.target)) return false;
    // The window's hold listens: it takes the key (and gives it here with the rest, in the order typed).
    const element = handoverJoinsWindowQueueOff() ? null : host();
    if (element && windowHoldsKeysFor(element)) return false;
    if (!holdKeys([key])) return false;
    event.preventDefault();
    event.stopImmediatePropagation();
    return true;
  };
  
  // dictation's, a spelling suggestion, a paste, a drop -- it went into the
  // view being handed over, whose edits were taken already, and with it
  
  // the page, each "ʘ" around them in neither view nor store).
  const onText = (event: Event) => {
    if (stopped || heldTextCatchOff() || !documentsNow(event.target)) return;
    if (event.type === "beforeinput" && !HANDOVER_TEXT_INPUTS.has((event as InputEvent).inputType)) return;
    const text = transferredText(event);
    if (text === null) return;
    if (!holdKeys(textAsHeldKeys(text))) return;
    event.preventDefault();
    event.stopImmediatePropagation();
  };
  // An input method's composing cannot be refused as it goes: its word, at
  // its commit, is held whole (the view it was composed in is the one that
  // goes; what that view shows of it is never read again).
  const onCompositionStart = (event: CompositionEvent) => {
    if (!stopped && !heldTextCatchOff() && documentsNow(event.target)) {
      composingIn = event.target;
      composedSoFar = "";
    }
  };
  const onCompositionUpdate = (event: CompositionEvent) => {
    if (composingIn !== null && event.target === composingIn) composedSoFar = event.data || "";
  };
  const endLate = () => {
    givenLate = false;
    if (lateWatch !== null) clearInterval(lateWatch);
    lateWatch = null;
    for (const type of ["compositionstart", "compositionupdate", "compositionend"]) {
      const entry = listeners.find(([name]) => name === type);
      if (entry) doc.removeEventListener(type, entry[1] as EventListener, true);
    }
  };
  const onCompositionEnd = (event: CompositionEvent) => {
    if (composingIn === null || event.target !== composingIn) return;
    composingIn = null;
    const text = event.data;
    if (givenLate) {
      endLate();
      if (text) giveLate(textAsHeldKeys(text), true);
      return;
    }
    if (!stopped && text) holdKeys(textAsHeldKeys(text));
  };
  // The word committed after the hold was taken: typed at the caret of the
  // page's view that has it now (as kept keys are, HELD_KEYS_INSERT_EVENT),
  // else kept with a notice. Only kept when `committed` is false.
  const giveLate = (keys: HeldKey[], committed: boolean) => {
    if (!keys.length) return;
    const element = host();
    const editorDom = element?.querySelector(".ProseMirror.note-editor-content") ?? element?.querySelector(".ProseMirror") ??
      (element?.matches(".ProseMirror") ? element : null);
    if (!editorDom) return;
    if (committed && insertKeptKeysAtCaret(editorDom, keys)) return;
    // (Kept without asking for the author's caret: a committed word was just
    // refused there, and what an input method only showed is never typed by itself.)
    keepIslandKeys(editorDom, windowIdAround(editorDom) ?? "", keys, false, null);
  };
  const listen = <E extends Event>(type: string, listener: (event: E) => unknown) => {
    listeners.push([type, listener as (event: never) => unknown]);
    doc.addEventListener(type, listener as EventListener, true);
  };
  // The window's one queue while its keys are awaited (documentHandoverAround).
  let awaited = true;
  const queue: DocumentHandoverQueue = {
    host,
    awaited: () => awaited,
    join: (keys) => {
      for (const key of keys) heldWithCorrection(held, { ...key });
      if (keys.length) onHeld?.(held);
      armLimit();
    },
  };
  documentHandoverQueues.add(queue);
  const leave = () => {
    awaited = false;
    documentHandoverQueues.delete(queue);
  };
  // Past its time it holds no more; what it held waits to be taken.
  const timer = setTimeout(stop, longestMs);
  listen("keydown", onKey);
  listen("beforeinput", onText);
  listen("paste", onText);
  listen("drop", onText);
  listen("compositionstart", onCompositionStart);
  listen("compositionupdate", onCompositionUpdate);
  listen("compositionend", onCompositionEnd);
  const take = () => {
    if (!stopped && composingIn !== null) {
      givenLate = true;
      const since = Date.now();
      // Its view taken down under it before it committed (no end comes), or
      // a commit that never comes: what it showed last is kept, not typed.
      lateWatch = setInterval(() => {
        const gone = composingIn instanceof Node && !composingIn.isConnected;
        if (!givenLate || (!gone && Date.now() - since < LATE_COMPOSITION_MS)) return;
        const shown = composedSoFar;
        composingIn = null;
        endLate();
        giveLate(textAsHeldKeys(shown), false);
      }, 250);
    }
    stop();
    leave();
    clearLimit();
    return held.splice(0);
  };
  return {
    keys: () => held,
    take,
    stop: () => { stop(); leave(); keepOnStop(); clearLimit(); held.length = 0; },
    holding: () => !stopped,
    hold: onKey,
  };
}

/** Whether `event` is a key a document's handover would hold for the editor
 * in `host` (its window in front, nothing else focused, not a field's own). */
export function keyHeldForDocument(event: KeyboardEvent, host: Element | null): boolean {
  if (!host || typeof document === "undefined" || !heldKeyOf(event)) return false;
  const frame = host.closest(".wm-window");
  if (frame && !frame.classList.contains("wm-window--focused")) return false;
  return hostHasTheKeyboard(frame ?? host, document) && keyIsTheDocuments(event.target, frame ?? host);
}

/** The view `typeHeldKeys` types into (a TipTap editor's, or a bare one). */
/**
 * Dispatched on the editor's DOM (bubbling) just before held keys are typed
 * into it: they are the author's typing, made by no event of theirs on that
 * editor. A first-pages preview counts it as the author's touch
 * (DocxFirstPagesPreview: the document before them is the one its edits are
 * planned against; taken after them, the hand-over paired nothing and gave
 * every key back, sp0x ab-05 R546-D75).
 */
export const HELD_KEYS_TYPING_EVENT = "mrai-held-keys-typing";

export interface HeldKeysTarget {
  readonly view: {
    readonly dom?: EventTarget;
    readonly state: { readonly selection: { readonly from: number; readonly to: number }; readonly tr: { insertText(text: string, from?: number, to?: number): unknown } };
    dispatch(tr: never): void;
    someProp(name: "handleTextInput", f: (handler: (view: never, from: number, to: number, text: string, deflt: () => unknown) => boolean | void) => boolean | void): boolean | void;
  };
  readonly commands: { keyboardShortcut(name: string): boolean };
}

/** Types `keys` at the caret of `editor` as the keyboard would: a character
 * through the view's text input (input rules, tracked changes), the editing
 * keys through its key bindings. `behind`: its window is not in front -- the
 * view does not scroll. */
export function typeHeldKeys(editor: HeldKeysTarget, keys: readonly HeldKey[], behind = false): void {
  const { view } = editor;
  if (keys.length) {
    try {
      view.dom?.dispatchEvent(new Event(HELD_KEYS_TYPING_EVENT, { bubbles: true }));
    } catch {
      // no DOM to tell: typed all the same
    }
  }
  // Behind another window the view stays where its reader left it (`viewTypedBehind`).
  if (behind) typingBehind.add(view);
  try {
    typeEach(editor, keys);
  } finally {
    typingBehind.delete(view);
  }
}

const typingBehind = new WeakSet<object>();
/** Whether `view` is being typed into behind another window (`typeHeldKeys`): it does not scroll to its caret. */
export function viewTypedBehind(view: object): boolean {
  return typingBehind.has(view);
}

function typeEach(editor: HeldKeysTarget, keys: readonly HeldKey[]): void {
  const { view } = editor;
  for (let at = 0; at < keys.length; at++) {
    const key = keys[at];
    if (key.kind === "command") {
      // The command now, in its place: what was typed after it follows it
      // there (a field it opened, or the page); a command that does not run
      // takes none of it into the page (`keepKeysAfterCommandNotRun`).
      const rest = keys.slice(at + 1);
      if (!runHeldCommand(editor, key.command)) {
        keepKeysAfterCommandNotRun(view.dom, rest);
        return;
      }
      const field = view.dom ? openingFields.get(view.dom) : undefined;
      if (field && rest.length) {
        // Up to the next command: the field takes text, not commands, and one after it is not run.
        const next = rest.findIndex((each) => each.kind === "command");
        field(rest.slice(0, next < 0 ? rest.length : next).map((each) => ({ ...each })));
        if (next >= 0) keepKeysAfterCommandNotRun(view.dom, rest.slice(next + 1));
        return;
      }
      continue;
    }
    // (Only of a window that says where its keys are pressed, which types them itself.)
    if (key.kind === "key" || key.kind === "unhandled" || key.kind === "pointer") continue;
    if (key.kind === "arrow") {
      moveCaretFor(view as unknown as EditorView, key.key);
      continue;
    }
    if (key.kind !== "text") {
      editor.commands.keyboardShortcut(key.kind === "enter" ? (key.shift ? "Shift-Enter" : "Enter")
        : key.kind === "backspace" ? "Backspace" : key.kind === "delete" ? "Delete"
          : key.kind === "tab" ? (key.shift ? "Shift-Tab" : "Tab") : key.name);
      continue;
    }
    for (const character of Array.from(key.text)) {
      const { from, to } = view.state.selection;
      const deflt = () => view.state.tr.insertText(character, from, to);
      const handled = view.someProp("handleTextInput", (handler) => handler(view as never, from, to, character, deflt));
      if (!handled) view.dispatch(deflt() as never);
    }
  }
}

/** Runs a held Word command for `editor` (its runner: `registerHeldCommandRunner`):
 * not behind another window (it would open its field there, out of sight). */
function runHeldCommand(editor: HeldKeysTarget, command: string): boolean {
  const { view } = editor;
  if (!view.dom || typingBehind.has(view)) return false;
  const run = commandRunners.get(view.dom);
  islandTrace(`held-command ${command} runner=${run ? 1 : 0}`);
  if (!run) return false;
  try {
    // From the page's keyboard, as it was pressed: a command that opens a field
    // (a comment's box, a note's body) holds what follows for it only then.
    const focusable = view as unknown as { hasFocus?: () => boolean; focus?: () => void };
    if (focusable.hasFocus?.() === false) focusable.focus?.();
    return run(command) === true;
  } catch {
    return false;
  }
}

/**
 * A command held with the keys did not run when they were typed (the page
 * read-only still, no editor to run it, its window behind another): neither
 * it nor what was typed after it goes into the page -- the typist meant that
 * text for what the command would have made (a footnote, a comment). They
 * are told, and the text is kept in the page's notice, to insert or copy.
 */
function keepKeysAfterCommandNotRun(dom: EventTarget | undefined, rest: readonly HeldKey[]): void {
  if (!(dom instanceof Element)) return;
  islandTrace(`held-command-not-run kept=${heldCharacters(rest.filter((key) => key.kind !== "command"))}`);
  const labels = heldNoticeLabels();
  keepIslandKeys(dom, windowIdAround(dom) ?? "", rest, false, null, labels.notRun ?? builtInNoticeLabels().notRun);
}

/** An arrow key held while the window opened, typed again: the caret one place
 * along (Left / Right) or a line up or down from where it is drawn (Up / Down). */
function moveCaretFor(view: EditorView, key: ArrowKey): void {
  try {
    const { state } = view;
    const head = state.selection.head;
    let target: number | null = null;
    if (key === "ArrowLeft" || key === "ArrowRight") {
      target = Math.max(0, Math.min(state.doc.content.size, head + (key === "ArrowLeft" ? -1 : 1)));
    } else {
      const box = view.coordsAtPos(head);
      const line = Math.max(1, box.bottom - box.top);
      const found = view.posAtCoords({ left: box.left, top: key === "ArrowUp" ? box.top - line / 2 : box.bottom + line / 2 });
      target = found ? found.pos : null;
    }
    if (target === null || target === head) return;
    const next = Selection.near(state.doc.resolve(target), key === "ArrowLeft" || key === "ArrowUp" ? -1 : 1);
    view.dispatch(state.tr.setSelection(next).scrollIntoView());
  } catch {
    // A caret that cannot move there stays where it is.
  }
}








export function viewTakesInputNow(view: EditorView): boolean {
  return !view.isDestroyed && !view.someProp("editable", (editable) => editable(view.state) === false);
}









export interface KeysAfterShellPress {
  /** The surface took input: a kept press puts the caret there now, when the keyboard is the frame's or the page's. */
  settle(): void;
  stop(): void;
}



export function shellPressCarriedOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsShellPressCarriedOff?: boolean }).__docsShellPressCarriedOff === true;
}
/** How long a press on a read-only surface waits for the view that takes its window's input. */
const SHELL_PRESS_CARRIED_MS = 120_000;






const carriedPresses = new Map<string, { readonly blockId: string; readonly offset: number; readonly at: number }>();

function blockPlaceAt(view: EditorView, pos: number): { blockId: string; offset: number } | null {
  const $pos = view.state.doc.resolve(pos);
  for (let depth = $pos.depth; depth > 0; depth -= 1) {
    const id = ($pos.node(depth).attrs as { block_id?: unknown }).block_id;
    if (typeof id === "string" && id) return { blockId: id, offset: pos - $pos.start(depth) };
  }
  return null;
}

function posOfBlockPlace(view: EditorView, place: { blockId: string; offset: number }): number | null {
  let found: number | null = null;
  view.state.doc.descendants((node, pos) => {
    if (found !== null) return false;
    if ((node.attrs as { block_id?: unknown }).block_id !== place.blockId) return true;
    found = Math.min(pos + 1 + place.offset, pos + node.nodeSize - 1);
    return false;
  });
  return found;
}

export function keysAfterShellPress(view: EditorView, editor: HeldKeysTarget): KeysAfterShellPress {
  const doc = view.dom.ownerDocument;
  let press: { x: number; y: number } | { blockId: string; offset: number } | null = null;
  // A press made in another view of this window (its preview), not yet taken:
  // asked when this view could take it (it may not be in its window yet when made).
  const pressCarried = (): boolean => {
    const windowId = shellPressCarriedOff() ? null : windowIdAround(view.dom);
    const carried = windowId ? carriedPresses.get(windowId) : undefined;
    if (!carried || Date.now() - carried.at >= SHELL_PRESS_CARRIED_MS) return false;
    press = { blockId: carried.blockId, offset: carried.offset };
    islandTrace(`shell-press-carried window=${windowId?.slice(-6)} block=${carried.blockId.slice(-6)} offset=${carried.offset}`);
    return true;
  };
  const notePress = (event: MouseEvent) => {
    if (event.button !== 0 || view.editable) return;
    press = { x: event.clientX, y: event.clientY };
    const windowId = windowIdAround(view.dom);
    if (!windowId || shellPressCarriedOff()) return;
    try {
      const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
      const place = hit ? blockPlaceAt(view, hit.pos) : null;
      if (place) carriedPresses.set(windowId, { ...place, at: Date.now() });
      else carriedPresses.delete(windowId);
    } catch {
      carriedPresses.delete(windowId);
    }
  };
  const keyboardAtPress = (): boolean => {
    if (view.isDestroyed || !view.editable || (!press && !pressCarried()) || !press) return false;
    const frame = view.dom.closest(".wm-window");
    if (frame && !frame.classList.contains("wm-window--focused")) return false;
    const active = doc.activeElement;
    if (active && active !== doc.body && active !== frame && !isHeldKeysCapture(active)) return false;
    const at = press;
    press = null;
    const windowId = windowIdAround(view.dom);
    if (windowId) carriedPresses.delete(windowId);
    try {
      const pos = "blockId" in at ? posOfBlockPlace(view, at) : view.posAtCoords({ left: at.x, top: at.y })?.pos ?? null;
      if (pos !== null) view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(pos))).setMeta("addToHistory", false));
    } catch {
      // no place there (or none can be read): the caret where it is
    }
    view.focus();
    return true;
  };
  const onKey = (event: KeyboardEvent) => {
    if (!view.editable || (!press && !pressCarried())) return;
    const frame = view.dom.closest(".wm-window");
    if (event.target !== doc.body && event.target !== frame) return;
    const key = openingKeyOf(event);
    if (key === null || key === "drop") return;
    if (!keyboardAtPress()) return;
    event.preventDefault();
    typeHeldKeys(editor, [key]);
  };
  view.dom.addEventListener("mousedown", notePress, true);
  doc.addEventListener("keydown", onKey, true);
  let stopped = false;
  return {
    settle: () => {
      if (!stopped) keyboardAtPress();
    },
    stop: () => {
      if (stopped) return;
      stopped = true;
      view.dom.removeEventListener("mousedown", notePress, true);
      doc.removeEventListener("keydown", onKey, true);
    },
  };
}
