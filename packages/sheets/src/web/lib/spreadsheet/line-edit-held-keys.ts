/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { keyTypesCharacter } from "@mrnote/core/web/lib/editor/held-keys.ts";
import { mapCellThroughLineEdit, type SheetLineEdit } from "@mrnote/core/web/lib/spreadsheet/structural.ts";










export type LineEditHeldEntry =
  | { kind: "text"; text: string }
  | { kind: "key"; key: "Enter" | "Tab" | "Backspace" | "Delete" | "Escape"; shift: boolean }
  | { kind: "paste"; text: string; html: string }
   
  | { kind: "command"; command: "undo" | "redo" };

const HELD_KEYS = new Set(["Enter", "Tab", "Backspace", "Delete", "Escape"]);







export function lineEditHeldCommandOf(event: KeyboardEvent): LineEditHeldEntry | null {
  if (event.defaultPrevented || event.isComposing || event.altKey || !(event.metaKey || event.ctrlKey)) return null;
  // The letter typed, or where a layout types none (Cyrillic, Greek) the key's place.
  const letter = /^[a-z]$/i.test(event.key) ? event.key.toLowerCase() : event.code === "KeyZ" ? "z" : event.code === "KeyY" ? "y" : "";
  if (letter === "z") return { kind: "command", command: event.shiftKey ? "redo" : "undo" };
  if (letter === "y" && !event.shiftKey) return { kind: "command", command: "redo" };
  return null;
}

/** The entry held for a key pressed while a line edit runs unshown; null for
 * a key not held (another shortcut, an arrow, a composition's key: refused as before). */
export function lineEditHeldEntryOf(event: KeyboardEvent): LineEditHeldEntry | null {
  if (keyTypesCharacter(event)) return { kind: "text", text: event.key };
  const command = lineEditHeldCommandOf(event);
  if (command) return command;
  if (event.defaultPrevented || event.isComposing || event.metaKey || event.ctrlKey || event.altKey) return null;
  if (!HELD_KEYS.has(event.key)) return null;
  return { kind: "key", key: event.key as "Enter" | "Tab" | "Backspace" | "Delete" | "Escape", shift: event.shiftKey };
}

/** `held` with `entry` added: characters typed one after another are one text. */
export function holdLineEditEntry(held: readonly LineEditHeldEntry[], entry: LineEditHeldEntry): LineEditHeldEntry[] {
  const last = held[held.length - 1];
  if (entry.kind === "text" && last?.kind === "text") return [...held.slice(0, -1), { kind: "text", text: last.text + entry.text }];
  return [...held, entry];
}

/** What the cell shows of the held entries meanwhile. */
export function lineEditHeldPreview(held: readonly LineEditHeldEntry[]): string {
  return held
    .map((entry) => (entry.kind === "text" ? entry.text : entry.kind === "paste" ? entry.text.split(/\r?\n/)[0] ?? "" : entry.kind === "command" ? "" : entry.key === "Enter" ? "↵" : entry.key === "Tab" ? "⇥" : ""))
    .join("");
}

/** Whether held entries go in now: none while the edit runs unshown; a paste
 * or an Undo/Redo only once the edit is done (a shown edit refuses pastes, and
 * its step is not recorded until the server has it); the rest once it shows. */
export function lineEditHeldMayGo(held: readonly LineEditHeldEntry[], busy: boolean, shown: boolean): boolean {
  if (!held.length) return false;
  if (!busy) return true;
  return shown && !held.some((entry) => entry.kind === "paste" || entry.kind === "command");
}

/** Whether held entries include an Undo/Redo still to run (said in the status bar). */
export function lineEditHeldHasCommand(held: readonly LineEditHeldEntry[]): boolean {
  return held.some((entry) => entry.kind === "command");
}

/**
 * Enters `held` into the cell `target()` names at each step (the active cell
 * where the edit left it, then wherever an Enter or a Tab moved it), as the
 * keys would have: characters typed into its input, Enter and Tab pressed on
 * it, a paste given to it, an Undo/Redo run by `command`. `command` answers
 * whether the rest may follow at once: false when the command started a line
 * edit of its own (an Undo of the insert), and the rest then waits for it.
 */
export async function replayLineEditHeldEntries(
  held: readonly LineEditHeldEntry[],
  target: () => HTMLElement | null,
  settle: () => Promise<void>,
  command: (command: "undo" | "redo") => boolean = () => true,
): Promise<number> {
  let entered = 0;
  for (const entry of held) {
    if (entry.kind === "command") {
      const goOn = command(entry.command);
      entered += 1;
      await settle();
      if (!goOn) break;
      continue;
    }
    const el = target();
    if (!el) break;
    if (el.ownerDocument.activeElement !== el) el.focus({ preventScroll: true });
    const doc = el.ownerDocument;
    if (entry.kind === "text") {
      if (!doc.execCommand?.("insertText", false, entry.text) && (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement)) {
        const start = el.selectionStart ?? el.value.length;
        const end = el.selectionEnd ?? el.value.length;
        const next = el.value.slice(0, start) + entry.text + el.value.slice(end);
        const setter = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), "value")?.set;
        setter?.call(el, next);
        el.dispatchEvent(new Event("input", { bubbles: true }));
      }
    } else if (entry.kind === "key") {
      const press = new KeyboardEvent("keydown", { key: entry.key, shiftKey: entry.shift, bubbles: true, cancelable: true });
      const unhandled = el.dispatchEvent(press);
      if (unhandled && (entry.key === "Backspace" || entry.key === "Delete")) doc.execCommand?.(entry.key === "Backspace" ? "delete" : "forwardDelete");
    } else {
      const data = new DataTransfer();
      data.setData("text/plain", entry.text);
      if (entry.html) data.setData("text/html", entry.html);
      el.dispatchEvent(new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }));
    }
    entered += 1;
    await settle();
  }
  return entered;
}












export type LineEditEntryLanding =
  | { kind: "moved" | "in-place"; row: number; col: number }
  | { kind: "aside"; row: number; col: number; current: string };

export function lineEditEntryLanding(
  cell: { row: number; col: number },
  shown: SheetLineEdit,
  /** The entry of a cell of the sheet as it is without the edit. */
  entryAt: (row: number, col: number) => string,
  /** A cell typed meanwhile goes back to `key`. */
  takenBack: (key: string) => boolean,
): LineEditEntryLanding {
  const back = mapCellThroughLineEdit(cell, { ...shown, op: shown.op === "insert" ? "delete" : "insert" });
  if (back) return { kind: "moved", row: back.row, col: back.col };
  const current = takenBack(`${cell.row}:${cell.col}`) ? null : entryAt(cell.row, cell.col);
  if (current === "") return { kind: "in-place", row: cell.row, col: cell.col };
  return { kind: "aside", row: cell.row, col: cell.col, current: current ?? "" };
}

/**
 * Cells typed (committed, not yet saved) into lines a refused edit had
 * inserted (`gone`, keyed as typed): each whose address is empty without the
 * edit, and that no other typed cell goes back to, goes there (into `back`);
 * the rest stay in `gone`, set aside to be offered, never over a value.
 */
export function placeGoneLineEditCells<C>(
  gone: Map<string, C | undefined>,
  back: Map<string, C | undefined>,
  entryAt: (key: string) => string,
): void {
  for (const [key, cell] of [...gone]) {
    if (cell === undefined || back.has(key) || entryAt(key) !== "") continue;
    back.set(key, cell);
    gone.delete(key);
  }
}
