/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { registerInputOutsideDocumentActions } from "@mrnote/core/web/lib/input-outside-document.ts";

export interface ImportHeldRun {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  text: string;
}
export interface ImportHeldAt {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
}

function sameCell(a: ImportHeldAt | undefined, b: ImportHeldAt): boolean {
  return a !== undefined && a.sheetId === b.sheetId && a.row === b.row && a.col === b.col;
}

/** Holds `key`, refused by the import at `at`, in `runs`. A character is added
 * to the cell's run (a new run when the typist moved since); a Backspace takes
 * back the last character held at that same cell. False: not a key that is
 * held (it is said as before). */
export function holdImportRefusedKey(runs: ImportHeldRun[], key: string, at: ImportHeldAt): boolean {
  const last = runs[runs.length - 1];
  if (key.length === 1) {
    if (last && sameCell(last, at)) last.text += key;
    else runs.push({ sheetId: at.sheetId, row: at.row, col: at.col, text: key });
    return true;
  }
  if (key === "Backspace" && last && sameCell(last, at) && last.text.length > 0) {
    last.text = last.text.slice(0, -1);
    if (last.text.length === 0) runs.pop();
    return true;
  }
  return false;
}








export function holdImportRefusedEntry(runs: ImportHeldRun[], at: ImportHeldAt, value: string): boolean {
  if (value === "") return false;
  const last = runs[runs.length - 1];
  if (last && sameCell(last, at)) last.text = value;
  else runs.push({ sheetId: at.sheetId, row: at.row, col: at.col, text: value });
  return true;
}

export interface HeldCellEntry {
  readonly row: number;
  readonly col: number;
  readonly text: string;
  readonly end: { readonly key: "Enter" | "Tab"; readonly shift: boolean } | null;
}
export type HeldGridKey =
  | { readonly kind: "text"; readonly text: string; readonly context?: unknown }
  | { readonly kind: "backspace"; readonly context?: unknown }
  | { readonly kind: "enter" | "tab"; readonly shift?: boolean; readonly context?: unknown }
  | { readonly kind: string; readonly context?: unknown };
export interface HeldGridPlace {
  readonly sheetId: string | null;
  readonly row: number;
  readonly col: number;
  readonly editing: boolean;
}












export function heldKeysAsCellEntries(keys: readonly HeldGridKey[], now: HeldGridPlace): HeldCellEntry[] | null {
  if (now.sheetId === null || now.editing) return null;
  const entries: HeldCellEntry[] = [];
  let row = now.row;
  let col = now.col;
  let text = "";
  for (const key of keys) {
    // A key pressed before the grid said where its keys go (its window open,
    // the grid not yet taking input) has no place of its own: it is the
    // active cell's, where the grid opened. One that has a place must be it.
    const at = key.context as HeldGridPlace | undefined;
    if (at && (at.sheetId !== now.sheetId || at.row !== now.row || at.col !== now.col || at.editing)) return null;
    if (key.kind === "text" && "text" in key && typeof key.text === "string") text += key.text;
    else if (key.kind === "backspace") text = Array.from(text).slice(0, -1).join("");
    else if (key.kind === "enter" || key.kind === "tab") {
      const shift = "shift" in key && key.shift === true;
      const end = { key: key.kind === "enter" ? "Enter" as const : "Tab" as const, shift };
      entries.push({ row, col, text, end });
      text = "";
      if (end.key === "Enter") row = Math.max(0, row + (shift ? -1 : 1));
      else col = Math.max(0, col + (shift ? -1 : 1));
    } else return null;
  }
  if (text) entries.push({ row, col, text, end: null });
  return entries;
}

/** How held run `run` is put back once the workbook is whole: "enter" when the
 * typist went on from it (a later run, or the active cell moved), "reopen"
 * when it is the last one and its cell is still the active one -- the entry
 * open as it was left, committed by Enter as typing would be. */
export function importHeldRunPlacement(
  run: ImportHeldRun,
  isLast: boolean,
  active: ImportHeldAt | null,
): "enter" | "reopen" {
  return isLast && active !== null && sameCell(active, run) ? "reopen" : "enter";
}
















export function importHeldRunNext(
  run: ImportHeldAt,
  isLast: boolean,
  shown: {
    activeSheetId: string | null;
    sheetExists: boolean;
    active: ImportHeldAt | null;
    tiled: boolean;
    rowRead: boolean;
    cell: string;
    editable: boolean;
  },
): "switch-sheet" | "read-rows" | "enter" | "restore" {
  if (shown.activeSheetId !== run.sheetId) return shown.sheetExists ? "switch-sheet" : "restore";
  if (shown.tiled && !shown.rowRead) return "read-rows";
  const placement = importHeldRunPlacement({ ...run, text: "" }, isLast, shown.active);
  return placement === "enter" && shown.cell === "" && shown.editable ? "enter" : "restore";
}









export interface ImportHeldPaste {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly text: string;
  readonly html: string;
   
  readonly rect?: HeldPasteRect;
}

/** The paste being run now, as the clipboard hook marks it while the paste
 * writes; `held` once the import's gate held it. */
export interface ImportPasteUnderway {
  readonly row: number;
  readonly col: number;
  readonly text: string;
  readonly html: string;
  /** The selection it was pasted on (a block is laid over a selection it
   * fits as Excel lays it), when it was more than the cell. */
  readonly rect?: HeldPasteRect;
  held: boolean;
}

/** The cells a paste was made on: rows r1..r2, columns c1..c2. */
export interface HeldPasteRect {
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
}

/** Holds the paste under way, refused by the import on sheet `sheetId`, once:
 * a paste that writes twice (cells, then their formats) is held the first
 * time and not again. False: nothing to hold (no paste under way, or one with
 * nothing in it), refused and said as before. */
export function holdImportRefusedPaste(
  pastes: ImportHeldPaste[],
  underway: ImportPasteUnderway | null,
  sheetId: string,
): boolean {
  if (!underway || (!underway.text && !underway.html)) return false;
  if (!underway.held) {
    pastes.push({ sheetId, row: underway.row, col: underway.col, text: underway.text, html: underway.html, ...(underway.rect ? { rect: underway.rect } : {}) });
    underway.held = true;
  }
  return true;
}

/** The held paste as this browser's copy of an entry (lib/spreadsheet/cell-draft-copy). */
export function importHeldPasteDraft(paste: ImportHeldPaste): { sheetId: string; row: number; col: number; text: string; base: string; paste: { html: string; rect?: HeldPasteRect } } {
  return { sheetId: paste.sheetId, row: paste.row, col: paste.col, text: paste.text, base: "", paste: { html: paste.html, ...(paste.rect ? { rect: paste.rect } : {}) } };
}








export function heldPasteSelection(paste: { row: number; col: number; rect?: HeldPasteRect }): {
  active: { row: number; col: number };
  anchor: { row: number; col: number } | null;
  shown: (selection: string) => boolean;
} {
  const rect = paste.rect && paste.rect.r1 <= paste.row && paste.row <= paste.rect.r2 && paste.rect.c1 <= paste.col && paste.col <= paste.rect.c2
    ? paste.rect
    : { r1: paste.row, c1: paste.col, r2: paste.row, c2: paste.col };
  const anchor = rect.r1 === rect.r2 && rect.c1 === rect.c2
    ? null
    : { row: paste.row === rect.r1 ? rect.r2 : rect.r1, col: paste.col === rect.c1 ? rect.c2 : rect.c1 };
  const wanted = `${paste.row}:${paste.col}:${rect.r1}:${rect.c1}:${rect.r2}:${rect.c2}`;
  return { active: { row: paste.row, col: paste.col }, anchor, shown: (selection) => selection === wanted };
}










export async function replayHeldPaste(steps: {
  settled: () => Promise<boolean>;
  select: () => void;
  shown: () => boolean;
  paste: () => void;
  changed: () => boolean;
  frame: () => Promise<void>;
  frames?: number;
}): Promise<"entered" | "aside"> {
  const frames = steps.frames ?? 60;
  if (!await steps.settled()) return "aside";
  steps.select();
  for (let count = 0; count < frames && !steps.shown(); count += 1) await steps.frame();
  if (!steps.shown()) return "aside";
  steps.paste();
  for (let count = 0; count < frames && !steps.changed(); count += 1) await steps.frame();
  return steps.changed() ? "entered" : "aside";
}



export function importHeldRunDraft(run: ImportHeldRun): { sheetId: string; row: number; col: number; text: string; base: string; held: "import" } {
  return { sheetId: run.sheetId, row: run.row, col: run.col, text: run.text, base: "", held: "import" };
}






export function saveStatusHoldingInput<S extends string>(status: S, outside: number): S | "unsaved" {
  return outside > 0 && status === "saved" ? "unsaved" : status;
}

/**
 * The status bar's words while input is held outside the document: a plain
 * Saved (nothing else to say) becomes `marker`, the count of what is held;
 * any other words -- not connected, a slow save, saving, a conflict, a failed
 * save -- stay, with the count beside them. Being offline matters as much as
 * the held input: neither takes the other's place. `marker` null: nothing held.
 */
export function statusLabelHoldingInput(label: string, plainSaved: boolean, marker: string | null): string {
  if (marker === null) return label;
  return plainSaved ? marker : `${label} · ${marker}`;
}






export function importHeldListing(
  runs: readonly ImportHeldRun[],
  pastes: readonly ImportHeldPaste[],
  cellName: (sheetId: string, row: number, col: number) => string,
): Array<{ cell: string; text: string; pasted: boolean }> {
  return [
    ...runs.map((run) => ({ cell: cellName(run.sheetId, run.row, run.col), text: run.text, pasted: false })),
    ...pastes.map((paste) => ({ cell: cellName(paste.sheetId, paste.row, paste.col), text: paste.text, pasted: true })),
  ];
}

/** The listing as text for the clipboard: a cell and what it was given per
 * entry, entries apart by a blank line (an entry may have lines of its own). */
export function importHeldListingText(listing: ReadonlyArray<{ cell: string; text: string }>): string {
  return listing.map((entry) => `${entry.cell}\n${entry.text}`).join("\n\n");
}










export function registerImportHeldCloseActions(
  windowId: string,
  held: {
    typing: () => readonly ImportHeldRun[];
    pastes: () => readonly ImportHeldPaste[];
    cellName: (sheetId: string, row: number, col: number) => string;
    /** The window's words for a message key. */
    say: (key: "spreadsheet.progressiveImport.workbookTypingHeld" | "spreadsheet.progressiveImport.pasteHeld") => string;
    keptOnDevice: () => boolean;
  },
): () => void {
  const textOf = (pasted: boolean) => importHeldListingText(
    importHeldListing(held.typing(), held.pastes(), held.cellName).filter((entry) => entry.pasted === pasted),
  );
  const release = [
    registerInputOutsideDocumentActions(windowId, "sheet-import-held-typing", {
      text: () => textOf(false),
      insertUnavailable: () => held.say("spreadsheet.progressiveImport.workbookTypingHeld"),
      keptOnDevice: held.keptOnDevice,
    }),
    registerInputOutsideDocumentActions(windowId, "sheet-import-held-pastes", {
      text: () => textOf(true),
      insertUnavailable: () => held.say("spreadsheet.progressiveImport.pasteHeld"),
      keptOnDevice: held.keptOnDevice,
    }),
  ];
  return () => { for (const off of release) off(); };
}
