/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface SpreadsheetCellDraftCopy {
  sheetId: string;
  row: number;
  col: number;
  /** What was typed, not committed. */
  text: string;
  /** The cell's entry when the typing began. */
  base: string;
  /** The entry did not pass the cell's data validation as the page closed:
   * it was not committed, only kept here. */
  invalid?: boolean;
  


  paste?: { html: string; rect?: { r1: number; c1: number; r2: number; c2: number } };
  


  held?: "import";
}

/** The reader the window reads its open entry as (never that entry's writer). */
export const CELL_DRAFT_COPY_READER: object = Object.freeze({});

export type SpreadsheetCellDraftOutcome =
  | { kind: "saved" }
  | { kind: "unread"; draft: SpreadsheetCellDraftCopy }
  | { kind: "restore"; draft: SpreadsheetCellDraftCopy }
  | { kind: "choose"; draft: SpreadsheetCellDraftCopy; current: string };

type Dict = Record<string, unknown>;
const isDict = (value: unknown): value is Dict =>
  typeof value === "object" && value !== null && !Array.isArray(value);

export function isSpreadsheetCellDraftCopy(value: unknown): value is SpreadsheetCellDraftCopy {
  return isDict(value) && typeof value.sheetId === "string" && typeof value.text === "string" &&
    typeof value.base === "string" && Number.isSafeInteger(value.row) && Number.isSafeInteger(value.col) &&
    (value.row as number) >= 0 && (value.col as number) >= 0 &&
    (value.paste === undefined || (isDict(value.paste) && typeof value.paste.html === "string"));
}

/** A cell's entry as typed: the window's model keeps it as `value`, a saved
 * body may carry `f` (with or without its "=") and `v`. */
export function cellEntryOf(cell: unknown): string {
  if (cell === null || cell === undefined) return "";
  if (typeof cell === "string" || typeof cell === "number" || typeof cell === "boolean") return String(cell);
  if (!isDict(cell)) return "";
  if (typeof cell.value === "string" || typeof cell.value === "number" || typeof cell.value === "boolean") return String(cell.value);
  if (typeof cell.f === "string" && cell.f) return cell.f.startsWith("=") ? cell.f : `=${cell.f}`;
  if (typeof cell.v === "string" || typeof cell.v === "number" || typeof cell.v === "boolean") return String(cell.v);
  return "";
}

/** The entry of a cell of a workbook body; null when there is no such sheet. */
export function cellEntryIn(content: unknown, sheetId: string, row: number, col: number): string | null {
  if (!isDict(content) || !Array.isArray(content.sheets)) return null;
  const sheet = content.sheets.find((candidate): candidate is Dict => isDict(candidate) && candidate.id === sheetId);
  if (!sheet) return null;
  const cells = isDict(sheet.cells) ? sheet.cells : null;
  return cellEntryOf(cells?.[`${row}:${col}`]);
}

/** An outcome that leaves the entry to be shown to the person: every one but
 * "saved". Only an entry the page holds as typed is forgotten unseen. */
export function cellDraftOwed(
  outcome: SpreadsheetCellDraftOutcome | null,
): outcome is Exclude<SpreadsheetCellDraftOutcome, { kind: "saved" }> {
  return outcome !== null && outcome.kind !== "saved";
}

export function cellDraftCopyOutcome(draft: SpreadsheetCellDraftCopy, content: unknown): SpreadsheetCellDraftOutcome {
  const current = cellEntryIn(content, draft.sheetId, draft.row, draft.col);
  if (current === null) return draft.paste ? { kind: "restore", draft } : { kind: "unread", draft };
  if (current === draft.text) return { kind: "saved" };
  // A paste is offered to be pasted again, over whatever the cells hold.
  if (draft.paste || current === draft.base) return { kind: "restore", draft };
  return { kind: "choose", draft, current };
}










export type CellDraftReopen = { kind: "reopen" } | { kind: "saved" } | { kind: "choose"; current: string; unread: boolean };

export function cellDraftReopenAt(
  draft: SpreadsheetCellDraftCopy,
  cell: { chosen: boolean; read: boolean; current: string },
): CellDraftReopen {
  if (cell.chosen) return { kind: "reopen" };
  if (!cell.read) return { kind: "choose", current: "", unread: true };
  if (cell.current === draft.text) return { kind: "saved" };
  if (cell.current === draft.base) return { kind: "reopen" };
  return { kind: "choose", current: cell.current, unread: false };
}








export function cellsPutBack(
  extra: unknown,
  opened: unknown,
  shown: unknown,
): string[] {
  if (!isDict(extra) || !isDict(opened) || !isDict(shown) || !Array.isArray(opened.sheets) || !Array.isArray(shown.sheets)) return [];
  const openedSheets = opened.sheets as unknown[];
  const shownSheets = shown.sheets as unknown[];
  const names = new Set<string>();
  const label = (sheet: Dict, key: string) => {
    const [row, col] = key.split(":").map(Number);
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col)) return null;
    const a1 = `${columnLabel(col as number)}${(row as number) + 1}`;
    return shownSheets.length > 1 && typeof sheet.name === "string" ? `${sheet.name}!${a1}` : a1;
  };
  const check = (sheetId: unknown, key: string, entry: string) => {
    if (!entry) return;
    const was = openedSheets.find((sheet): sheet is Dict => isDict(sheet) && sheet.id === sheetId);
    const now = shownSheets.find((sheet): sheet is Dict => isDict(sheet) && sheet.id === sheetId);
    if (!was || !now || !isDict(was.cells) || !isDict(now.cells)) return;
    if (cellEntryOf(was.cells[key]) === entry || cellEntryOf(now.cells[key]) !== entry) return;
    const name = label(now, key);
    if (name) names.add(name);
  };
  const edits = extra.cellEdits;
  if (isDict(edits) && isDict(edits.sheets)) {
    for (const [index, delta] of Object.entries(edits.sheets)) {
      const sheet = shownSheets[Number(index)];
      if (!isDict(delta) || !isDict(delta.cells) || !isDict(sheet)) continue;
      for (const [key, cell] of Object.entries(delta.cells)) check(sheet.id, key, cellEntryOf(cell));
    }
  }
  const draft = extra.cellDraft;
  if (isSpreadsheetCellDraftCopy(draft) && !draft.paste) check(draft.sheetId, `${draft.row}:${draft.col}`, draft.text);
  return [...names];
}

function columnLabel(col: number): string {
  let name = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

/**
 * Runs `task` after the current event, never inside it: a keystroke's handler
 * that notes the entry only schedules this. Tasks scheduled before it ran
 * join it (one per idle period, however fast the typing).
 */
const pendingTasks = new Set<() => void>();
let flushScheduled = false;
export function runOffKeyPath(task: () => void): void {
  pendingTasks.add(task);
  if (flushScheduled) return;
  flushScheduled = true;
  const run = () => {
    flushScheduled = false;
    const tasks = [...pendingTasks];
    pendingTasks.clear();
    for (const each of tasks) {
      try { each(); } catch { /* one task's failure is not the others' */ }
    }
  };
  const idle = typeof window !== "undefined"
    ? (window as Window & { requestIdleCallback?: (cb: () => void, options?: { timeout: number }) => number }).requestIdleCallback
    : undefined;
  if (typeof idle === "function") idle.call(window, run, { timeout: 500 });
  else setTimeout(run, 0);
}










export interface CellDraftOfferLike {
  slot: string;
  outcome: { draft: SpreadsheetCellDraftCopy };
}

function sameOfferedEntry(a: SpreadsheetCellDraftCopy, b: SpreadsheetCellDraftCopy): boolean {
  return a.sheetId === b.sheetId && a.row === b.row && a.col === b.col && a.text === b.text;
}

export function queueCellDraftOffer<T extends CellDraftOfferLike>(queue: readonly T[], offer: T): T[] {
  const at = queue.findIndex((queued) => (offer.slot !== "" && queued.slot === offer.slot) || sameOfferedEntry(queued.outcome.draft, offer.outcome.draft));
  if (at < 0) return [...queue, offer];
  const next = queue.slice();
  next[at] = { ...offer, slot: offer.slot || (queue[at]?.slot ?? "") };
  return next;
}

/** The queue without the offer of `draft`: answered, the next one shows. */
export function dismissCellDraftOffer<T extends CellDraftOfferLike>(queue: readonly T[], draft: SpreadsheetCellDraftCopy): T[] {
  const at = queue.findIndex((queued) => sameOfferedEntry(queued.outcome.draft, draft));
  return at < 0 ? queue.slice() : [...queue.slice(0, at), ...queue.slice(at + 1)];
}











export interface HeldEntryCopyStore {
  /** Writes a copy of `draft`; its slot, or null when it could not be written. */
  write: (draft: SpreadsheetCellDraftCopy) => Promise<string | null>;
  remove: (slot: string) => void | Promise<void>;
  delayMs?: number;
  onUnkept?: (drafts: SpreadsheetCellDraftCopy[]) => void;
  /** Keeps `drafts` at once, within the call (keepHeldEntriesNow): what has
   * no copy yet as the page is hidden or goes. Empty: nothing is owed. */
  keepNow?: (drafts: SpreadsheetCellDraftCopy[]) => void | boolean;
}
export interface HeldEntryCopies {
  /** The entry `id` is held as `draft` now. */
  hold: (id: string, draft: SpreadsheetCellDraftCopy) => void;
  /** The entry is no longer held here: in its cell (its copy goes), or, with
   * `keepCopy`, left to its copy to be offered on the next opening. */
  release: (id: string, keepCopy?: boolean) => void;
  /** Writes what is owed now; resolves to the held entries that have no copy
   * of what they hold. */
  flush: () => Promise<SpreadsheetCellDraftCopy[]>;
  /** The page is hidden or going: what has no copy yet is kept within this
   * call (the store's `keepNow`), and the copies are written without waiting
   * out the delay. The last keys before a tab is closed are not lost to it. */
  flushNow: () => void;
  /** How many entries are held. */
  size: () => number;
  /**
   * Whether every held entry has a copy on this device that the page's next
   * opening gets back, asked now (the window's close prompt asks it, twice).
   * What has no written copy yet is kept within this call (the store's
   * `keepNow`, a record that opens again as copies; its answer false: not
   * kept) and the copies are written as `flushNow` does. The answer is what
   * is known now: a copy still being written counts once it is, so the
   * second ask sees what the first one started.
   */
  keptOnDevice: () => boolean;
}

export function createHeldEntryCopies(store: HeldEntryCopyStore): HeldEntryCopies {
  const wanted = new Map<string, SpreadsheetCellDraftCopy>();
  const kept = new Map<string, { slot: string; mark: string }>();
  const keeping = new Set<string>();
  const told = new Set<string>();
  let timer: ReturnType<typeof setTimeout> | null = null;
  let running: Promise<void> | null = null;
  let again = false;
  let keptNow = false;
  const markOf = (draft: SpreadsheetCellDraftCopy) => JSON.stringify([draft.sheetId, draft.row, draft.col, draft.text, draft.paste?.html ?? null]);
  const remove = (slot: string) => {
    try { void Promise.resolve(store.remove(slot)).catch(() => {}); } catch { /* the copy stays, offered on the next opening */ }
  };
  const unkept = () => Array.from(wanted).filter(([id, draft]) => kept.get(id)?.mark !== markOf(draft));
  // What was kept at once is kept in step: gone once every entry has its copy.
  const settleNow = () => {
    if (!keptNow) return;
    const owed = unkept().map(([, draft]) => ({ ...draft }));
    try { store.keepNow?.(owed); } catch { /* the copies' own writes go on */ }
    if (owed.length === 0) keptNow = false;
  };
  const pass = async () => {
    for (const [id, held] of Array.from(wanted)) {
      const draft = wanted.get(id) ?? held;
      const mark = markOf(draft);
      const had = kept.get(id);
      if (!wanted.has(id) || had?.mark === mark) continue;
      let slot: string | null = null;
      try { slot = await store.write({ ...draft }); } catch { slot = null; }
      if (!slot) continue;
      if (!wanted.has(id)) {
        // Released while its copy was being written.
        if (keeping.delete(id)) { if (had) remove(had.slot); } else remove(slot);
        continue;
      }
      kept.set(id, { slot, mark });
      if (had) remove(had.slot);
      if (markOf(wanted.get(id) ?? draft) !== mark) again = true;
    }
    settleNow();
    const failed = unkept().filter(([id]) => !told.has(id));
    if (failed.length && !again) {
      for (const [id] of failed) told.add(id);
      try { store.onUnkept?.(failed.map(([, draft]) => ({ ...draft }))); } catch { /* said or not, the entry stays held */ }
    }
  };
  const run = (): Promise<void> => {
    if (timer !== null) { clearTimeout(timer); timer = null; }
    if (running) { again = true; return running; }
    running = (async () => {
      do { again = false; await pass(); } while (again);
    })().finally(() => { running = null; });
    return running;
  };
  return {
    hold(id, draft) {
      const before = wanted.get(id);
      wanted.set(id, draft);
      if (before && markOf(before) === markOf(draft)) return;
      if (running) again = true;
      else if (timer === null) timer = setTimeout(() => { timer = null; void run(); }, store.delayMs ?? 600);
    },
    release(id, keepCopy = false) {
      const had = kept.get(id);
      const held = wanted.delete(id);
      kept.delete(id);
      told.delete(id);
      if (keepCopy) { if (held) keeping.add(id); return; }
      keeping.delete(id);
      if (had) remove(had.slot);
      settleNow();
    },
    flushNow() {
      if (unkept().length > 0) {
        keptNow = true;
        settleNow();
      }
      void run();
    },
    keptOnDevice() {
      const owed = unkept();
      if (owed.length === 0) return true;
      let kept = false;
      try {
        kept = store.keepNow ? store.keepNow(owed.map(([, draft]) => ({ ...draft }))) === true : false;
      } catch {
        kept = false;
      }
      if (kept) keptNow = true;
      void run();
      return kept;
    },
    async flush() {
      await run();
      return unkept().map(([, draft]) => ({ ...draft }));
    },
    size: () => wanted.size,
  };
}










export const HELD_ENTRIES_KEPT_PREFIX = "mrai-sheet-held-entries-v1:";
export const HELD_ENTRIES_KEPT_MAX_CHARS = 256_000;
type KeptStorage = Pick<Storage, "getItem" | "setItem" | "removeItem" | "key" | "length">;

export function keepHeldEntriesNow(storage: KeptStorage | null, name: string, drafts: readonly SpreadsheetCellDraftCopy[]): boolean {
  if (!storage) return drafts.length === 0;
  try {
    if (drafts.length === 0) {
      storage.removeItem(name);
      return true;
    }
    let text = JSON.stringify({ savedAt: Date.now(), drafts });
    if (text.length > HELD_ENTRIES_KEPT_MAX_CHARS) {
      text = JSON.stringify({ savedAt: Date.now(), drafts: drafts.map((draft) => (draft.paste ? { ...draft, paste: { html: "" } } : draft)) });
    }
    if (text.length > HELD_ENTRIES_KEPT_MAX_CHARS) return false;
    storage.setItem(name, text);
    return true;
  } catch {
    return false;
  }
}

/** The records kept under `prefix` (an account's, for a page; every tab's),
 * each with the name to forget it by once its entries have copies. */
export function readHeldEntriesKept(storage: KeptStorage | null, prefix: string): Array<{ name: string; drafts: SpreadsheetCellDraftCopy[] }> {
  if (!storage) return [];
  const found: Array<{ name: string; drafts: SpreadsheetCellDraftCopy[] }> = [];
  try {
    const names: string[] = [];
    for (let index = 0; index < storage.length; index += 1) {
      const name = storage.key(index);
      if (name?.startsWith(prefix)) names.push(name);
    }
    for (const name of names) {
      let record: unknown = null;
      try { record = JSON.parse(storage.getItem(name) ?? "null"); } catch { record = null; }
      const drafts = isDict(record) && Array.isArray(record.drafts) ? record.drafts.filter(isSpreadsheetCellDraftCopy) : [];
      found.push({ name, drafts });
    }
  } catch {
    // no storage: nothing kept
  }
  return found;
}

/** Whether `copies` already hold the entry (the same text at the same cell). */
export function heldEntryHasCopy(draft: SpreadsheetCellDraftCopy, copies: readonly unknown[]): boolean {
  return copies.some((copy) => isSpreadsheetCellDraftCopy(copy) && sameOfferedEntry(copy, draft));
}
