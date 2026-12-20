/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * AutoRecover: the copy of a page's unsaved edits this browser keeps until
 * the server has them, so closing the tab or the browser, a crash, an
 * expired session or a lost permission never loses them (Office's
 * AutoRecover / Document Recovery). The editor notes every change; the copy
 * is written a moment later (coalesced), and again when the tab is hidden.
 *
 * - One "current" copy per page and account, plus "set-aside" copies: edits
 *   the window could no longer save (permission lost, discarded for the
 *   remote version, the server version kept at recovery). They are only
 *   ever offered to the person; nothing here is applied by itself.
 * - Records are partitioned by the login principal cookie (an HMAC of the
 *   user id) and sealed with AES-GCM under that account's non-extractable
 *   key kept in the same store; the additional data binds principal, page
 *   and slot. Another account on this browser lists nothing of them.
 * - Unlike the saved-page cache, an expired session does not clear the
 *   store: surviving it is the point. Sign-out (lib/api `logout`) does.
 * - Bounded by age and size only: a current copy lives MAX_CURRENT_AGE_MS,
 *   a set-aside one MAX_ASIDE_AGE_MS, MAX_RECORD_BYTES each. No copy within
 *   its age is evicted to make room for another (a set-aside copy is words
 *   the person has not answered for yet); a write the browser's storage
 *   does not take is counted (event=store result=put-failed).
 *
 * Every operation is best-effort and never throws.
 */
import { assertNoStringifiedPageKey, assertPageKey } from "./page-key-guard";
import { rememberPageCost, rememberedPageCost } from "./remembered-page-costs";
import { readCookie } from "./cookie";
import { createBackgroundLane } from "./background-work";
import { inkTraceWork } from "./ink-input-trace";
import { notePageEdited } from "./unsaved-work-hold";
import { isDoNotTrackEnabled, sendErrorBeacon } from "./errors/report-beacon";
import { closingEditsFrom, type ClosingEditsRead, type ClosingEditsSource } from "./autorecover-closing-edits";

const PRINCIPAL_COOKIE = "mrnote_page_cache_principal";
const PRINCIPAL = /^[0-9a-f]{64}$/u;
const DB_NAME = "mrai-autorecover-v1";
const DB_VERSION = 1;
const RECORDS = "records";
/** Slots of pictures waiting for their upload (`keepAutoRecoverPendingPicture`). */
const PENDING_PICTURE_SLOT_PREFIX = "picture:";
const KEYS = "keys";
const MAX_CURRENT_AGE_MS = 7 * 24 * 60 * 60 * 1_000;
const MAX_ASIDE_AGE_MS = 30 * 24 * 60 * 60 * 1_000;
const MAX_RECORD_BYTES = 48 * 1024 * 1024;
/** How long after a change its copy is written (later changes join it). */
export const AUTORECOVER_WRITE_DELAY_MS = 600;







const AUTORECOVER_PAUSE_PER_COST = 12;
const AUTORECOVER_LONGEST_PAUSE_MS = 30_000;
/** Pauses that short never came for this long: the shortest pause will do. */
const AUTORECOVER_OVERDUE_MS = 5 * 60 * 1000;
/** The longest a copy waits for the page's own save on its way (noteAutoRecoverChange). */
export const AUTORECOVER_SAVE_WAIT_MS = 30_000;










export const AUTORECOVER_UNDELIVERED_INTERVAL_MS = 1_000;
const AUTORECOVER_UNDELIVERED_COST_SHARE = 10;
















export const AUTORECOVER_START_WITHIN_MS = 3_000;
export const AUTORECOVER_START_WITHIN_COSTLY_MS = 10_000;

function startWithinOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAutoRecoverStartWithinOff?: boolean }).__docsAutoRecoverStartWithinOff === true;
}

/** How long after its last change `pageId`'s copy starts being written at the latest. */
export function autoRecoverStartsWithin(pageId: string): number {
  const cost = copyReadCosts.get(pageId) ?? 0;
  return cost < 1_000 ? AUTORECOVER_START_WITHIN_MS : Math.min(AUTORECOVER_START_WITHIN_COSTLY_MS, 3 * cost);
}

export type AutoRecoverReason =
  | "unsaved"
  | "permission-lost"
  | "signed-out"
  | "discarded-for-remote"
  | "kept-server-version"
  | "not-applied";

/** In a Docs copy's `extra`: the body its edits were made on (NoteEditor merges it against that). */
export const AUTORECOVER_BASE_KEY = "docsBaseBody";

export interface AutoRecoverPayload {
  /** The page body as the editor saves it. */
  content: Record<string, unknown>;
  title?: string;
  /** Editor-specific extra state (a tiled workbook's unsent cell edits). */
  extra?: Record<string, unknown>;
}

export interface AutoRecoverCopy {
  pageId: string;
  /** "current:<tab>" (a tab's live copy) or "aside:<time>-<n>". */
  slot: string;
  savedAt: number;
  /** The server version the edits were made on (0 when unknown). */
  baseContentVersion: number;
  reason: AutoRecoverReason;
  payload: AutoRecoverPayload;
  /** A tab's current copy written before that tab's last change: the tab
   * closed before the copy caught up (an Undo a moment before closing), so it
   * holds an earlier state than the tab ended with. */
  stale?: boolean;
  /** The blocks the tab's reader changed after this copy was written, kept
   * as the tab closed (AutoRecoverClosingEdits): the page's next opening
   * takes them by block id once it has dealt with the copy. */
  closingEdits?: AutoRecoverClosingEdits;
  /** No stored copy: the closing edits are all the tab left (`payload` holds
   * their blocks alone, never a page to merge whole). */
  editsOnly?: boolean;
}

/** A closing tab's last edits by block (lib/autorecover-closing-edits). */
export interface AutoRecoverClosingEdits extends ClosingEditsRead {
  readonly savedAt: number;
  /** The savedAt of the stored copy they were made after (null: none yet). */
  readonly against: number | null;
  readonly baseContentVersion: number;
}

export interface AutoRecoverEntry {
  payload: AutoRecoverPayload;
  baseContentVersion: number;
  reason?: AutoRecoverReason;
}

interface StoredRecord {
  id: string;
  principal: string;
  pageId: string;
  slot: string;
  savedAt: number;
  baseContentVersion: number;
  reason: AutoRecoverReason;
  /** What the record holds, sealed (compressed when `encoding` says so). */
  bytes: number;
  /** The copy's JSON before compression; absent when it was not compressed. */
  plainBytes?: number;
  /** "deflate-raw": the sealed bytes are the copy's JSON compressed. */
  encoding?: "deflate-raw";
  iv: ArrayBuffer;
  ciphertext: ArrayBuffer;
}

interface StoredKey {
  principal: string;
  key: CryptoKey;
}

let databasePromise: Promise<IDBDatabase | null> | null = null;
const keys = new Map<string, Promise<CryptoKey | null>>();
let clearGeneration = 0;
let asideCounter = 0;

/**
 * Each tab writes its own current copy ("current:<tab>"), and holds a Web
 * Lock named after the tab for as long as it is open: a copy whose tab still
 * holds its lock belongs to a window that is still working (its edits reach
 * the others through the server), so another tab never offers it as a
 * recovery. Without Web Locks every other tab's copy counts as left behind.
 */
const TAB_ID = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
const TAB_LOCK_PREFIX = "mrai-autorecover-tab:";
export const AUTORECOVER_CURRENT_SLOT = `current:${TAB_ID}`;
let tabLockHeld = false;

/** This tab's id (its AutoRecover slot's and its room presence's). */
export function autoRecoverTabId(): string {
  return TAB_ID;
}

const CLOSED_TABS_KEY = "mrai-closed-tabs-v1";
const CLOSED_TAB_MEMORY_MS = 5 * 60_000;

/** Tabs of this device that closed in the last few minutes. */
export function recentlyClosedTabs(): Set<string> {
  if (typeof window === "undefined") return new Set();
  try {
    const parsed = JSON.parse(window.localStorage.getItem(CLOSED_TABS_KEY) ?? "{}") as Record<string, number>;
    const now = Date.now();
    return new Set(Object.entries(parsed).filter(([, at]) => typeof at === "number" && now - at < CLOSED_TAB_MEMORY_MS).map(([tab]) => tab));
  } catch {
    return new Set();
  }
}

function noteTabClosed(): void {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(CLOSED_TABS_KEY) ?? "{}") as Record<string, number>;
    const now = Date.now();
    const kept = Object.fromEntries(Object.entries(parsed).filter(([, at]) => typeof at === "number" && now - at < CLOSED_TAB_MEMORY_MS));
    kept[TAB_ID] = now;
    window.localStorage.setItem(CLOSED_TABS_KEY, JSON.stringify(kept));
  } catch {
    // no storage: a closed tab's presence is waited out
  }
}

export function isCurrentAutoRecoverSlot(slot: string): boolean {
  return slot === "current" || slot.startsWith("current:");
}

function holdTabLock(): void {
  if (tabLockHeld || typeof navigator === "undefined") return;
  const locks = (navigator as Navigator & { locks?: LockManager }).locks;
  if (!locks?.request) return;
  tabLockHeld = true;
  void locks.request(`${TAB_LOCK_PREFIX}${TAB_ID}`, () => new Promise<void>(() => {})).catch(() => {
    tabLockHeld = false;
  });
}

async function liveTabIds(): Promise<Set<string>> {
  const live = new Set<string>([TAB_ID]);
  try {
    const locks = (navigator as Navigator & { locks?: LockManager }).locks;
    const snapshot = await locks?.query?.();
    for (const lock of snapshot?.held ?? []) {
      if (lock.name?.startsWith(TAB_LOCK_PREFIX)) live.add(lock.name.slice(TAB_LOCK_PREFIX.length));
    }
  } catch {
    // no Web Locks: only this tab is known to be alive
  }
  return live;
}

export function autoRecoverPrincipal(): string | null {
  const value = readCookie(PRINCIPAL_COOKIE);
  return value && PRINCIPAL.test(value) ? value : null;
}

function recordId(principal: string, pageId: string, slot: string): string {
  return `${principal}:${pageId}:${slot}`;
}

/** Why the store last failed this tab, as a content-free token for the
 * put-failed outcome (DOMException names lower-cased to the few a full,
 * private or refusing store gives; the rest "other"). */
let lastStoreFailure: string | null = null;
const STORE_FAILURE_NAMES: Record<string, string> = {
  QuotaExceededError: "quota",
  InvalidStateError: "invalid-state",
  UnknownError: "unknown",
  NotFoundError: "not-found",
  DataCloneError: "data-clone",
  AbortError: "abort",
  TransactionInactiveError: "inactive",
  ReadOnlyError: "read-only",
  ConstraintError: "constraint",
  VersionError: "version",
  SecurityError: "security",
};
function storeFailure(prefix: string, error: unknown): string {
  const name = error && typeof error === "object" && typeof (error as { name?: unknown }).name === "string"
    ? (error as { name: string }).name : "";
  const why = name ? STORE_FAILURE_NAMES[name] ?? "other" : "none";
  return prefix ? `${prefix}-${why}` : why;
}

function openDatabase(): Promise<IDBDatabase | null> {
  if (databasePromise) return databasePromise;
  if (typeof indexedDB === "undefined") {
    lastStoreFailure = "no-indexeddb";
    return Promise.resolve(null);
  }
  const opening = new Promise<IDBDatabase | null>((resolve) => {
    try {
      const request = indexedDB.open(DB_NAME, DB_VERSION);
      request.onupgradeneeded = () => {
        const database = request.result;
        if (!database.objectStoreNames.contains(RECORDS)) {
          database.createObjectStore(RECORDS, { keyPath: "id" }).createIndex("principal", "principal");
        }
        if (!database.objectStoreNames.contains(KEYS)) database.createObjectStore(KEYS, { keyPath: "principal" });
      };
      request.onsuccess = () => {
        const database = request.result;
        try {
          database.onversionchange = () => {
            database.close();
            if (databasePromise === opening) databasePromise = null;
          };
        } catch {
          // still usable by this tab
        }
        resolve(database);
      };
      request.onerror = () => {
        lastStoreFailure = storeFailure("open", request.error);
        resolve(null);
      };
      request.onblocked = () => {
        lastStoreFailure = "open-blocked";
        resolve(null);
      };
    } catch (error) {
      lastStoreFailure = storeFailure("open", error);
      resolve(null);
    }
  });
  databasePromise = opening;
  void opening.then((database) => {
    if (!database && databasePromise === opening) databasePromise = null;
  });
  return opening;
}

function transact<T>(
  stores: string[],
  mode: IDBTransactionMode,
  run: (transaction: IDBTransaction, done: (value: T) => void) => void,
  fallback: T,
): Promise<T> {
  return openDatabase().then((database) => new Promise<T>((resolve) => {
    if (!database) {
      resolve(fallback);
      return;
    }
    let result = fallback;
    try {
      const transaction = database.transaction(stores, mode);
      transaction.oncomplete = () => resolve(result);
      transaction.onerror = () => {
        lastStoreFailure = storeFailure("", transaction.error);
        resolve(fallback);
      };
      transaction.onabort = () => {
        lastStoreFailure = storeFailure("abort", transaction.error);
        resolve(fallback);
      };
      run(transaction, (value) => { result = value; });
    } catch (error) {
      lastStoreFailure = storeFailure("throw", error);
      resolve(fallback);
    }
  }));
}

function principalKey(principal: string): Promise<CryptoKey | null> {
  const known = keys.get(principal);
  if (known) return known;
  const generation = clearGeneration;
  const pending = (async () => {
    const subtle = globalThis.crypto?.subtle;
    if (!subtle) return null;
    const candidate = (await subtle.generateKey({ name: "AES-GCM", length: 256 }, false, [
      "encrypt",
      "decrypt",
    ])) as CryptoKey;
    const key = await transact<CryptoKey | null>([KEYS], "readwrite", (transaction, done) => {
      const store = transaction.objectStore(KEYS);
      const request = store.get(principal);
      request.onsuccess = () => {
        const stored = request.result as StoredKey | undefined;
        if (stored?.key) {
          done(stored.key);
          return;
        }
        store.put({ principal, key: candidate } satisfies StoredKey);
        done(candidate);
      };
    }, null);
    return generation === clearGeneration ? key : null;
  })().catch(() => null);
  keys.set(principal, pending);
  void pending.then((key) => {
    if (!key && keys.get(principal) === pending) keys.delete(principal);
  });
  return pending;
}

function additionalData(principal: string, pageId: string, slot: string): Uint8Array<ArrayBuffer> {
  return new TextEncoder().encode(`mrai-autorecover:v1:${principal}:${pageId}:${slot}`);
}

async function seal(
  principal: string,
  pageId: string,
  slot: string,
  entry: AutoRecoverEntry,
  savedAt: number,
  keepBlocks?: (blocks: SealedBlocks) => void,
  /** Told the main-thread time the sealing took (its encoding, not the waits between slices). */
  onBusy?: (ms: number) => void,
): Promise<StoredRecord | null> {
  const key = await principalKey(principal);
  if (!key) return null;
  let blocks: SealedBlocks | null = null;
  const plain = await encodeAutoRecoverPayload(entry.payload, onBusy, (sealed) => { blocks = sealed; });
  // The editor's form of a page names every attribute of every node, most of
  
  // of its attributes null, sealed and written whole at every copy of an
  
  // off the page's own work.
  const packed = await compressedCopy(plain);
  if ((packed ?? plain).byteLength > MAX_RECORD_BYTES || plain.byteLength > MAX_PLAIN_RECORD_BYTES) return null;
  if (blocks) keepBlocks?.(blocks);
  const iv = globalThis.crypto.getRandomValues(new Uint8Array(12));
  const ciphertext = await globalThis.crypto.subtle.encrypt(
    { name: "AES-GCM", iv, additionalData: additionalData(principal, pageId, slot) },
    key,
    packed ?? plain,
  );
  return {
    id: recordId(principal, pageId, slot),
    principal,
    pageId,
    slot,
    savedAt,
    baseContentVersion: Number.isSafeInteger(entry.baseContentVersion) ? entry.baseContentVersion : 0,
    reason: entry.reason ?? "unsaved",
    bytes: (packed ?? plain).byteLength,
    ...(packed ? { plainBytes: plain.byteLength, encoding: "deflate-raw" as const } : {}),
    iv: iv.buffer,
    ciphertext,
  };
}

/** Copies from this size on are compressed (a small one is written as it is). */
const COMPRESS_FROM_BYTES = 256 * 1024;
/** A copy's JSON may come to this much when compressed (its record holds MAX_RECORD_BYTES). */
const MAX_PLAIN_RECORD_BYTES = 4 * MAX_RECORD_BYTES;





function autoRecoverCompressOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAutoRecoverCompressOff?: boolean }).__docsAutoRecoverCompressOff === true;
}

async function streamBytes(bytes: Uint8Array, through: { readonly writable: WritableStream<BufferSource>; readonly readable: ReadableStream<Uint8Array<ArrayBuffer>> }): Promise<Uint8Array<ArrayBuffer>> {
  const writer = through.writable.getWriter();
  const written = writer.write(bytes as Uint8Array<ArrayBuffer>).then(() => writer.close());
  const reader = through.readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.byteLength;
  }
  await written;
  const out = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out;
}

/** The copy's JSON compressed (deflate-raw), or null: small, switched off, no
 * CompressionStream here, or it failed -- then it is sealed as it is. */
async function compressedCopy(plain: Uint8Array): Promise<Uint8Array<ArrayBuffer> | null> {
  if (plain.byteLength < COMPRESS_FROM_BYTES || autoRecoverCompressOff() || typeof CompressionStream !== "function") return null;
  try {
    const packed = await streamBytes(plain, new CompressionStream("deflate-raw"));
    return packed.byteLength < plain.byteLength ? packed : null;
  } catch {
    return null;
  }
}

async function open(record: StoredRecord): Promise<AutoRecoverCopy | null> {
  try {
    const key = await principalKey(record.principal);
    if (!key) return null;
    const sealed = await globalThis.crypto.subtle.decrypt(
      { name: "AES-GCM", iv: new Uint8Array(record.iv), additionalData: additionalData(record.principal, record.pageId, record.slot) },
      key,
      record.ciphertext,
    );
    // A compressed copy is opened whole or not at all: a browser without
    // DecompressionStream, or bytes that do not inflate, open nothing.
    let plain: ArrayBuffer | Uint8Array = sealed;
    if (record.encoding === "deflate-raw") {
      if (typeof DecompressionStream !== "function") return null;
      plain = await streamBytes(new Uint8Array(sealed), new DecompressionStream("deflate-raw"));
      if (typeof record.plainBytes === "number" && plain.byteLength !== record.plainBytes) return null;
    } else if (record.encoding !== undefined) return null;
    const payload = expandAutoRecoverPayload(JSON.parse(new TextDecoder().decode(plain)) as AutoRecoverPayload, true);
    if (!payload || typeof payload !== "object" || !payload.content || typeof payload.content !== "object") return null;
    return {
      pageId: record.pageId,
      slot: record.slot,
      savedAt: record.savedAt,
      baseContentVersion: record.baseContentVersion,
      reason: record.reason,
      payload,
    };
  } catch {
    return null;
  }
}

function expired(record: StoredRecord, now: number): boolean {
  const age = now - record.savedAt;
  return age < -5 * 60_000 || age > (isCurrentAutoRecoverSlot(record.slot) ? MAX_CURRENT_AGE_MS : MAX_ASIDE_AGE_MS);
}

/** A write the store did not take, counted once a tab (every copy after it fails the same way). */
let putFailureNoted = false;

/** How full the origin's storage reads (navigator.storage.estimate), in bands. */
async function storageUsageBand(): Promise<string> {
  try {
    const estimate = await navigator.storage?.estimate?.();
    const usage = estimate?.usage, quota = estimate?.quota;
    if (typeof usage !== "number" || typeof quota !== "number" || !(quota > 0)) return "unknown";
    const share = usage / quota;
    return share >= 0.99 ? "ge99" : share >= 0.9 ? "90-99" : share >= 0.5 ? "50-90" : "lt50";
  } catch {
    return "unknown";
  }
}

async function put(record: StoredRecord): Promise<boolean> {
  lastStoreFailure = null;
  const stored = await transact<boolean>([RECORDS], "readwrite", (transaction, done) => {
    const store = transaction.objectStore(RECORDS);
    store.put(record);
    done(true);
    // Room is made of what has expired, and of nothing else. Past forty
    // records an account's oldest set-aside copy used to go for the newest:
    // a copy offered and not yet answered, deleted with no proof its words
    // were anywhere else and nobody having chosen to. Compressed, a copy is
    // a fraction of a megabyte; a store that is full refuses the write, and
    // that is counted below.
    const all = store.index("principal").getAll(record.principal);
    all.onsuccess = () => {
      const now = Date.now();
      for (const entry of all.result as StoredRecord[]) {
        if (entry.id !== record.id && expired(entry, now)) store.delete(entry.id);
      }
    };
  }, false);
  if (!stored && !putFailureNoted) {
    putFailureNoted = true;
    // Why, as the store said it (no content, no identity): a full store, a
    // private window's, a store refused... The bare message (no reason) left
    
    // `window.__docsAutoRecoverPutWhyOff = true`: the bare message, as before.
    const bare = typeof window !== "undefined" &&
      (window as Window & { __docsAutoRecoverPutWhyOff?: boolean }).__docsAutoRecoverPutWhyOff === true;
    noteAutoRecoverOutcome(bare ? "event=store result=put-failed"
      : `event=store result=put-failed why=${lastStoreFailure ?? "none"} usage=${await storageUsageBand()}`);
  }
  return stored;
}

// ── the current copy, written a moment after each change ───────────────────

interface PendingWrite {
  principal: string;
  build: () => AutoRecoverEntry | null;
  timer: ReturnType<typeof setTimeout> | null;
  /** Bumped by every note and cancel: a write started before is superseded. */
  generation: number;
  /** When the oldest change this write carries was made. */
  since: number;
}
/** How long reading each page's copy off the page last took, ms. */
const copyReadCosts = new Map<string, number>();
/** A copy that took at least this long to read from the page waits for the
 * page's own save (an editor's `deferWhile`): a 6.4 MB handwritten note's copy,
 * three bodies serialized and sealed, was 0.4 s of the editor's thread at every
 * pause of the pen, for a copy the save then cleared a moment later. */
export const AUTORECOVER_COSTLY_COPY_MS = 30;
/** How long the page's last copy took to read (0 before its first, in this
 * visit or an earlier one in this browser). */
export function autoRecoverCopyCost(pageId: string): number {
  const measured = copyReadCosts.get(pageId);
  if (measured !== undefined) return measured;
  return rememberedPageCost("recover-copy", pageId);
}

const pendingWrites = new Map<string, PendingWrite>();
const writeGenerations = new Map<string, number>();
const inFlightWrites = new Set<Promise<unknown>>();
let lifecycleInstalled = false;

/** When each page last changed in this tab (cleared once the server holds it). */
const lastChanges = new Map<string, { principal: string; at: number }>();









const unwritten = new Map<string, { principal: string; build: () => AutoRecoverEntry | null; generation: number }>();
/** The change each page's closing copy was last written for (one read of a 2 MB page per closing, not two). */
const closingWritten = new Map<string, number>();
/** The tab said it was going (beforeunload, pagehide); a change after that says it stayed. */
let tabGoing = false;
/** When each page's copy was last read for writing (undelivered edits' pacing). */
const lastWriteAt = new Map<string, number>();
/** Each page's last stored copy as its blocks' hashes (SealedBlocks), kept so
 * a closing copy too large for local storage can be written as the blocks
 * that differ from it, at any size of page. */
const sealedBlocks = new Map<string, SealedBlocks & { principal: string; savedAt: number }>();
/** The generation each page's writes were last cancelled at (a save that
 * confirmed them, the tab holding nothing, sign-out): a write started before
 * is dropped. A newer change only is no cancel: its copy is still stored. */
const cancelledThrough = new Map<string, number>();
/** The newest generation whose copy was handed to IndexedDB, by page. */
const lastPutGeneration = new Map<string, number>();

function cancelWrites(pageId: string): void {
  cancelledThrough.set(pageId, nextGeneration(pageId));
}







export function autoRecoverClosingFixOff(): boolean {
  try {
    return typeof window !== "undefined" &&
      (window as Window & { __docsAutoRecoverClosingFromUnsavedOff?: boolean }).__docsAutoRecoverClosingFromUnsavedOff === true;
  } catch {
    return false;
  }
}

/** Each page's editor that can say which blocks its reader changed since
 * the page's last stored copy (noteAutoRecoverClosingEditsSource). */
const closingEditsSources = new Map<string, ClosingEditsSource>();







export function autoRecoverClosingEditsOff(): boolean {
  try {
    return typeof window !== "undefined" &&
      (window as Window & { __docsAutoRecoverClosingEditsOff?: boolean }).__docsAutoRecoverClosingEditsOff === true;
  } catch {
    return false;
  }
}

/**
 * An editor of `pageId` that knows which blocks its reader's own changes
 * touched: a closing copy too large to keep whole is then those blocks and
 * no more (writeClosingEdits), whatever the page's size and whatever was
 * read into its view since the last stored copy. The Docs window registers
 * one; an editor that registers none closes as before. Returns its release.
 */
export function noteAutoRecoverClosingEditsSource(pageId: string, source: ClosingEditsSource): () => void {
  assertPageKey(pageId, "autorecover-store noteAutoRecoverClosingEditsSource");
  closingEditsSources.set(pageId, source);
  return () => {
    if (closingEditsSources.get(pageId) === source) closingEditsSources.delete(pageId);
  };
}

function closingEditsSource(pageId: string): ClosingEditsSource | null {
  return autoRecoverClosingEditsOff() || autoRecoverClosingFixOff() ? null : closingEditsSources.get(pageId) ?? null;
}

// ── outcome counts (no page, no person) ─────────────────────────────────────

/**
 * How closing and reopening went, counted by day on the server as outcome
 * reports (client_error_store.OUTCOME_REPORTS, ("docs", AUTORECOVER_OUTCOME)):
 * a closing copy written whole, as a delta, or not at all (and why); a
 * reopening that merged, offered or dropped a copy. Kept in local storage as
 * they happen (a closing tab cannot be relied on to send) and sent by the
 * next opening. `window.__autoRecoverReportOff = true`: nothing kept or sent.
 */
export const AUTORECOVER_OUTCOME = "AutoRecoverOutcome";
const OUTCOMES_KEY = "mrai-autorecover-outcomes-v1";
const OUTCOMES_MAX = 20;
const OUTCOME_TOKEN = /^[a-z0-9=_ -]{1,96}$/u;

function outcomesOff(): boolean {
  try {
    return (window as Window & { __autoRecoverReportOff?: boolean }).__autoRecoverReportOff === true || isDoNotTrackEnabled();
  } catch {
    return true;
  }
}

/** Keep an outcome (`event=... result=...`) for the next report. */
export function noteAutoRecoverOutcome(message: string): void {
  if (typeof window === "undefined" || !OUTCOME_TOKEN.test(message) || outcomesOff()) return;
  try {
    const parsed = JSON.parse(window.localStorage.getItem(OUTCOMES_KEY) ?? "[]") as unknown;
    const kept = Array.isArray(parsed) ? parsed.filter((entry): entry is string => typeof entry === "string") : [];
    if (kept.length >= OUTCOMES_MAX) return;
    kept.push(message);
    window.localStorage.setItem(OUTCOMES_KEY, JSON.stringify(kept));
  } catch {
    // no storage: not counted
  }
}

/** Send the outcomes kept so far (an opening, or a reopening's decision). */
export function reportAutoRecoverOutcomes(): number {
  if (typeof window === "undefined") return 0;
  let kept: string[] = [];
  try {
    const parsed = JSON.parse(window.localStorage.getItem(OUTCOMES_KEY) ?? "[]") as unknown;
    kept = Array.isArray(parsed) ? parsed.filter((entry): entry is string => typeof entry === "string" && OUTCOME_TOKEN.test(entry)) : [];
    window.localStorage.removeItem(OUTCOMES_KEY);
  } catch {
    return 0;
  }
  if (outcomesOff()) return 0;
  let sent = 0;
  for (const message of kept.slice(0, OUTCOMES_MAX)) {
    if (sendErrorBeacon({ name: AUTORECOVER_OUTCOME, message, digest: message.split(" ")[0]?.slice(0, 40) ?? "event",
      path: "/docs", source: "window", window_type: "docs" })) sent += 1;
  }
  return sent;
}

// ── a copy's bodies stored once: blocks an extra body shares with the page ──





export function autoRecoverSharedBlocksOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsAutoRecoverSharedBlocksOff?: boolean }).__docsAutoRecoverSharedBlocksOff === true;
}

/** The extra member holding the extra bodies stored as shared blocks: a
 * name an older reader does not know, so it never takes one of them for the
 * body it names (it finds that body missing, as with a copy written without). */
const SHARED_EXTRAS_KEY = "sharedBlockBodies";
interface SharedBody { rest: Record<string, unknown>; blocks: unknown[] }

/** Each extra body's blocks as JSON text, by its block list: the save on its
 * way and the base stay the same object through a whole outage, and are read
 * for text once, not at every copy. */
const blockTexts = new WeakMap<object, string[]>();

/** A stored copy's blocks as the closing delta names them: each body's
 * name (payloadBodies order) and the hash of each of its blocks' JSON. */
export interface SealedBlocks { keys: string[]; hashes: string[][]; chars: number }

/**
 * `JSON.stringify(payload)` encoded, in slices that give way to input, and
 * the hash of every block of every body as it was written (the closing
 * delta's base: {@link makeClosingDeltaFrom}). Each block is stringified
 * once for both; the save on its way and the base, the same objects through
 * an outage, are read for text once. `onBusy` is told the main-thread time.
 * (Copies written by e41ac8960da may hold an extra body as shared blocks:
 * {@link expandAutoRecoverPayload} still reads them; none is written so.)
 */
export async function encodeAutoRecoverPayload(
  payload: AutoRecoverPayload,
  onBusy?: (ms: number) => void,
  onBlocks?: (blocks: SealedBlocks) => void,
): Promise<Uint8Array<ArrayBuffer>> {
  const lane = createBackgroundLane({ label: "autorecover-seal" });
  let busy = 0;
  let sliceStart = performance.now();
  const maybeYield = async () => {
    if (!lane.shouldYield()) return;
    busy += performance.now() - sliceStart;
    await lane.turn();
    sliceStart = performance.now();
  };
  try {
    await lane.turn();
    sliceStart = performance.now();
    const keys: string[] = [];
    const hashes: string[][] = [];
    // The JSON in pieces (a block each), encoded in batches between slices.
    const out: string[] = [];
    // A body: its members in their order, its blocks as read (and hashed).
    const writeBody = async (name: string, body: unknown, cache: boolean) => {
      const blocks = bodyBlocks(body);
      keys.push(name);
      if (!blocks) {
        hashes.push([]);
        out.push(JSON.stringify(body) ?? "null");
        return;
      }
      let texts = cache ? blockTexts.get(blocks) : undefined;
      if (texts?.length !== blocks.length) {
        texts = [];
        for (let index = 0; index < blocks.length; index += 1) {
          texts.push(JSON.stringify(blocks[index]) ?? "null");
          if ((index & 31) === 31) await maybeYield();
        }
        if (cache) blockTexts.set(blocks, texts);
      }
      const own: string[] = [];
      for (let index = 0; index < texts.length; index += 1) {
        own.push(textHash(texts[index]!));
        if ((index & 63) === 63) await maybeYield();
      }
      hashes.push(own);
      out.push("{");
      let first = true;
      for (const [key, value] of Object.entries(body as Record<string, unknown>)) {
        if (value === undefined || typeof value === "function" || typeof value === "symbol") continue;
        out.push(`${first ? "" : ","}${JSON.stringify(key)}:`);
        first = false;
        if (key !== "content") {
          out.push(JSON.stringify(value) ?? "null");
          continue;
        }
        out.push("[");
        texts.forEach((text, index) => out.push(index ? `,${text}` : text));
        out.push("]");
      }
      out.push("}");
    };
    out.push("{");
    let firstMember = true;
    for (const [key, value] of Object.entries(payload)) {
      if (value === undefined || typeof value === "function" || typeof value === "symbol") continue;
      out.push(`${firstMember ? "" : ","}${JSON.stringify(key)}:`);
      firstMember = false;
      if (key === "content") await writeBody("content", value, false);
      else if (key === "extra" && value && typeof value === "object" && !Array.isArray(value)) {
        out.push("{");
        let firstExtra = true;
        for (const [name, body] of Object.entries(value as Record<string, unknown>)) {
          if (body === undefined || typeof body === "function" || typeof body === "symbol") continue;
          out.push(`${firstExtra ? "" : ","}${JSON.stringify(name)}:`);
          firstExtra = false;
          await writeBody(`extra:${name}`, body, true);
        }
        out.push("}");
      } else out.push(JSON.stringify(value) ?? "null");
    }
    out.push("}");
    const encoder = new TextEncoder();
    const chunks: Array<Uint8Array<ArrayBuffer>> = [];
    let total = 0;
    let chars = 0;
    let batch: string[] = [];
    let batchChars = 0;
    const flush = () => {
      if (!batch.length) return;
      const bytes = encoder.encode(batch.join(""));
      chunks.push(bytes);
      total += bytes.byteLength;
      batch = [];
      batchChars = 0;
    };
    for (const piece of out) {
      batch.push(piece);
      batchChars += piece.length;
      chars += piece.length;
      if (batchChars < 64 * 1024) continue;
      flush();
      await maybeYield();
    }
    flush();
    busy += performance.now() - sliceStart;
    onBusy?.(busy);
    onBlocks?.({ keys, hashes, chars });
    if (chunks.length === 1) return chunks[0]!;
    const joined = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      joined.set(chunk, offset);
      offset += chunk.byteLength;
    }
    return joined;
  } finally {
    lane.dispose();
  }
}

/**
 * A stored copy's payload with its shared extra bodies put back (each block
 * the page's block it names: a copy of it with `clone`, for an editor that
 * merges into what it is handed). A body whose block names no block of the
 * page is left out, as if the copy had been written without it: never a guess.
 */
export function expandAutoRecoverPayload(payload: AutoRecoverPayload, clone: boolean): AutoRecoverPayload {
  const shared = payload?.extra?.[SHARED_EXTRAS_KEY];
  if (!shared || typeof shared !== "object" || Array.isArray(shared)) return payload;
  const { [SHARED_EXTRAS_KEY]: _shared, ...extra } = payload.extra!;
  void _shared;
  const pageBlocks = bodyBlocks(payload.content) ?? [];
  for (const [name, body] of Object.entries(shared as Record<string, SharedBody>)) {
    if (!body || typeof body !== "object" || !Array.isArray(body.blocks)) continue;
    const blocks: unknown[] = [];
    let whole = true;
    for (const item of body.blocks) {
      if (typeof item !== "number") {
        blocks.push(item);
        continue;
      }
      if (!Number.isInteger(item) || item < 0 || item >= pageBlocks.length) {
        whole = false;
        break;
      }
      blocks.push(clone ? structuredClone(pageBlocks[item]) : pageBlocks[item]);
    }
    if (whole) extra[name] = { ...(body.rest && typeof body.rest === "object" ? body.rest : {}), content: blocks };
  }
  const out: AutoRecoverPayload = { ...payload, extra };
  if (!Object.keys(extra).length) delete out.extra;
  return out;
}

// ── closing deltas: the blocks that differ from the last stored copy ───────

/** One body of a closing delta: its blocks, each the index of an identical
 * block of the stored copy's bodies (flattened in `keys` order) or the block
 * itself; `check` the hash of the whole block list's JSON. */
type ClosingDeltaBody =
  | { rest: Record<string, unknown>; blocks: unknown[]; check: string }
  | { whole: unknown };
export interface ClosingDelta {
  /** The savedAt of the stored copy it was made against. */
  against: number;
  keys: string[];
  baseContentVersion: number;
  reason?: AutoRecoverReason;
  title?: string;
  bodies: Record<string, ClosingDeltaBody>;
}

/** A 53-bit hash of `text` and its length (cyrb53). */
function textHash(text: string): string {
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let index = 0; index < text.length; index += 1) {
    const code = text.charCodeAt(index);
    h1 = Math.imul(h1 ^ code, 2654435761);
    h2 = Math.imul(h2 ^ code, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return `${(4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36)}:${text.length}`;
}

function payloadBodies(payload: AutoRecoverPayload): Array<[string, unknown]> {
  const bodies: Array<[string, unknown]> = [["content", payload.content]];
  for (const [name, value] of Object.entries(payload.extra ?? {})) bodies.push([`extra:${name}`, value]);
  return bodies;
}

function bodyBlocks(body: unknown): unknown[] | null {
  if (!body || typeof body !== "object" || Array.isArray(body)) return null;
  const blocks = (body as { content?: unknown }).content;
  return Array.isArray(blocks) ? blocks : null;
}

/** The closing entry as the blocks that differ from the page's last stored
 * copy (null: no stored copy of this tab to make it against). */
export function makeClosingDelta(
  stored: { savedAt: number; payload: AutoRecoverPayload },
  entry: AutoRecoverEntry,
): ClosingDelta {
  const keys: string[] = [];
  const hashes: string[][] = [];
  for (const [key, body] of payloadBodies(stored.payload)) {
    keys.push(key);
    hashes.push((bodyBlocks(body) ?? []).map((block) => textHash(JSON.stringify(block) ?? "null")));
  }
  return makeClosingDeltaFrom({ savedAt: stored.savedAt, keys, hashes }, entry);
}

/** The closing entry as the blocks that differ from a stored copy known only
 * by its blocks' hashes (as sealed: encodeAutoRecoverPayload), whatever its
 * size. Rebuilt and checked block list by block list on reopening
 * ({@link applyClosingDelta}). */
export function makeClosingDeltaFrom(
  stored: { savedAt: number; keys: readonly string[]; hashes: readonly (readonly string[])[] },
  entry: AutoRecoverEntry,
): ClosingDelta {
  const pool = new Map<string, number>();
  const keys = [...stored.keys];
  let at = 0;
  for (const list of stored.hashes) {
    for (const hash of list) {
      if (!pool.has(hash)) pool.set(hash, at);
      at += 1;
    }
  }
  const bodies: Record<string, ClosingDeltaBody> = {};
  for (const [key, body] of payloadBodies(entry.payload)) {
    const blocks = bodyBlocks(body);
    if (!blocks) {
      bodies[key] = { whole: body };
      continue;
    }
    const { content: _blocks, ...rest } = body as Record<string, unknown>;
    void _blocks;
    const texts: string[] = [];
    const out = blocks.map((block) => {
      const text = JSON.stringify(block) ?? "null";
      texts.push(text);
      const ref = pool.get(textHash(text));
      return ref === undefined ? block : ref;
    });
    bodies[key] = { rest, blocks: out, check: textHash(`[${texts.join(",")}]`) };
  }
  return {
    against: stored.savedAt, keys, baseContentVersion: entry.baseContentVersion,
    ...(entry.reason ? { reason: entry.reason } : {}),
    ...(entry.payload.title !== undefined ? { title: entry.payload.title } : {}),
    bodies,
  };
}

/** The closing entry a delta stands for, rebuilt on the stored copy it was
 * made against; null when that copy is not the one (a later one replaced it)
 * or a block list does not hash as it did: never a guess. */
export function applyClosingDelta(
  stored: { savedAt: number; payload: AutoRecoverPayload },
  delta: ClosingDelta,
): AutoRecoverEntry | null {
  try {
    if (stored.savedAt !== delta.against || !Array.isArray(delta.keys) || !delta.bodies) return null;
    const source = new Map(payloadBodies(stored.payload));
    const flat: unknown[] = [];
    for (const key of delta.keys) flat.push(...(bodyBlocks(source.get(key)) ?? []));
    const used = new Set<number>();
    const payload: { content?: Record<string, unknown>; title?: string; extra?: Record<string, unknown> } = {};
    for (const [key, body] of Object.entries(delta.bodies)) {
      let value: unknown;
      if ("whole" in body) value = body.whole;
      else {
        const blocks: unknown[] = [];
        for (const item of body.blocks) {
          if (typeof item === "number") {
            if (!Number.isInteger(item) || item < 0 || item >= flat.length) return null;
            // A block of the stored copy taken twice is a block twice, not one object in two places.
            blocks.push(used.has(item) ? JSON.parse(JSON.stringify(flat[item])) as unknown : flat[item]);
            used.add(item);
          } else blocks.push(item);
        }
        if (textHash(JSON.stringify(blocks)) !== body.check) return null;
        value = { ...body.rest, content: blocks };
      }
      if (key === "content") {
        if (!value || typeof value !== "object") return null;
        payload.content = value as Record<string, unknown>;
      } else if (key.startsWith("extra:")) (payload.extra ??= {})[key.slice("extra:".length)] = value;
    }
    if (!payload.content) return null;
    if (delta.title !== undefined) payload.title = delta.title;
    return {
      payload: payload as AutoRecoverPayload,
      baseContentVersion: Number.isSafeInteger(delta.baseContentVersion) ? delta.baseContentVersion : 0,
      ...(delta.reason ? { reason: delta.reason } : {}),
    };
  } catch {
    return null;
  }
}
const STALE_MARKS_KEY = "mrai-autorecover-stale-v1";
const markKey = (principal: string, pageId: string, slot: string) => `${principal}|${pageId}|${slot}`;

function readStaleMarks(): Record<string, number> {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(STALE_MARKS_KEY) ?? "{}") as unknown;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, number> : {};
  } catch {
    return {};
  }
}

function writeStaleMarks(marks: Record<string, number>): void {
  try {
    if (Object.keys(marks).length) window.localStorage.setItem(STALE_MARKS_KEY, JSON.stringify(marks));
    else window.localStorage.removeItem(STALE_MARKS_KEY);
  } catch {
    // no storage: a copy is taken as written
  }
}

/**
 * The tab is going: say, synchronously, when each of its pages last changed.
 * Its copies are written asynchronously (sealed, then stored) and can stop
 * short of the last change -- an Undo a moment before closing left a copy
 * that still held the undone words, and the reopened view took them back
 * (a45c sac22/sac23). A copy saved before its mark is known to be behind.
 */
export function markAutoRecoverCopiesClosing(): void {
  tabGoing = true;
  if (typeof window === "undefined" || !lastChanges.size) return;
  const marks = readStaleMarks();
  for (const [pageId, change] of lastChanges) marks[markKey(change.principal, pageId, AUTORECOVER_CURRENT_SLOT)] = change.at;
  writeStaleMarks(marks);
  writeClosingCopies(true);
}

/**
 * The change each page's copy has not caught up with, written now while the
 * tab still can: the page as it is, synchronously, to local storage (a
 * closing copy, read back by the next opening). The edits a closing tab had
 * queued behind a save still on its way were otherwise only in this tab's
 * session storage, gone with it -- an Undo 100 ms before closing came back
 * undone (the save before it landed, the Undo's never left; a45c sac24).
 * Also as the tab is hidden (TRIAGE 44): a tab the system ends in the
 * background gets no pagehide, and the last keys before it was hidden --
 * the copy writes 600 ms after a change -- were in no copy. No stale mark
 * then: the tab may come back, and its later copies are newer than this one.
 */
function writeClosingCopies(closing = false): void {
  // Never in the way of the tab going: whatever throws here, the rest goes on.
  try {
    const off = autoRecoverClosingFixOff();
    const changes: Array<[string, { principal: string; build: () => AutoRecoverEntry | null; generation: number }]> = off
      ? [...pendingWrites].map(([pageId, pending]) => [pageId, { principal: pending.principal, build: pending.build, generation: -1 }])
      : [...unwritten];
    for (const [pageId, change] of changes) {
      try {
        if (!off && closingWritten.get(pageId) === change.generation) continue;
        let entry: AutoRecoverEntry | null = null;
        try {
          entry = change.build();
        } catch {
          entry = null;
        }
        if (!entry) {
          if (closing) noteAutoRecoverOutcome("event=closing result=missing why=no-page");
          continue;
        }
        if (!off) closingWritten.set(pageId, change.generation);
        const written = writeClosingCopy(change.principal, pageId, entry, !off, closing);
        // Counted by day in production (AutoRecoverOutcome): every closing,
        // and a hidden tab's copy that could not be written (missing, why).
        if (closing) noteAutoRecoverOutcome(`event=closing result=${written}`);
        else if (written.startsWith("missing")) noteAutoRecoverOutcome(`event=hidden result=${written}`);
      } catch {
        // this page's closing copy is not written; the others still are
      }
    }
  } catch {
    // no closing copies
  }
}

/** Write one closing copy: whole when local storage takes it, else as the
 * blocks that differ from the page's last stored copy -- never skipped in
 * silence (a page too large for a whole copy lost its last keys). */
function writeClosingCopy(principal: string, pageId: string, entry: AutoRecoverEntry, asDelta = true, closing = false): string {
  const key = closingKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
  const savedAt = Date.now();
  let why = "too-large";
  // The page's last copy far over what local storage takes: the whole page
  // is not written out (four times, its extras dropped one by one) to find
  // that out again as the tab goes; the delta is.
  // First what is small and sure: the blocks the reader changed since the
  // stored copy (writeClosingEdits). A whole copy written after them, when
  // the page is small enough for one, is the tab's last state and they go.
  const edits = asDelta ? writeClosingEdits(key, savedAt, principal, pageId, entry, closing) : null;
  // Without a whole copy: the edits when they were kept (or could not be);
  // with no block of the reader's changed, the delta when it is small enough
  // (the document's settings), and nothing typed left out when it is not;
  // with no editor that names its blocks, the delta as before.
  const besidesWhole = (): string => {
    if (edits === null) return writeClosingDelta(key, savedAt, principal, pageId, entry, why);
    if (edits !== "none") return edits;
    const delta = writeClosingDelta(key, savedAt, principal, pageId, entry, why);
    return delta.startsWith("missing") ? "edits-none" : delta;
  };
  const known = asDelta ? sealedBlocks.get(pageId) : undefined;
  if (known && known.principal === principal && known.chars > 2 * CLOSING_COPY_MAX_CHARS) return besidesWhole();
  try {
    let text = JSON.stringify({ savedAt, entry });
    // Too large with every body it carries: the page as it is and the one
    // base the editor merges against first (the extra bodies are bases).
    for (const keep of [2, 1, 0]) {
      if (text.length <= CLOSING_COPY_MAX_CHARS) break;
      const extra = entry.payload.extra;
      if (!extra) break;
      const kept = Object.fromEntries(Object.entries(extra).slice(0, keep));
      text = JSON.stringify({ savedAt, entry: { ...entry, payload: { ...entry.payload, extra: kept } } });
    }
    if (text.length <= CLOSING_COPY_MAX_CHARS) {
      // The tab's last state is this one: an earlier delta is behind it.
      const earlierDelta = closingDeltaKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
      const earlierEdits = closingEditsKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
      try {
        window.localStorage.setItem(key, text);
        window.localStorage.removeItem(earlierDelta);
        window.localStorage.removeItem(earlierEdits);
        return "full";
      } catch {
        // over quota: this page's own earlier closing copy is room for it
        // (not its earlier closing edits: should this not be written either,
        // they are still what the tab left)
        try {
          window.localStorage.removeItem(key);
          window.localStorage.removeItem(earlierDelta);
          window.localStorage.setItem(key, text);
          window.localStorage.removeItem(earlierEdits);
          return "full";
        } catch {
          why = "quota";
        }
      }
    }
  } catch {
    why = "unreadable";
  }
  if (!asDelta) return `missing why=${why}-no-base`;
  return besidesWhole();
}

















function writeClosingEdits(key: string, savedAt: number, principal: string, pageId: string, entry: AutoRecoverEntry,
  closing: boolean): string | null {
  const source = closingEditsSource(pageId);
  if (!source) return null;
  let answer: ClosingEditsRead | { readonly unsure: string } | null = null;
  try {
    answer = source.read(entry.payload.content);
  } catch {
    answer = null;
  }
  if (!answer) return null;
  if ("unsure" in answer) {
    if (closing) {
      const kind = String(answer.unsure).toLowerCase().replace(/[^a-z0-9_-]/gu, "").slice(0, 40) || "unnamed";
      noteAutoRecoverOutcome(`event=closing result=edits-unsure type=${kind}`);
    }
    return null;
  }
  const read: ClosingEditsRead = answer;
  if (!read.blocks.length && !read.removed.length) return "none";
  const stored = sealedBlocks.get(pageId);
  const record: AutoRecoverClosingEdits = {
    savedAt, against: stored && stored.principal === principal ? stored.savedAt : null,
    baseContentVersion: entry.baseContentVersion, blocks: read.blocks, removed: read.removed,
  };
  let text: string;
  try {
    text = JSON.stringify(record);
    if (text.length > CLOSING_COPY_MAX_CHARS) {
      // Without what each block was before: the blocks themselves come first
      // (a block that reads otherwise on reopening is then offered, not put in).
      text = JSON.stringify({ ...record, blocks: read.blocks.map((item) => ({ block: item.block, after: item.after })), removed: [] });
    }
  } catch {
    return "missing why=edits-unreadable";
  }
  if (text.length > CLOSING_COPY_MAX_CHARS) {
    const largest = read.blocks.reduce((most, item) => {
      try { return Math.max(most, JSON.stringify(item.block)?.length ?? 0); } catch { return most; }
    }, 0);
    return `missing why=${largest > CLOSING_COPY_MAX_CHARS ? "block-too-large" : "edits-too-large"}`;
  }
  const editsKey = closingEditsKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
  const deltaKey = closingDeltaKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
  try {
    window.localStorage.setItem(editsKey, text);
  } catch {
    // over quota: this page's own earlier closing copies are room for it
    // (each is behind these edits: they name every block changed since the
    // stored copy, the ones those copies held too)
    try {
      window.localStorage.removeItem(key);
      window.localStorage.removeItem(deltaKey);
      window.localStorage.removeItem(editsKey);
      window.localStorage.setItem(editsKey, text);
    } catch {
      return "missing why=quota";
    }
  }
  try {
    window.localStorage.removeItem(key);
    window.localStorage.removeItem(deltaKey);
  } catch {
    // left: the reader takes the later of them
  }
  return "edits";
}

function writeClosingDelta(key: string, savedAt: number, principal: string, pageId: string, entry: AutoRecoverEntry, why: string): string {
  const stored = sealedBlocks.get(pageId);
  if (!stored || stored.principal !== principal) return `missing why=${why}-no-base`;
  try {
    const delta = makeClosingDeltaFrom(stored, entry);
    const text = JSON.stringify({ savedAt, delta });
    if (text.length > CLOSING_COPY_MAX_CHARS) return `missing why=${why}-delta-large`;
    // Under the delta's own name (CLOSING_DELTA_PREFIX); the whole closing
    // copy written earlier is behind it, and is room for it.
    const deltaKey = closingDeltaKey(principal, pageId, AUTORECOVER_CURRENT_SLOT);
    try {
      window.localStorage.setItem(deltaKey, text);
      window.localStorage.removeItem(key);
    } catch {
      window.localStorage.removeItem(key);
      window.localStorage.removeItem(deltaKey);
      window.localStorage.setItem(deltaKey, text);
    }
    return "delta";
  } catch {
    return `missing why=${why}-delta-quota`;
  }
}

const HELD_MARKS_KEY = "mrai-autorecover-held-v1";

function readHeldMarks(): Record<string, number> {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(HELD_MARKS_KEY) ?? "{}") as unknown;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, number> : {};
  } catch {
    return {};
  }
}

function writeHeldMarks(marks: Record<string, number>): void {
  try {
    if (Object.keys(marks).length) window.localStorage.setItem(HELD_MARKS_KEY, JSON.stringify(marks));
    else window.localStorage.removeItem(HELD_MARKS_KEY);
  } catch {
    // no storage: the copy is read as ever
  }
}

/** Each page's editors open in this tab, each answering whether it holds
 * nothing the stored page lacks (markAutoRecoverClosingHeld). The page's copy
 * is the tab's, not one editor's. */
const closingEditors = new Map<string, Set<() => boolean>>();

/** An editor of `pageId` in this tab, answering (synchronously) whether it
 * holds nothing the stored page lacks. Returns its release. */
export function noteAutoRecoverClosingEditor(pageId: string, holdsNothing: () => boolean): () => void {
  assertPageKey(pageId, "autorecover-store noteAutoRecoverClosingEditor");
  let editors = closingEditors.get(pageId);
  if (!editors) {
    editors = new Set();
    closingEditors.set(pageId, editors);
  }
  editors.add(holdsNothing);
  return () => {
    const now = closingEditors.get(pageId);
    now?.delete(holdsNothing);
    if (now && now.size === 0) closingEditors.delete(pageId);
  };
}

/**
 * The tab is going and the page is stored as the tab last held it: nothing
 * it holds differs from the stored page, nor from a save on its way. Its
 * copies of the page were all written before now, so each is behind that
 * state (a long page's copy still holding a word an Undo took out a moment
 * before closing, too large for a closing copy): where read, they are
 * dropped, never offered or merged. Synchronous.
 *
 * `editor` (noteAutoRecoverClosingEditor) says it of itself; another editor
 * of the page in this tab that holds edits, or cannot say, keeps the copy:
 * the tab's copy is that editor's too. False when nothing was dropped.
 */
export function markAutoRecoverClosingHeld(pageId: string, editor?: () => boolean): boolean {
  assertPageKey(pageId, "autorecover-store markAutoRecoverClosingHeld");
  if (typeof window === "undefined" || !pageId) return false;
  for (const other of closingEditors.get(pageId) ?? []) {
    if (other === editor) continue;
    let holdsNothing = false;
    try {
      holdsNothing = other();
    } catch {
      holdsNothing = false;
    }
    if (!holdsNothing) return false;
  }
  const principal = autoRecoverPrincipal();
  if (!principal) return false;
  // Nothing more of it is written as the tab goes (the flush on pagehide
  // would seal a copy dated after this mark): a write waiting or sealing is
  // cancelled, and the copy already stored is deleted where it can be.
  const pending = pendingWrites.get(pageId);
  if (pending?.timer) clearTimeout(pending.timer);
  pendingWrites.delete(pageId);
  lastChanges.delete(pageId);
  unwritten.delete(pageId);
  cancelWrites(pageId);
  try { closingEditsSources.get(pageId)?.clear(); } catch { /* an editor's own */ }
  forgetClosingEdits(principal, pageId, AUTORECOVER_CURRENT_SLOT);
  void deleteAutoRecoverCopy(pageId, AUTORECOVER_CURRENT_SLOT, principal);
  const now = Date.now();
  const marks = readHeldMarks();
  for (const [key, at] of Object.entries(marks)) if (typeof at !== "number" || now - at > CLOSING_COPY_MAX_AGE_MS) delete marks[key];
  marks[markKey(principal, pageId, AUTORECOVER_CURRENT_SLOT)] = now;
  writeHeldMarks(marks);
  return true;
}

function forgetHeldMark(principal: string, pageId: string, slot: string): void {
  const marks = readHeldMarks();
  const key = markKey(principal, pageId, slot);
  if (!(key in marks)) return;
  delete marks[key];
  writeHeldMarks(marks);
}

/** A closing copy is kept in local storage only this large (an origin has
 * about 5 MB of it); a larger page relies on its encrypted copy. */
const CLOSING_COPY_MAX_CHARS = 2_500_000;
const CLOSING_COPY_PREFIX = "mrai-autorecover-closing-v1:";
/** A closing copy never read again is dropped after a week (an encrypted copy's age). */
const CLOSING_COPY_MAX_AGE_MS = 7 * 24 * 60 * 60 * 1000;
const closingKey = (principal: string, pageId: string, slot: string) => `${CLOSING_COPY_PREFIX}${principal}|${pageId}|${slot}`;




const CLOSING_DELTA_PREFIX = "mrai-autorecover-closing-v2:";
const closingDeltaKey = (principal: string, pageId: string, slot: string) => `${CLOSING_DELTA_PREFIX}${principal}|${pageId}|${slot}`;
/** A closing tab's edits by block (writeClosingEdits), under a name of their
 * own: a web that does not know them leaves them for one that does. */
const CLOSING_EDITS_PREFIX = "mrai-autorecover-closing-edits-v1:";
const closingEditsKey = (principal: string, pageId: string, slot: string) => `${CLOSING_EDITS_PREFIX}${principal}|${pageId}|${slot}`;

function readClosingEdits(principal: string, pageId: string, slot: string): AutoRecoverClosingEdits | null {
  if (typeof window === "undefined" || autoRecoverClosingEditsOff()) return null;
  try {
    const parsed = JSON.parse(window.localStorage.getItem(closingEditsKey(principal, pageId, slot)) ?? "null") as
      { savedAt?: unknown; against?: unknown; baseContentVersion?: unknown } | null;
    if (!parsed || typeof parsed.savedAt !== "number") return null;
    const read = closingEditsFrom(parsed);
    if (!read) return null;
    return {
      savedAt: parsed.savedAt, against: typeof parsed.against === "number" ? parsed.against : null,
      baseContentVersion: typeof parsed.baseContentVersion === "number" && Number.isSafeInteger(parsed.baseContentVersion) ? parsed.baseContentVersion : 0,
      blocks: read.blocks, removed: read.removed,
    };
  } catch {
    return null;
  }
}

function forgetClosingEdits(principal: string, pageId: string, slot: string): void {
  try {
    window.localStorage.removeItem(closingEditsKey(principal, pageId, slot));
  } catch {
    // nothing kept
  }
}

/** A closed tab's closing edits are in the view (or offered, or behind what
 * the page holds): their record goes. Deleting the tab's stored copy does
 * not take it (deleteAutoRecoverCopy): the copy is dealt with first, and the
 * edits made after it are still to go in. */
export function forgetAutoRecoverClosingEdits(pageId: string, slot: string): void {
  if (typeof window === "undefined" || !pageId) return;
  const principal = autoRecoverPrincipal();
  if (principal) forgetClosingEdits(principal, pageId, slot);
}

type ClosingCopy = { savedAt: number; entry: AutoRecoverEntry; delta?: undefined } |
  { savedAt: number; entry?: undefined; delta: ClosingDelta };

function readClosingCopyAt(key: string): ClosingCopy | null {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(key) ?? "null") as
      { savedAt?: unknown; entry?: AutoRecoverEntry; delta?: ClosingDelta } | null;
    if (!parsed || typeof parsed.savedAt !== "number") return null;
    if (parsed.entry?.payload?.content) return { savedAt: parsed.savedAt, entry: parsed.entry };
    if (parsed.delta && typeof parsed.delta === "object" && typeof parsed.delta.against === "number") {
      return { savedAt: parsed.savedAt, delta: parsed.delta };
    }
    return null;
  } catch {
    return null;
  }
}

/** A slot's closing copy: the later of the whole one and the delta (a tab
 * writes one and removes the other; both there, the later is its last state). */
function readClosingCopy(principal: string, pageId: string, slot: string): ClosingCopy | null {
  if (typeof window === "undefined") return null;
  const whole = readClosingCopyAt(closingKey(principal, pageId, slot));
  const delta = readClosingCopyAt(closingDeltaKey(principal, pageId, slot));
  if (!whole || !delta) return whole ?? delta;
  return delta.savedAt > whole.savedAt ? delta : whole;
}

/** A closing copy as the entry it stands for: a delta rebuilt on the stored
 * copy it was made against (null when that is not `stored`). */
function closingEntry(closing: ClosingCopy | null, stored: { savedAt: number; payload: AutoRecoverPayload } | null):
  { savedAt: number; entry: AutoRecoverEntry } | null {
  if (!closing) return null;
  if (closing.entry) return { savedAt: closing.savedAt, entry: closing.entry };
  const entry = stored ? applyClosingDelta(stored, closing.delta) : null;
  noteAutoRecoverOutcome(`event=reopen result=${entry ? "delta-applied" : "delta-unresolved"}`);
  return entry ? { savedAt: closing.savedAt, entry } : null;
}

function forgetClosingCopy(principal: string, pageId: string, slot: string): void {
  for (const key of [closingKey(principal, pageId, slot), closingDeltaKey(principal, pageId, slot)]) {
    try {
      window.localStorage.removeItem(key);
    } catch {
      // nothing kept
    }
  }
}

function forgetStaleMark(principal: string, pageId: string, slot: string): void {
  if (typeof window === "undefined") return;
  if (isCurrentAutoRecoverSlot(slot)) {
    forgetClosingCopy(principal, pageId, slot);
    forgetHeldMark(principal, pageId, slot);
  }
  const marks = readStaleMarks();
  const key = markKey(principal, pageId, slot);
  if (!(key in marks)) return;
  delete marks[key];
  writeStaleMarks(marks);
}

function installLifecycle(): void {
  if (lifecycleInstalled || typeof window === "undefined") return;
  lifecycleInstalled = true;
  const flush = () => { void flushAutoRecoverWrites(); };
  window.addEventListener("beforeunload", markAutoRecoverCopiesClosing);
  window.addEventListener("pagehide", (event) => {
    markAutoRecoverCopiesClosing();
    if (!event.persisted) noteTabClosed();
    flush();
  });
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState !== "hidden") return;
    writeClosingCopies();
    flush();
  });
  // Earlier outcomes go with this tab's first change (the opening sends them too).
  reportAutoRecoverOutcomes();
}

function nextGeneration(pageId: string): number {
  const next = (writeGenerations.get(pageId) ?? 0) + 1;
  writeGenerations.set(pageId, next);
  return next;
}

async function writeCurrent(pageId: string, pending: PendingWrite): Promise<void> {
  const readStarted = Date.now();
  lastWriteAt.set(pageId, readStarted);
  // What the reader changed before this reading is in this copy: the closing
  // edits count from here once it is stored.
  const editsSource = closingEditsSource(pageId);
  let editsCut: unknown = null;
  try { editsCut = editsSource?.cut() ?? null; } catch { editsCut = null; }
  const entry = pending.build();
  const readMs = Date.now() - readStarted;
  copyReadCosts.set(pageId, readMs);
  rememberPageCost("recover-copy", pageId, readMs);
  // A pen contact reported late names the copy's read when it held the page.
  inkTraceWork("recover-read", readMs);
  if (!entry) return;
  const generation = pending.generation;
  const cleared = clearGeneration;
  let blocks: SealedBlocks | null = null;
  // The copy's cost, which paces the next (noteAutoRecoverChange), is its
  // read and its sealing both: a 14 MB page's copy read in 0.1 s and took
  
  const record = await seal(pending.principal, pageId, AUTORECOVER_CURRENT_SLOT, entry, Date.now(), (sealed) => { blocks = sealed; },
    (busyMs) => {
      if (autoRecoverSharedBlocksOff()) return;
      copyReadCosts.set(pageId, readMs + busyMs);
      rememberPageCost("recover-copy", pageId, readMs + busyMs);
    });
  // A save that confirmed everything, the tab holding nothing, or a sign-out
  // came in while this copy was being sealed: it is not written over them.
  // A newer change is no reason to drop it: it is newer than the copy stored
  // (kept dropping, a page whose copy takes longer to seal than the gap
  
  // Copies are handed over in the order of their changes, never an older
  // after a newer.
  const legacy = autoRecoverClosingFixOff();
  const cancelled = () => cleared !== clearGeneration || (legacy
    ? writeGenerations.get(pageId) !== generation
    : (cancelledThrough.get(pageId) ?? -1) > generation);
  if (!record || cancelled()) return;
  if (!legacy) {
    if (generation <= (lastPutGeneration.get(pageId) ?? -1)) return;
    lastPutGeneration.set(pageId, generation);
  }
  const stored = await put(record);
  if (cancelled()) {
    // Cancelled while writing: the record must not outlive the cancel.
    await deleteAutoRecoverCopy(pageId, AUTORECOVER_CURRENT_SLOT, pending.principal);
    return;
  }
  if (!stored) return;
  try { if (editsCut !== null) editsSource?.stored(editsCut); } catch { /* the blocks stay named: written again as the tab closes */ }
  // The stored copy holds this change: a closing tab has nothing left of it
  // to write, and a later closing copy can be the blocks that differ from it.
  if (unwritten.get(pageId)?.generation === generation) unwritten.delete(pageId);
  // A closing copy written for a change this copy holds (the tab was hidden,
  // came back and went on) is behind the stored copy from here on. Left, a
  // reader that could not open the stored copy took the older closing copy
  // for the tab's last state, merged it and deleted the slot -- the stored
  // copy with it, and the keys typed since the tab came back.
  // Only in a tab that is here to stay (shown, not going): a tab on its way
  // out leaves its closing copy to the reader, who may already hold the
  // stored copy as it was before this one.
  const closingFor = closingWritten.get(pageId);
  if (!legacy && !tabGoing && closingFor !== undefined && closingFor <= generation &&
      typeof document !== "undefined" && document.visibilityState === "visible") {
    closingWritten.delete(pageId);
    forgetClosingCopy(pending.principal, pageId, AUTORECOVER_CURRENT_SLOT);
    forgetClosingEdits(pending.principal, pageId, AUTORECOVER_CURRENT_SLOT);
  }
  // Its blocks' hashes, whatever its size, are the base a closing delta is
  // made against (a 16 MB cap on its plain JSON left a 30 MB page none: the
  
  const kept = blocks as SealedBlocks | null;
  if (kept) sealedBlocks.set(pageId, { ...kept, principal: pending.principal, savedAt: record.savedAt });
  else sealedBlocks.delete(pageId);
}

/**
 * The page changed: its copy is written AUTORECOVER_WRITE_DELAY_MS later
 * from what `build` returns then (later changes join the same write).
 */
export function noteAutoRecoverChange(
  pageId: string,
  build: () => AutoRecoverEntry | null,
  




  deferWhile?: () => boolean,
  /** True while the server is not taking the page's edits (saves failing,
   * its room unreachable, offline): the copy is written within
   * AUTORECOVER_UNDELIVERED_INTERVAL_MS of the first change it holds, typing
   * or not, and no more often than that (or ten times its read). */
  undelivered?: () => boolean,
  /** The start-within bound (AUTORECOVER_START_WITHIN_MS) is this editor's
   * rule, while this answers true: the Docs window's, except while a pen is
   * on the page (reading the copy then held its next stroke). An editor that
   * passes nothing waits as it did (a workbook's copy between the parts of
   * its save, a deck's): theirs to turn on. */
  startsSoon?: () => boolean,
): void {
  assertPageKey(pageId, "autorecover-store noteAutoRecoverChange");
  if (typeof window === "undefined" || !pageId) return;
  // an embedded editor's host hears of it (lib/unsaved-work-hold), copy or no copy
  notePageEdited(pageId);
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  installLifecycle();
  holdTabLock();
  tabGoing = false;
  lastChanges.set(pageId, { principal, at: Date.now() });
  const previous = pendingWrites.get(pageId);
  if (previous?.timer) clearTimeout(previous.timer);
  const startedAt = Date.now();
  const since = previous?.since ?? startedAt;
  const pending: PendingWrite = { principal, build, timer: null, generation: nextGeneration(pageId), since };
  unwritten.set(pageId, { principal, build, generation: pending.generation });
  // Bounded by the start-within rule unless it is switched off or the writer's hand is what is waited for.
  const bounded = () => {
    if (startWithinOff() || autoRecoverClosingFixOff()) return false;
    try { return startsSoon?.() === true; } catch { return false; }
  };
  const within = autoRecoverStartsWithin(pageId);
  const costPause = startedAt - since >= AUTORECOVER_OVERDUE_MS
    ? AUTORECOVER_WRITE_DELAY_MS
    : Math.min(
        AUTORECOVER_LONGEST_PAUSE_MS,
        Math.max(AUTORECOVER_WRITE_DELAY_MS, (copyReadCosts.get(pageId) ?? 0) * AUTORECOVER_PAUSE_PER_COST),
      );
  const pause = bounded() ? Math.min(costPause, within) : costPause;
  const due = startedAt + pause;
  // Undelivered edits: from the first change the copy holds, not the last
  // key (typing on never pauses), and paced by the copy's own read.
  const undeliveredDue = () => Math.max(
    since + AUTORECOVER_WRITE_DELAY_MS,
    (lastWriteAt.get(pageId) ?? 0) + Math.max(AUTORECOVER_UNDELIVERED_INTERVAL_MS,
      autoRecoverCopyCost(pageId) * AUTORECOVER_UNDELIVERED_COST_SHARE),
  );
  // How long until the copy is due, asked again at every write delay at most:
  // the server can stop taking the edits after the change was noted.
  const untilDue = (): number => {
    let urgent = false;
    try { urgent = undelivered?.() === true; } catch { urgent = false; }
    const at = urgent ? Math.min(due, undeliveredDue()) : due;
    return Math.min(AUTORECOVER_WRITE_DELAY_MS, Math.max(0, at - Date.now()));
  };
  const fire = () => {
    pending.timer = null;
    if (pendingWrites.get(pageId) !== pending) return;
    if (undelivered && !autoRecoverClosingFixOff()) {
      const wait = untilDue();
      if (wait > 0) {
        pending.timer = setTimeout(fire, wait);
        return;
      }
    }
    // Waited for from the first change the copy holds: edits made without a
    // pause (offline, a save refused) never keep it from being written longer.
    // ...and, bounded, no longer than the start-within time after this change:
    // the save waited for has not confirmed it, and the copy is written.
    if (deferWhile?.() && Date.now() - since < AUTORECOVER_SAVE_WAIT_MS &&
        (!bounded() || Date.now() - startedAt < within)) {
      pending.timer = setTimeout(fire, Math.min(AUTORECOVER_WRITE_DELAY_MS, bounded() ? Math.max(50, startedAt + within - Date.now()) : AUTORECOVER_WRITE_DELAY_MS));
      return;
    }
    pendingWrites.delete(pageId);
    const write = writeCurrent(pageId, pending).catch(() => undefined);
    inFlightWrites.add(write);
    void write.finally(() => inFlightWrites.delete(write));
  };
  pending.timer = setTimeout(fire, undelivered && !autoRecoverClosingFixOff() ? untilDue() : pause);
  pendingWrites.set(pageId, pending);
}

/**
 * The page changed before its earlier copies were read (an editor's first
 * seconds: reading them back means opening each, a large page's unsealed and
 * inflated). Its copy is not written yet -- nothing of this tab's is stored
 * over an earlier session's before that session's copies were read
 * (noteAutoRecoverChange follows once they are) -- but the tab closing
 * meanwhile keeps the change as any other: `build` is what its closing copy
 * is written from. Typed in a page's first seconds and the tab closed, the
 * keys were in no copy (nothing had been noted to write).
 */
export function noteAutoRecoverEarlyChange(pageId: string, build: () => AutoRecoverEntry | null): void {
  assertPageKey(pageId, "autorecover-store noteAutoRecoverEarlyChange");
  
  if (typeof window === "undefined" || !pageId || autoRecoverClosingFixOff() || autoRecoverClosingEditsOff()) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  installLifecycle();
  holdTabLock();
  tabGoing = false;
  lastChanges.set(pageId, { principal, at: Date.now() });
  unwritten.set(pageId, { principal, build, generation: nextGeneration(pageId) });
}

/** Write every copy waiting for its delay now (the tab is being hidden). */
export async function flushAutoRecoverWrites(): Promise<void> {
  const waiting = [...pendingWrites.entries()];
  pendingWrites.clear();
  const writes = waiting.map(([pageId, pending]) => {
    if (pending.timer) clearTimeout(pending.timer);
    pending.timer = null;
    return writeCurrent(pageId, pending).catch(() => undefined);
  });
  await Promise.all([...writes, ...inFlightWrites]);
}

/**
 * The server holds everything the page's copy held: forget the copy (and a
 * write still waiting for it).
 */
export function clearCurrentAutoRecover(pageId: string): void {
  if (!pageId) return;
  const pending = pendingWrites.get(pageId);
  if (pending?.timer) clearTimeout(pending.timer);
  pendingWrites.delete(pageId);
  lastChanges.delete(pageId);
  unwritten.delete(pageId);
  cancelWrites(pageId);
  try { closingEditsSources.get(pageId)?.clear(); } catch { /* an editor's own */ }
  const principal = autoRecoverPrincipal();
  if (principal) {
    forgetClosingEdits(principal, pageId, AUTORECOVER_CURRENT_SLOT);
    void deleteAutoRecoverCopy(pageId, AUTORECOVER_CURRENT_SLOT, principal);
  }
}

// ── reading, setting aside, deleting ───────────────────────────────────────

// ── a copy restored into the page, deleted only once the server holds it ──

/**
 * Whether what a restored copy brought into the page is held by the server,
 * so the copy may go. Never while the edits read as undelivered (a room out
 * of reach, the API away, offline, edits held unsaved with no acknowledgement)
 * or a save is still coming. A page held as parts: only when no part room
 * (nor the body) holds an update the server has not acknowledged -- its rooms
 * carry the restored words, and the page's own "saved" does not speak for
 * them. A whole page: once a save was acknowledged after the restore.
 */
export function restoredCopyHeldByServer(state: {
  undelivered: boolean;
  saveComing: boolean;
  parts: boolean;
  /** null: no reading of the part rooms (not a parts view now). */
  partsHoldNothing: boolean | null;
  ackSinceRestore: boolean;
}): boolean {
  if (state.undelivered || state.saveComing) return false;
  return state.parts ? state.partsHoldNothing === true : state.ackSinceRestore;
}

// ── a copy the reader chose to discard, deleted only once its undo is over ──

const DISCARD_MARKS_KEY = "mrai-autorecover-discard-v1";

function readDiscardMarks(): Record<string, number> {
  try {
    const parsed = JSON.parse(window.localStorage.getItem(DISCARD_MARKS_KEY) ?? "{}") as unknown;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, number> : {};
  } catch {
    return {};
  }
}

function writeDiscardMarks(marks: Record<string, number>): void {
  try {
    if (Object.keys(marks).length) window.localStorage.setItem(DISCARD_MARKS_KEY, JSON.stringify(marks));
    else window.localStorage.removeItem(DISCARD_MARKS_KEY);
  } catch {
    // Not marked: the copy stays until the undo's time runs out in this tab.
  }
}

/**
 * The reader discarded this copy; it is deleted at `until` (its undo's end,
 * {@link finishAutoRecoverDiscard}). Kept past the tab: an opening before
 * `until` lists the copy as if it had never been discarded (the mark goes),
 * one after it deletes it. A mark that cannot be written leaves the copy.
 */
export function markAutoRecoverDiscard(pageId: string, slot: string, until: number): void {
  const principal = autoRecoverPrincipal();
  if (typeof window === "undefined" || !principal || !pageId || !slot) return;
  const marks = readDiscardMarks();
  const now = Date.now();
  for (const [key, at] of Object.entries(marks)) if (typeof at !== "number" || now - at > MAX_ASIDE_AGE_MS) delete marks[key];
  marks[markKey(principal, pageId, slot)] = until;
  writeDiscardMarks(marks);
}

/** The reader took the discard back: the copy stays. */
export function undoAutoRecoverDiscard(pageId: string, slot: string): void {
  const principal = autoRecoverPrincipal();
  if (typeof window === "undefined" || !principal) return;
  const marks = readDiscardMarks();
  delete marks[markKey(principal, pageId, slot)];
  writeDiscardMarks(marks);
}

/** The undo is over: the copy is deleted, and its mark with it. */
export async function finishAutoRecoverDiscard(pageId: string, slot: string): Promise<void> {
  await deleteAutoRecoverCopy(pageId, slot);
  undoAutoRecoverDiscard(pageId, slot);
}

/**
 * This account's copies of the page, newest first: the set-aside ones and
 * the current copies tabs left behind (not this tab's, nor a tab's that is
 * still open). Expired ones are dropped.
 */
export async function listAutoRecoverCopies(pageId: string): Promise<AutoRecoverCopy[]> {
  const principal = autoRecoverPrincipal();
  if (!principal || !pageId) return [];
  reportAutoRecoverOutcomes();
  // A copy still waiting for its delay is part of the answer.
  if (pendingWrites.has(pageId) || inFlightWrites.size > 0) await flushAutoRecoverWrites();
  const readRecords = await transact<StoredRecord[] | null>([RECORDS], "readonly", (transaction, done) => {
    const request = transaction.objectStore(RECORDS).index("principal").getAll(principal);
    request.onsuccess = () => done((request.result as StoredRecord[]).filter((record) => record.pageId === pageId));
  }, null);
  // Not read (no database, a transaction that failed) is not "no copies":
  // nothing kept beside a copy is swept on the strength of it.
  const records = readRecords ?? [];
  // Copies that are there and did not open (written by a newer web, a key
  // that could not be read this time), by slot: when each was saved. They
  // stay, and so does all that was kept beside them.
  const unopened = new Map<string, number>();
  const now = Date.now();
  const live = await liveTabIds();
  const marks = typeof window === "undefined" ? {} : readStaleMarks();
  const held = typeof window === "undefined" ? {} : readHeldMarks();
  const discards = typeof window === "undefined" ? {} : readDiscardMarks();
  let discardsChanged = false;
  // Written before its tab closed on a page stored as that tab held it.
  const heldPast = (slot: string, savedAt: number) => {
    const at = held[markKey(principal, pageId, slot)];
    return typeof at === "number" && at >= savedAt;
  };
  const copies: AutoRecoverCopy[] = [];
  for (const record of records) {
    // A picture waiting for its upload is no copy of the page.
    if (record.slot.startsWith(PENDING_PICTURE_SLOT_PREFIX)) continue;
    if (expired(record, now)) {
      void deleteAutoRecoverCopy(pageId, record.slot, principal);
      continue;
    }
    if (record.slot.startsWith("current:") && live.has(record.slot.slice("current:".length))) continue;
    // This tab's own (a closing copy can be written while its page's earlier
    // copies are still being read: noteAutoRecoverEarlyChange) is no closed tab's.
    if (record.slot === AUTORECOVER_CURRENT_SLOT) continue;
    // Discarded by the reader: past its undo it goes; still within it (the
    // tab went first), it is listed as if it had never been discarded.
    const discardKey = markKey(principal, pageId, record.slot);
    const discardAt = discards[discardKey];
    if (typeof discardAt === "number") {
      delete discards[discardKey];
      discardsChanged = true;
      if (now >= discardAt) {
        void deleteAutoRecoverCopy(pageId, record.slot, principal);
        continue;
      }
    }
    if (isCurrentAutoRecoverSlot(record.slot) && heldPast(record.slot, record.savedAt)) {
      void deleteAutoRecoverCopy(pageId, record.slot, principal);
      continue;
    }
    const copy = await open(record);
    if (!copy) {
      unopened.set(record.slot, record.savedAt);
      noteAutoRecoverOutcome("event=reopen result=copy-unopened");
      continue;
    }
    const closedAt = marks[markKey(principal, pageId, record.slot)];
    // A closing copy kept as a delta is rebuilt on this copy, the one it was made against.
    const closing = record.slot.startsWith("current:")
      ? closingEntry(readClosingCopy(principal, pageId, record.slot), { savedAt: record.savedAt, payload: copy.payload }) : null;
    if (typeof closedAt === "number" && closedAt > record.savedAt) {
      // The closing tab's last state, written as it went: the copy is that.
      if (closing && closing.savedAt >= closedAt) {
        copy.payload = closing.entry.payload;
        copy.baseContentVersion = closing.entry.baseContentVersion;
        copy.savedAt = closing.savedAt;
      } else copy.stale = true;
    } else if (closing && closing.savedAt > record.savedAt) {
      // Written as its tab was hidden, after this copy (the tab then ended
      // without a pagehide): the tab's later state (TRIAGE 44).
      copy.payload = closing.entry.payload;
      copy.baseContentVersion = closing.entry.baseContentVersion;
      copy.savedAt = closing.savedAt;
    }
    // The blocks the tab's reader changed after this copy, kept as it closed:
    // they go with the copy, which is dealt with first (stale as it may be:
    // they say how). Behind a whole closing copy, or a copy stored after
    // them, or written before the tab closed on a page stored as it held it,
    // they have nothing the copy lacks and go.
    if (record.slot.startsWith("current:")) {
      const edits = readClosingEdits(principal, pageId, record.slot);
      if (edits) {
        if (edits.savedAt <= copy.savedAt || now - edits.savedAt > CLOSING_COPY_MAX_AGE_MS) forgetClosingEdits(principal, pageId, record.slot);
        else copy.closingEdits = edits;
      }
    }
    copies.push(copy);
  }
  if (discardsChanged) writeDiscardMarks(discards);
  // A tab that closed before its first copy was written left only its
  // closing copy.
  if (typeof window !== "undefined") {
    const tails = [CLOSING_COPY_PREFIX, CLOSING_DELTA_PREFIX, CLOSING_EDITS_PREFIX].map((name) => `${name}${principal}|${pageId}|`);
    const slots = new Set<string>();
    try {
      for (const key of Object.keys(window.localStorage)) {
        const tail = tails.find((prefix) => key.startsWith(prefix));
        if (tail) slots.add(key.slice(tail.length));
      }
    } catch { slots.clear(); }
    for (const slot of slots) {
      if (!isCurrentAutoRecoverSlot(slot) || slot === AUTORECOVER_CURRENT_SLOT || live.has(slot.slice("current:".length)) ||
          copies.some((copy) => copy.slot === slot)) continue;
      // Its stored copy is there and did not open, or the store was not read
      // (a browser with no IndexedDB has no stored copies: read, none): a
      // delta made against that copy waits for a reader that can open it,
      // and a whole closing copy no later than a copy that did not open is
      // behind it (taken for the tab's last state, merging it deleted that
      // copy). Nothing is forgotten on the strength of a copy not read.
      const unopenedAt = unopened.get(slot);
      if (unopenedAt !== undefined || (readRecords === null && typeof indexedDB !== "undefined")) {
        const kept = readClosingCopy(principal, pageId, slot);
        if (kept && (!kept.entry || (unopenedAt !== undefined && kept.savedAt <= unopenedAt))) continue;
        // Closing edits made after a copy that did not open wait with it:
        // they say what changed since that copy, and go in after it.
        if (!kept && readClosingEdits(principal, pageId, slot)) continue;
      }
      // A delta whose stored copy is gone cannot be rebuilt (counted, never guessed).
      const kept = readClosingCopy(principal, pageId, slot);
      const closing = kept ? closingEntry(kept, null) : null;
      // The tab's closing edits need no stored copy: the blocks its reader
      // changed, each with what it was before. With no whole closing copy
      // after them they are what the tab left (its stored copy cleared by a
      // save, or never written), and are listed alone.
      const edits = readClosingEdits(principal, pageId, slot);
      const editsStand = Boolean(edits && now - edits.savedAt <= CLOSING_COPY_MAX_AGE_MS && !heldPast(slot, edits.savedAt) &&
        !(closing && closing.savedAt >= edits.savedAt));
      if (edits && !editsStand) forgetClosingEdits(principal, pageId, slot);
      if (!closing || now - closing.savedAt > CLOSING_COPY_MAX_AGE_MS || heldPast(slot, closing.savedAt)) {
        forgetClosingCopy(principal, pageId, slot);
        if (edits && editsStand) {
          copies.push({
            pageId, slot, savedAt: edits.savedAt, baseContentVersion: edits.baseContentVersion, reason: "unsaved",
            payload: { content: { type: "doc", content: edits.blocks.map((item) => item.block) } },
            closingEdits: edits, editsOnly: true,
          });
          continue;
        }
        forgetHeldMark(principal, pageId, slot);
        continue;
      }
      copies.push({
        pageId, slot, savedAt: closing.savedAt, baseContentVersion: closing.entry.baseContentVersion,
        reason: closing.entry.reason ?? "unsaved", payload: closing.entry.payload,
        ...(edits && editsStand ? { closingEdits: edits } : {}),
      });
    }
  }
  // A closed tab's mark has done its work once read: none of that tab's
  // copies is left (each was dropped above), and the tab writes no more.
  if (typeof window !== "undefined") {
    const prefix = markKey(principal, pageId, "");
    // (Not when the store was not read: its copies were not dropped above.)
    const left = readRecords === null && typeof indexedDB !== "undefined" ? [] : Object.keys(held).filter((key) => key.startsWith(prefix) && !live.has(key.slice(prefix.length + "current:".length)));
    if (left.length) {
      const marks = readHeldMarks();
      for (const key of left) delete marks[key];
      writeHeldMarks(marks);
    }
  }
  return copies.sort((left, right) => right.savedAt - left.savedAt);
}

// ── keys typed while a document's view was handed over ─────────────────────

/**
 * The keys a document window held while its view was handed to another (a
 * page read again as parts, lib/editor/held-keys holdKeysThroughHandover),
 * kept with the whole view's set-aside copy (`slot`, when it has one) and the
 * caret's place they go at. Written synchronously on every key, to local
 * storage, so a tab closed in the seconds of the handover leaves them as it
 * leaves a closing copy (`markAutoRecoverCopiesClosing`); read back by the
 * page's next opening, which types them at their place once the copy is in.
 * One record per page and tab; at most HANDOVER_KEYS_MAX_CHARS of it, and
 * a week old at most, as a closing copy.
 */
export interface AutoRecoverHandoverKeys {
  /** The tab that held them (its record's key). */
  readonly tab: string;
  readonly savedAt: number;
  /** The set-aside copy of the whole view they were typed after, if any. */
  readonly slot: string | null;
  /** Where they go (native-document documentCaretPlace). */
  readonly place: unknown;
  /** The keys (held-keys HeldKey), in the order typed. */
  readonly keys: readonly unknown[];
  



  readonly edits?: { readonly blocks: readonly unknown[]; readonly base: readonly unknown[] } | null;
}
const HANDOVER_KEYS_PREFIX = "mrai-autorecover-handover-keys-v1:";
/** A record's JSON at most this long: what does not fit is still typed by the
 * tab itself, only not kept past its closing. */
export const HANDOVER_KEYS_MAX_CHARS = 256_000;
const handoverKeysKey = (principal: string, pageId: string, tab: string) => `${HANDOVER_KEYS_PREFIX}${principal}|${pageId}|${tab}`;
/** Pages whose handover keys a view of this tab still holds itself: its record is not left behind. */
const handoverKeysHeld = new Map<string, number>();

/** Keep (or with no keys, forget) this tab's handover keys for the page.
 * False when they could not be kept (no account, no storage, too many). */
export function noteAutoRecoverHandoverKeys(
  pageId: string,
  entry: { slot: string | null; place: unknown; keys: readonly unknown[];
    edits?: { readonly blocks: readonly unknown[]; readonly base: readonly unknown[] } | null },
): boolean {
  assertNoStringifiedPageKey(pageId, "autorecover-store noteAutoRecoverHandoverKeys");
  if (typeof window === "undefined" || !pageId) return false;
  const principal = autoRecoverPrincipal();
  if (!principal) return false;
  const key = handoverKeysKey(principal, pageId, TAB_ID);
  try {
    const edits = entry.edits?.blocks.length ? entry.edits : null;
    if (!entry.keys.length && !edits) {
      window.localStorage.removeItem(key);
      return true;
    }
    const record: AutoRecoverHandoverKeys = { tab: TAB_ID, savedAt: Date.now(), slot: entry.slot, place: entry.place, keys: entry.keys,
      ...(edits ? { edits } : {}) };
    let text = JSON.stringify(record);
    // Edits too long to keep here are left to the set-aside copy alone.
    if (text.length > HANDOVER_KEYS_MAX_CHARS && edits) {
      if (!entry.keys.length) return false;
      text = JSON.stringify({ ...record, edits: undefined });
    }
    if (text.length > HANDOVER_KEYS_MAX_CHARS) return false;
    holdTabLock();
    window.localStorage.setItem(key, text);
    return true;
  } catch {
    return false;
  }
}

/** Says a view of this tab holds the page's handover keys itself (so its
 * record is not read as left behind); the returned function lets go. */
export function holdAutoRecoverHandoverKeys(pageId: string): () => void {
  assertPageKey(pageId, "autorecover-store holdAutoRecoverHandoverKeys");
  handoverKeysHeld.set(pageId, (handoverKeysHeld.get(pageId) ?? 0) + 1);
  let held = true;
  return () => {
    if (!held) return;
    held = false;
    const left = (handoverKeysHeld.get(pageId) ?? 1) - 1;
    if (left > 0) handoverKeysHeld.set(pageId, left);
    else handoverKeysHeld.delete(pageId);
  };
}

/** The handover keys of the page that no open view holds: a closed tab's, or
 * this tab's own left by a view that went before it could type them. */
export async function listAutoRecoverHandoverKeys(pageId: string): Promise<AutoRecoverHandoverKeys[]> {
  if (typeof window === "undefined" || !pageId) return [];
  const principal = autoRecoverPrincipal();
  if (!principal) return [];
  const prefix = `${HANDOVER_KEYS_PREFIX}${principal}|${pageId}|`;
  const names: string[] = [];
  try {
    const storage = window.localStorage;
    for (let index = 0; index < storage.length; index += 1) {
      const name = storage.key(index);
      if (name?.startsWith(prefix)) names.push(name);
    }
  } catch {
    // no storage: nothing kept
  }
  if (!names.length) return [];
  const live = await liveTabIds();
  const now = Date.now();
  const found: AutoRecoverHandoverKeys[] = [];
  for (const name of names) {
    const tab = name.slice(prefix.length);
    if (tab === TAB_ID ? handoverKeysHeld.has(pageId) : live.has(tab)) continue;
    let record: AutoRecoverHandoverKeys | null = null;
    try { record = JSON.parse(window.localStorage.getItem(name) ?? "null") as AutoRecoverHandoverKeys | null; } catch { record = null; }
    const editsKept = Boolean(record?.edits && Array.isArray(record.edits.blocks) && record.edits.blocks.length &&
      Array.isArray(record.edits.base));
    if (!record || typeof record.savedAt !== "number" || !Array.isArray(record.keys) || (!record.keys.length && !editsKept) ||
        now - record.savedAt > CLOSING_COPY_MAX_AGE_MS) {
      try { window.localStorage.removeItem(name); } catch { /* nothing kept */ }
      continue;
    }
    found.push({ ...record, tab });
  }
  return found.sort((left, right) => left.savedAt - right.savedAt);
}

let leftCounter = 0;





export function leaveAutoRecoverHandoverKeys(pageId: string): void {
  if (typeof window === "undefined" || !pageId) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  try {
    const from = handoverKeysKey(principal, pageId, TAB_ID);
    const text = window.localStorage.getItem(from);
    if (!text) return;
    leftCounter += 1;
    window.localStorage.setItem(handoverKeysKey(principal, pageId, `${TAB_ID}~left${leftCounter}`), text);
    window.localStorage.removeItem(from);
  } catch {
    // no storage: nothing kept
  }
}

/** The keys are in a view now (typed, its own edits from then on): their record goes. */
export function forgetAutoRecoverHandoverKeys(pageId: string, tab: string = TAB_ID): void {
  if (typeof window === "undefined" || !pageId) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  try { window.localStorage.removeItem(handoverKeysKey(principal, pageId, tab)); } catch { /* nothing kept */ }
}

// ── what was typed in an import's first pages, before its page was open ────













export interface AutoRecoverPreviewEdits {
  /** The tab that held them (its record's key). */
  readonly tab: string;
  /** The preview they were typed in (local-file-preview entry id). */
  readonly entry: string;
  readonly savedAt: number;
  /** The page the import made, once known; null before (kept, never replayed). */
  readonly pageId: string | null;
  /** The first pages' body blocks as read (preview-edits `initial`). */
  readonly initial: readonly unknown[];
  /** The author's edits (preview-edits PreviewEdit). */
  readonly edits: readonly unknown[];
  /** Words typed that no edit carries (none known as the author's): given
   * back to copy by the page's next opening, as refused edits' words are. */
  readonly typed?: string | null;
  /** The words of the notice that gives them back, in the window's language. */
  readonly labels?: { readonly lead: string; readonly copy: string; readonly insert?: string } | null;
  /** The document's settings changed there, which no edit carries: the notice's
   * line that names them and what was typed in them (preview-unkept-settings). */
  readonly unkept?: { readonly line: string; readonly text: string } | null;
}
const PREVIEW_EDITS_PREFIX = "mrai-autorecover-preview-edits-v1:";
/** A record's JSON at most this long (the first pages of one file). */
export const PREVIEW_EDITS_MAX_CHARS = 2_000_000;
const previewEditsKey = (principal: string, entry: string, tab: string) => `${PREVIEW_EDITS_PREFIX}${principal}|${entry}|${tab}`;
/** Previews of this tab whose edits a view (or its hand-over) still holds itself. */
const previewEditsHeld = new Map<string, number>();

/** Keep (or with no edits, forget) this tab's record of a preview's edits.
 * False when they could not be kept (no account, no storage, too long). */
export function noteAutoRecoverPreviewEdits(
  entry: string,
  record: { pageId: string | null; initial: readonly unknown[]; edits: readonly unknown[]; typed?: string | null;
    labels?: { readonly lead: string; readonly copy: string; readonly insert?: string } | null;
    unkept?: { readonly line: string; readonly text: string } | null },
): boolean {
  if (typeof window === "undefined" || !entry) return false;
  const principal = autoRecoverPrincipal();
  if (!principal) return false;
  if (record.pageId) assertNoStringifiedPageKey(record.pageId, "autorecover-store noteAutoRecoverPreviewEdits");
  const key = previewEditsKey(principal, entry, TAB_ID);
  try {
    const typed = record.typed?.trim() ? record.typed : null;
    if (!record.edits.length && !typed && !record.unkept) {
      window.localStorage.removeItem(key);
      return true;
    }
    const kept: AutoRecoverPreviewEdits = { tab: TAB_ID, entry, savedAt: Date.now(), pageId: record.pageId,
      initial: typed && !record.edits.length ? [] : record.initial, edits: record.edits, ...(typed ? { typed } : {}),
      labels: record.labels ?? null,
      ...(record.unkept ? { unkept: record.unkept } : {}) };
    const text = JSON.stringify(kept);
    if (text.length > PREVIEW_EDITS_MAX_CHARS) return false;
    holdTabLock();
    installLifecycle();
    window.localStorage.setItem(key, text);
    return true;
  } catch {
    return false;
  }
}

/** The import named the page: this tab's record of the preview's edits is bound to it. */
export function bindAutoRecoverPreviewEdits(entry: string, pageId: string): void {
  if (typeof window === "undefined" || !entry || !pageId) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  const key = previewEditsKey(principal, entry, TAB_ID);
  try {
    const text = window.localStorage.getItem(key);
    if (!text) return;
    const record = JSON.parse(text) as AutoRecoverPreviewEdits;
    if (record.pageId === pageId) return;
    window.localStorage.setItem(key, JSON.stringify({ ...record, pageId }));
  } catch {
    // no storage: nothing kept
  }
}

/** Some of a kept record's edits are in the page now: the record (of `tab`)
 * keeps the others, which the page would not take, until they are given back. */
export function leaveAutoRecoverPreviewEdits(entry: string, tab: string, edits: readonly unknown[]): void {
  if (typeof window === "undefined" || !entry) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  const key = previewEditsKey(principal, entry, tab);
  try {
    const text = window.localStorage.getItem(key);
    if (!text) return;
    const record = JSON.parse(text) as AutoRecoverPreviewEdits;
    if (!edits.length && !record.typed) window.localStorage.removeItem(key);
    else window.localStorage.setItem(key, JSON.stringify({ ...record, edits }));
  } catch {
    // no storage: nothing kept
  }
}

/** Says a view of this tab (or its hand-over) holds the preview's edits itself:
 * the page's opening does not make them a second time. The returned function lets go. */
export function holdAutoRecoverPreviewEdits(entry: string): () => void {
  previewEditsHeld.set(entry, (previewEditsHeld.get(entry) ?? 0) + 1);
  let held = true;
  return () => {
    if (!held) return;
    held = false;
    const left = (previewEditsHeld.get(entry) ?? 1) - 1;
    if (left > 0) previewEditsHeld.set(entry, left);
    else previewEditsHeld.delete(entry);
  };
}

/** The records of edits typed in a preview of the page that no open view holds:
 * a closed (or crashed, or reloaded) tab's, or this tab's own whose view went. */
export async function listAutoRecoverPreviewEdits(pageId: string): Promise<AutoRecoverPreviewEdits[]> {
  if (typeof window === "undefined" || !pageId) return [];
  const principal = autoRecoverPrincipal();
  if (!principal) return [];
  const prefix = `${PREVIEW_EDITS_PREFIX}${principal}|`;
  const names: string[] = [];
  try {
    const storage = window.localStorage;
    for (let index = 0; index < storage.length; index += 1) {
      const name = storage.key(index);
      if (name?.startsWith(prefix)) names.push(name);
    }
  } catch {
    // no storage: nothing kept
  }
  if (!names.length) return [];
  const live = await liveTabIds();
  const now = Date.now();
  const found: AutoRecoverPreviewEdits[] = [];
  for (const name of names) {
    let record: AutoRecoverPreviewEdits | null = null;
    try { record = JSON.parse(window.localStorage.getItem(name) ?? "null") as AutoRecoverPreviewEdits | null; } catch { record = null; }
    if (!record || typeof record.savedAt !== "number" || !Array.isArray(record.edits) ||
        (!record.edits.length && !(typeof record.typed === "string" && record.typed.trim()) && !record.unkept) ||
        !Array.isArray(record.initial) || typeof record.entry !== "string" || now - record.savedAt > CLOSING_COPY_MAX_AGE_MS) {
      try { window.localStorage.removeItem(name); } catch { /* nothing kept */ }
      continue;
    }
    if (record.pageId !== pageId) continue;
    const tab = name.slice(name.lastIndexOf("|") + 1);
    if (tab === TAB_ID ? previewEditsHeld.has(record.entry) : live.has(tab)) continue;
    found.push({ ...record, tab });
  }
  return found.sort((left, right) => left.savedAt - right.savedAt);
}

/** The edits are in the page now (or given back to copy): their record goes. */
export function forgetAutoRecoverPreviewEdits(entry: string, tab: string = TAB_ID): void {
  if (typeof window === "undefined" || !entry) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  try { window.localStorage.removeItem(previewEditsKey(principal, entry, tab)); } catch { /* nothing kept */ }
}

// ── pictures on their way to the page's picture objects ────────────────────

/**
 * A Docs picture longer than a saved page may hold is named in the page by a
 * placeholder until it is stored beside the page
 * (lib/document-picture-objects-upload); until then its bytes are only in
 * the tab that brought it. They are kept here, sealed like every copy, from
 * the moment it is placed, so a tab closed or crashed before the upload
 * finished leaves them for the page's next opening in this browser to store
 * (`listAutoRecoverPendingPictures`). Slots `picture:<placeholder id>`; never
 * listed as copies of the page.
 */
export interface AutoRecoverPendingPicture {
  /** The placeholder's `src`, as the page names the picture. */
  placeholder: string;
  /** The picture itself, a `data:` URL. */
  data: string;
}

/** Keep a pending picture's bytes; false when they could not be kept. */
export async function keepAutoRecoverPendingPicture(
  pageId: string,
  id: string,
  picture: AutoRecoverPendingPicture,
): Promise<boolean> {
  const principal = autoRecoverPrincipal();
  if (!principal || !pageId || !id) return false;
  assertPageKey(pageId, "autorecover-store keepAutoRecoverPendingPicture");
  const slot = `${PENDING_PICTURE_SLOT_PREFIX}${id}`;
  const record = await seal(principal, pageId, slot, {
    payload: { content: { pendingPicture: { placeholder: picture.placeholder, data: picture.data } } },
    baseContentVersion: 0,
  }, Date.now()).catch(() => null);
  return record ? put(record) : false;
}

/** The pending pictures of `pageId` this browser keeps for this account. */
export async function listAutoRecoverPendingPictures(pageId: string): Promise<AutoRecoverPendingPicture[]> {
  const principal = autoRecoverPrincipal();
  if (!principal || !pageId) return [];
  const records = await transact<StoredRecord[]>([RECORDS], "readonly", (transaction, done) => {
    const request = transaction.objectStore(RECORDS).index("principal").getAll(principal);
    request.onsuccess = () => done((request.result as StoredRecord[]).filter((record) =>
      record.pageId === pageId && record.slot.startsWith(PENDING_PICTURE_SLOT_PREFIX)));
  }, []);
  const now = Date.now();
  const pictures: AutoRecoverPendingPicture[] = [];
  for (const record of records) {
    if (expired(record, now)) {
      void deleteAutoRecoverCopy(pageId, record.slot, principal);
      continue;
    }
    const kept = (await open(record))?.payload.content.pendingPicture as Partial<AutoRecoverPendingPicture> | undefined;
    if (typeof kept?.placeholder === "string" && typeof kept.data === "string" && kept.data.startsWith("data:image/")) {
      pictures.push({ placeholder: kept.placeholder, data: kept.data });
    }
  }
  return pictures;
}

/** The picture is stored beside the page (or gone from it): its bytes go. */
export function forgetAutoRecoverPendingPicture(pageId: string, id: string): Promise<void> {
  return deleteAutoRecoverCopy(pageId, `${PENDING_PICTURE_SLOT_PREFIX}${id}`);
}

/** Keep `entry` as a set-aside copy of the page; resolves to its slot. */
export async function setAsideAutoRecoverCopy(pageId: string, entry: AutoRecoverEntry): Promise<string | null> {
  assertPageKey(pageId, "autorecover-store setAsideAutoRecoverCopy");
  const principal = autoRecoverPrincipal();
  if (!principal || !pageId) return null;
  asideCounter += 1;
  const slot = `aside:${Date.now().toString(36)}-${asideCounter}`;
  const record = await seal(principal, pageId, slot, entry, Date.now()).catch(() => null);
  if (!record) return null;
  return (await put(record)) ? slot : null;
}

export async function deleteAutoRecoverCopy(pageId: string, slot: string, principal = autoRecoverPrincipal()): Promise<void> {
  if (!principal || !pageId) return;
  forgetStaleMark(principal, pageId, slot);
  if (slot === AUTORECOVER_CURRENT_SLOT) sealedBlocks.delete(pageId);
  await transact<boolean>([RECORDS], "readwrite", (transaction, done) => {
    transaction.objectStore(RECORDS).delete(recordId(principal, pageId, slot));
    done(true);
  }, false);
}

/** Sign-out: every copy and key on this browser goes. */
export function clearAutoRecoverStore(): Promise<void> {
  clearGeneration += 1;
  keys.clear();
  for (const pending of pendingWrites.values()) if (pending.timer) clearTimeout(pending.timer);
  pendingWrites.clear();
  lastChanges.clear();
  unwritten.clear();
  closingWritten.clear();
  sealedBlocks.clear();
  lastWriteAt.clear();
  cancelledThrough.clear();
  lastPutGeneration.clear();
  if (typeof window !== "undefined") {
    writeStaleMarks({});
    writeHeldMarks({});
    try {
      const storage = window.localStorage;
      const names = Array.from({ length: storage.length }, (_, index) => storage.key(index) ?? "");
      for (const key of names) {
        if (key.startsWith(CLOSING_COPY_PREFIX) || key.startsWith(CLOSING_DELTA_PREFIX) || key.startsWith(CLOSING_EDITS_PREFIX) ||
            key.startsWith(HANDOVER_KEYS_PREFIX) || key.startsWith(PREVIEW_EDITS_PREFIX) ||
            key.startsWith(KEPT_TYPING_PREFIX)) window.localStorage.removeItem(key);
      }
    } catch {
      // no storage
    }
  }
  return transact<boolean>([RECORDS, KEYS], "readwrite", (transaction, done) => {
    transaction.objectStore(RECORDS).clear();
    transaction.objectStore(KEYS).clear();
    done(true);
  }, false).then(() => undefined);
}

export function resetAutoRecoverStoreForTests(): void {
  putFailureNoted = false;
  databasePromise = null;
  keys.clear();
  pendingWrites.clear();
  writeGenerations.clear();
  inFlightWrites.clear();
  lastChanges.clear();
  unwritten.clear();
  closingWritten.clear();
  sealedBlocks.clear();
  lastWriteAt.clear();
  cancelledThrough.clear();
  lastPutGeneration.clear();
  previewEditsHeld.clear();
  closingEditsSources.clear();
  clearGeneration = 0;
}

// ── what was typed for a place that did not take it ───────────────────────












export interface AutoRecoverKeptTyping {
  /** The record among the page's (its key's last part). */
  readonly id: string;
  readonly savedAt: number;
  /** The keys (held-keys HeldKey), in the order typed. */
  readonly keys: readonly unknown[];
  /** The place pressed, as the hold named it (an island's kind, id and offset), or null. */
  readonly where: unknown;
  /** The notice's words as they stood when it was first shown, for an opening that has none set. */
  readonly words: unknown;
}
const KEPT_TYPING_PREFIX = "mrai-autorecover-kept-typing-v1:";
export const KEPT_TYPING_MAX_CHARS = 256_000;
let keptTypingCounter = 0;

/** Keeps a run of keys for the page; its id, or null when it could not be
 * kept (no account, no storage, too long): the notice then stands as before. */
export function keepAutoRecoverKeptTyping(
  pageId: string,
  entry: { keys: readonly unknown[]; where: unknown; words: unknown },
): string | null {
  if (typeof window === "undefined" || !pageId || !entry.keys.length) return null;
  const principal = autoRecoverPrincipal();
  if (!principal) return null;
  try {
    keptTypingCounter += 1;
    const id = `${TAB_ID}~${Date.now().toString(36)}~${keptTypingCounter}`;
    const record: AutoRecoverKeptTyping = { id, savedAt: Date.now(), keys: entry.keys, where: entry.where ?? null, words: entry.words ?? null };
    const text = JSON.stringify(record);
    if (text.length > KEPT_TYPING_MAX_CHARS) return null;
    window.localStorage.setItem(`${KEPT_TYPING_PREFIX}${principal}|${pageId}|${id}`, text);
    return id;
  } catch {
    return null;
  }
}

/** The runs of keys kept for the page under this account, oldest first. */
export function listAutoRecoverKeptTyping(pageId: string): AutoRecoverKeptTyping[] {
  if (typeof window === "undefined" || !pageId) return [];
  const principal = autoRecoverPrincipal();
  if (!principal) return [];
  const prefix = `${KEPT_TYPING_PREFIX}${principal}|${pageId}|`;
  const found: AutoRecoverKeptTyping[] = [];
  try {
    const storage = window.localStorage;
    const names: string[] = [];
    for (let index = 0; index < storage.length; index += 1) {
      const name = storage.key(index);
      if (name?.startsWith(prefix)) names.push(name);
    }
    const now = Date.now();
    for (const name of names) {
      let record: AutoRecoverKeptTyping | null = null;
      try { record = JSON.parse(storage.getItem(name) ?? "null") as AutoRecoverKeptTyping | null; } catch { record = null; }
      if (!record || typeof record.savedAt !== "number" || !Array.isArray(record.keys) || !record.keys.length ||
          now - record.savedAt > CLOSING_COPY_MAX_AGE_MS) {
        try { storage.removeItem(name); } catch { /* nothing kept */ }
        continue;
      }
      found.push({ ...record, id: name.slice(prefix.length) });
    }
  } catch {
    // no storage: nothing kept
  }
  return found.sort((left, right) => left.savedAt - right.savedAt);
}

/** Whether the record is still kept (another tab may have inserted or deleted it). */
export function autoRecoverKeptTypingStands(pageId: string, id: string): boolean {
  if (typeof window === "undefined" || !pageId) return false;
  const principal = autoRecoverPrincipal();
  if (!principal) return false;
  try { return window.localStorage.getItem(`${KEPT_TYPING_PREFIX}${principal}|${pageId}|${id}`) !== null; } catch { return false; }
}

/** Inserted or deleted by the author: the record goes (a copy leaves it). */
export function forgetAutoRecoverKeptTyping(pageId: string, id: string): void {
  if (typeof window === "undefined" || !pageId) return;
  const principal = autoRecoverPrincipal();
  if (!principal) return;
  try { window.localStorage.removeItem(`${KEPT_TYPING_PREFIX}${principal}|${pageId}|${id}`); } catch { /* nothing kept */ }
}
