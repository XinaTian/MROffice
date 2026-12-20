/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { readCookie } from "./cookie";
import { principalCacheKey, principalCacheKeyGeneration } from "./principal-cache-key";

const PRINCIPAL_COOKIE = "mrnote_page_cache_principal";
const DB_NAME = "mrnote-page-thumbnails-v1";
const STORE = "sources";
const MAX_RECORDS = 400;
const MAX_RECORD_BYTES = 600 * 1024;
const MAX_AGE_MS = 30 * 24 * 60 * 60 * 1_000;
const TRIM_EVERY = 24;

interface StoredThumbnail {
  id: string;
  principal: string;
  pageId: string;
  contentVersion: number;
  savedAt: number;
  iv: ArrayBuffer;
  ciphertext: ArrayBuffer;
}

let databasePromise: Promise<IDBDatabase | null> | null = null;
let writes = 0;

function principalNow(): string | null {
  if (typeof document === "undefined") return null;
  const value = readCookie(PRINCIPAL_COOKIE);
  return value && /^[0-9a-f]{64}$/u.test(value) ? value : null;
}

function openDatabase(): Promise<IDBDatabase | null> {
  if (databasePromise) return databasePromise;
  databasePromise = new Promise<IDBDatabase | null>((resolve) => {
    try {
      if (typeof indexedDB === "undefined") {
        resolve(null);
        return;
      }
      const request = indexedDB.open(DB_NAME, 1);
      request.onupgradeneeded = () => {
        const store = request.result.createObjectStore(STORE, { keyPath: "id" });
        store.createIndex("savedAt", "savedAt");
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => resolve(null);
      request.onblocked = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
  return databasePromise;
}

function done(transaction: IDBTransaction): Promise<void> {
  return new Promise((resolve) => {
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => resolve();
    transaction.onabort = () => resolve();
  });
}

function recordId(principal: string, pageId: string): string {
  return `${principal}:${pageId}`;
}

function bound(principal: string, pageId: string, version: number): Uint8Array<ArrayBuffer> {
  return new TextEncoder().encode(`page-thumbnail\n${principal}\n${pageId}\n${version}`) as Uint8Array<ArrayBuffer>;
}

/** Plain data only: what JSON gives back exactly as it was (no Map, Set, typed array, class instance or function). */
export function thumbnailSourceIsPlain(value: unknown, depth = 0): boolean {
  if (value === null) return true;
  const kind = typeof value;
  if (kind === "string" || kind === "boolean") return true;
  if (kind === "number") return Number.isFinite(value);
  if (kind !== "object" || depth > 64) return false;
  if (Array.isArray(value)) return value.every((item) => item !== undefined && thumbnailSourceIsPlain(item, depth + 1));
  const proto = Object.getPrototypeOf(value);
  if (proto !== Object.prototype && proto !== null) return false;
  return Object.values(value as Record<string, unknown>).every((item) => item === undefined || thumbnailSourceIsPlain(item, depth + 1));
}

/**
 * What was kept of this page at this version: `{ source }` (the source may be null: the page draws nothing), or
 * null when nothing is kept, it is another version's, or it cannot be opened.
 */
export async function readStoredPageThumbnail(pageId: string, contentVersion: number | undefined): Promise<{ source: unknown } | null> {
  if (!pageId || typeof contentVersion !== "number") return null;
  const principal = principalNow();
  if (!principal) return null;
  const generation = principalCacheKeyGeneration();
  try {
    const database = await openDatabase();
    if (!database) return null;
    const transaction = database.transaction(STORE, "readonly");
    const request = transaction.objectStore(STORE).get(recordId(principal, pageId));
    await done(transaction);
    const record = request.result as StoredThumbnail | undefined;
    if (!record || record.principal !== principal || record.pageId !== pageId || record.contentVersion !== contentVersion) return null;
    if (!(Date.now() - record.savedAt < MAX_AGE_MS)) return null;
    const key = await principalCacheKey(principal, "page-thumbnail");
    if (!key || principalCacheKeyGeneration() !== generation || principalNow() !== principal) return null;
    const plaintext = await globalThis.crypto.subtle.decrypt(
      { name: "AES-GCM", iv: record.iv, additionalData: bound(principal, pageId, contentVersion) },
      key,
      record.ciphertext,
    );
    const held = JSON.parse(new TextDecoder().decode(plaintext)) as { source?: unknown };
    return held && typeof held === "object" && "source" in held ? { source: held.source ?? null } : null;
  } catch {
    return null;
  }
}

/** Keep what this page's thumbnail draws at this version (replacing an older version's). */
export async function writeStoredPageThumbnail(pageId: string, contentVersion: number | undefined, source: unknown): Promise<void> {
  if (!pageId || typeof contentVersion !== "number" || !thumbnailSourceIsPlain(source)) return;
  const principal = principalNow();
  if (!principal) return;
  const generation = principalCacheKeyGeneration();
  try {
    const text = new TextEncoder().encode(JSON.stringify({ source })) as Uint8Array<ArrayBuffer>;
    if (text.byteLength > MAX_RECORD_BYTES) return;
    const subtle = globalThis.crypto?.subtle;
    if (!subtle) return;
    const key = await principalCacheKey(principal, "page-thumbnail", { create: true });
    if (!key) return;
    const iv = globalThis.crypto.getRandomValues(new Uint8Array(12));
    const ciphertext = await subtle.encrypt({ name: "AES-GCM", iv, additionalData: bound(principal, pageId, contentVersion) }, key, text);
    // (a logout or another account meanwhile: nothing of this account is written after it)
    if (principalCacheKeyGeneration() !== generation || principalNow() !== principal) return;
    const database = await openDatabase();
    if (!database) return;
    const record: StoredThumbnail = { id: recordId(principal, pageId), principal, pageId, contentVersion, savedAt: Date.now(), iv: iv.buffer, ciphertext };
    const transaction = database.transaction(STORE, "readwrite");
    transaction.objectStore(STORE).put(record);
    await done(transaction);
    writes += 1;
    if (writes % TRIM_EVERY === 1) await trim(database, principal);
  } catch {
    // not kept: made again next time
  }
}

/** Another account's records, the expired, and the oldest past `MAX_RECORDS` go. */
async function trim(database: IDBDatabase, principal: string): Promise<void> {
  try {
    const transaction = database.transaction(STORE, "readwrite");
    const store = transaction.objectStore(STORE);
    const now = Date.now();
    let kept = 0;
    // newest first: what is past the bound is the oldest
    const walk = store.index("savedAt").openCursor(null, "prev");
    walk.onsuccess = () => {
      const cursor = walk.result;
      if (!cursor) return;
      const record = cursor.value as StoredThumbnail;
      if (record.principal !== principal || !(now - record.savedAt < MAX_AGE_MS) || kept >= MAX_RECORDS) cursor.delete();
      else kept += 1;
      cursor.continue();
    };
    await done(transaction);
  } catch {
    // tried again at a later write
  }
}

/** Logout and session expiry: nothing kept is left (its key is cleared beside it, lib/auth-state). */
export function clearStoredPageThumbnails(): void {
  void (async () => {
    try {
      const database = await openDatabase();
      if (!database) return;
      const transaction = database.transaction(STORE, "readwrite");
      transaction.objectStore(STORE).clear();
      await done(transaction);
    } catch {
      // its key is gone all the same
    }
  })();
}

export function resetStoredPageThumbnailsForTests(): void {
  databasePromise = null;
  writes = 0;
}
