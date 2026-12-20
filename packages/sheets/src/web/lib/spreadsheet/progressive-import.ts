/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A large workbook opened from its sheets' first rows while the rest is read
 * (the API's xlsx_progressive_import). The first part's tile manifest says
 * which sheets are cut and how many of their rows are read
 * (`manifest.progressiveImport = {sheets: {id: {rowsReady, rowsTotal}}, failed?}`),
 * and the page body says the same (`content.tiledWorkbook.loading`).
 *
 * `rowsReady` is the last read row's number (1-based): a 0-based row at or
 * past it is still on its way. Only cut sheets are listed; every other sheet
 * is whole. While any is listed the server keeps the workbook's whole-workbook
 * operations (a body save, an export, a sort, a line edit, ...) and refuses
 * them with 409 `workbook_still_loading`; the cells of the read rows are
 * edited as in any tiled workbook. When the whole read ends the page holds a
 * new tile set (`manifest.tileSetId`, its revisions counted afresh) and a body
 * with no `loading`.
 */

import { isApiRequestError } from "@mrnote/core/web/lib/api.ts";
import { PAGE_REMOTE_SAVED_EVENT } from "@mrnote/core/web/lib/notebook-events.ts";

export interface ProgressiveSheet {
  rowsReady: number;
  rowsTotal: number;
}

export interface ProgressiveImport {
  sheets: Readonly<Record<string, ProgressiveSheet>>;
  /** The whole read failed (the server reads it again at the next open). */
  failed?: string;
}

export const WORKBOOK_STILL_LOADING = "workbook_still_loading";

function sheetsOf(raw: unknown): Record<string, ProgressiveSheet> | null {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const out: Record<string, ProgressiveSheet> = {};
  for (const [id, entry] of Object.entries(raw as Record<string, unknown>)) {
    if (!entry || typeof entry !== "object") continue;
    const ready = Number((entry as { rowsReady?: unknown }).rowsReady);
    const total = Number((entry as { rowsTotal?: unknown }).rowsTotal);
    if (!Number.isFinite(ready) || ready < 0) continue;
    out[id] = {
      rowsReady: Math.floor(ready),
      rowsTotal: Math.max(Math.floor(ready), Number.isFinite(total) ? Math.floor(total) : 0),
    };
  }
  return Object.keys(out).length ? out : null;
}

/** What a tile manifest says is still loading, or null (the workbook is whole). */
export function progressiveImportOf(manifest: unknown): ProgressiveImport | null {
  if (!manifest || typeof manifest !== "object") return null;
  const marker = (manifest as { progressiveImport?: unknown }).progressiveImport;
  if (!marker || typeof marker !== "object") return null;
  const sheets = sheetsOf((marker as { sheets?: unknown }).sheets);
  if (!sheets) return null;
  const failed = (marker as { failed?: unknown }).failed;
  return { sheets, ...(typeof failed === "string" && failed ? { failed } : {}) };
}

/** What a page body's tiled marker says is still loading, or null. */
export function progressiveImportOfBody(content: unknown): ProgressiveImport | null {
  if (!content || typeof content !== "object") return null;
  const marker = (content as { tiledWorkbook?: unknown }).tiledWorkbook;
  if (!marker || typeof marker !== "object") return null;
  const sheets = sheetsOf((marker as { loading?: unknown }).loading);
  return sheets ? { sheets } : null;
}

/** The tile set a manifest is of (null when it does not say). */
export function tileSetIdOf(manifest: unknown): string | null {
  const id = manifest && typeof manifest === "object" ? (manifest as { tileSetId?: unknown }).tileSetId : null;
  return typeof id === "string" && id ? id : null;
}

/** Whether a 0-based row of a sheet is not read yet. */
export function rowStillLoading(state: ProgressiveImport | null | undefined, sheetId: string, row: number): boolean {
  const sheet = state?.sheets[sheetId];
  return sheet !== undefined && row >= sheet.rowsReady;
}

/** The rows still on their way, every sheet's together. */
export function rowsStillToCome(state: ProgressiveImport | null | undefined): number {
  if (!state) return 0;
  let rows = 0;
  for (const sheet of Object.values(state.sheets)) rows += Math.max(0, sheet.rowsTotal - sheet.rowsReady);
  return rows;
}

/** The server refused because the workbook is read only in part. */
export function isWorkbookStillLoadingError(error: unknown): boolean {
  if (isApiRequestError(error)) return error.code === WORKBOOK_STILL_LOADING;
  return Boolean(error && typeof error === "object" && (error as { code?: unknown }).code === WORKBOOK_STILL_LOADING);
}

/**
 * Whether a manifest read while the window showed a first part (of tile set
 * `shownTileSetId`) is the whole workbook's: it says nothing is loading, or it
 * is another tile set.
 */
export function wholeWorkbookArrived(shownTileSetId: string | null, manifest: unknown): boolean {
  if (!progressiveImportOf(manifest)) return true;
  const now = tileSetIdOf(manifest);
  return shownTileSetId !== null && now !== null && now !== shownTileSetId;
}

/** How often a window showing a first part asks whether the whole read landed. */
export const WHOLE_READ_CHECK_EVERY_MS = 4_000;











export function watchWholeRead(pageId: () => string | null, check: () => void, everyMs = WHOLE_READ_CHECK_EVERY_MS): () => void {
  const onSaved = (event: Event) => {
    const detail = (event as CustomEvent<{ pageId?: string; allPages?: boolean }>).detail;
    const id = pageId();
    if (id !== null && (detail?.allPages === true || detail?.pageId === id)) check();
  };
  const timer = setInterval(check, everyMs);
  if (typeof window !== "undefined") window.addEventListener(PAGE_REMOTE_SAVED_EVENT, onSaved);
  return () => {
    clearInterval(timer);
    if (typeof window !== "undefined") window.removeEventListener(PAGE_REMOTE_SAVED_EVENT, onSaved);
  };
}

type CellsLike = Readonly<Record<string, unknown>>;
interface SheetLike {
  id: string;
  cells: CellsLike;
  [key: string]: unknown;
}

/**
 * Why a commit of one sheet cannot be kept while the workbook loads, or null
 * when it can: only cells may change, each in a read row (`rows`) and each one
 * the tiles take (`bodyOwns` false for the cell written), for those go to the tiles and are written
 * over the whole read when it ends. Anything else is the body's, whose save the
 * server refuses until then (`workbook`). `changedKeys`: the cells the commit
 * is known to have written, when known.
 */
export function loadingCommitRefusal(
  before: SheetLike,
  after: SheetLike,
  state: ProgressiveImport | null | undefined,
  bodyOwns: (key: string, cell: unknown) => boolean,
  changedKeys?: readonly string[] | null,
): "rows" | "workbook" | null {
  if (!state) return null;
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
    if (key === "cells") continue;
    const was = before[key];
    const now = after[key];
    if (was === now) continue;
    if (JSON.stringify(was ?? null) !== JSON.stringify(now ?? null)) return "workbook";
  }
  if (before.cells === after.cells) return null;
  const keys = changedKeys ?? [...new Set([...Object.keys(before.cells), ...Object.keys(after.cells)])];
  let refusal: "rows" | "workbook" | null = null;
  for (const key of keys) {
    if (before.cells[key] === after.cells[key]) continue;
    const row = Number(key.slice(0, key.indexOf(":")));
    if (rowStillLoading(state, after.id, row)) refusal = "rows";
    else if (bodyOwns(key, after.cells[key])) return "workbook";
  }
  return refusal;
}
