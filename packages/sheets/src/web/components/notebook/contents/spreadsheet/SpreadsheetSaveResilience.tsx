"use client";





















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { API_REACHABLE_AGAIN_EVENT } from "@mrnote/core/web/lib/api-reachability.ts";
import { reloadPage } from "@mrnote/core/web/lib/reload-reason.ts";
import { applyWorkbookEdits, closingEditsSentRecently, isWorkbookClosingEdits, typedCellKeys, typedCellsMissingFromPage, workbookClosingEdits } from "../../../../lib/spreadsheet/workbook-closing-edits";
import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";

import ConfirmDialog from "@mrnote/core/web/components/ui/ConfirmDialog.tsx";
import ImportRepairDialog from "@mrnote/core/web/components/notebook/contents/ImportRepairDialog.tsx";
import WindowNotice from "@mrnote/core/web/components/notebook/WindowNotice.tsx";
import noticeStyles from "@mrnote/core/web/components/notebook/DocumentIssueNotice.module.css";
import styles from "@mrnote/core/web/components/notebook/WindowNotice.module.css";
import sheetNoticeStyles from "./SpreadsheetSaveResilience.module.css";
import { useRegisterWindowSaveActions } from "@mrnote/core/web/components/notebook/WindowCloseGuard.tsx";
import { toast } from "@mrnote/core/web/hooks/use-toast.ts";
import type { PageDocumentDraft, PageSaveStatus } from "@mrnote/core/web/hooks/useAutosavedPageDocument.ts";
import {
  AUTH_SESSION_HELD_EVENT,
  AUTH_SESSION_RESTORED_EVENT,
  isAuthSessionHeld,
  registerUnsavedWorkHold,
} from "@mrnote/core/web/lib/api.ts";
import {
  AUTORECOVER_WRITE_DELAY_MS,
  autoRecoverPrincipal,
  autoRecoverTabId,
  clearCurrentAutoRecover,
  deleteAutoRecoverCopy,
  flushAutoRecoverWrites,
  isCurrentAutoRecoverSlot,
  listAutoRecoverCopies,
  noteAutoRecoverChange,
  setAsideAutoRecoverCopy,
  type AutoRecoverCopy,
  type AutoRecoverReason,
} from "@mrnote/core/web/lib/autorecover-store.ts";
import { dispatchNotebookPagesChanged } from "@mrnote/core/web/lib/notebook-events.ts";
import { getPage, type PageItem } from "@mrnote/core/web/lib/notebook-sdk.ts";
import { openReauthWindow, reauthLoginUrl, watchSessionRestore } from "@mrnote/core/web/lib/session-reauth.ts";
import { saveWorkbookCopyToNotebook } from "../../../../lib/spreadsheet/save-copy-to-notebook";
import { downloadUnsavedWorkbookCopy, safeWorkbookFileName } from "../../../../lib/spreadsheet/unsaved-copy";
import type { TiledSheets } from "../../../../lib/spreadsheet/tiled-sheets";
import { columnName } from "../../../../lib/spreadsheet/tiled-workbook";
import { cellDraftCopyOutcome, cellDraftOwed, cellsPutBack, createHeldEntryCopies, dismissCellDraftOffer, HELD_ENTRIES_KEPT_PREFIX, heldEntryHasCopy, isSpreadsheetCellDraftCopy, keepHeldEntriesNow, queueCellDraftOffer, readHeldEntriesKept, runOffKeyPath, type SpreadsheetCellDraftCopy, type SpreadsheetCellDraftOutcome } from "../../../../lib/spreadsheet/cell-draft-copy";
import { importRepairHeadlineIn, readImportRepairs } from "@mrnote/core/web/lib/import-repairs.ts";
import type { PageExportLastGoodCopy } from "@mrnote/core/web/lib/page-export.ts";
import { pageInterfaceLocale } from "@mrnote/core/web/lib/i18n/content-locale.ts";

export { downloadLastGoodCopy, preferredLastGoodCopy } from "@mrnote/core/web/lib/page-export-last-good.ts";

export function lastGoodCopyLabel(copy: PageExportLastGoodCopy, t: (key: string, values?: Record<string, string | number>) => string): string {
  let time = "";
  try {
    time = copy.createdAt
      ? new Intl.DateTimeFormat(pageInterfaceLocale(), { dateStyle: "medium", timeStyle: "short" }).format(new Date(copy.createdAt))
      : "";
  } catch {
    time = copy.createdAt ?? "";
  }
  return t(copy.kind === "original"
    ? "spreadsheet.saveResilience.lastGood.downloadOriginal"
    : "spreadsheet.saveResilience.lastGood.download", { time });
}

type Translate = (key: string, values?: Record<string, string | number>) => string;

/** What of the autosave result this adapter reads (the optional members are
 * the hook's additive inspections). */
export interface SpreadsheetResilienceAutosave {
  page: PageItem | null;
  loading: boolean;
  error: string | null;
  saveStatus: PageSaveStatus;
  isDirty: boolean;
  hasConflict: boolean;
  readOnly: boolean;
  isCachedPreview?: boolean;
  isLocalAuthorityPending?: boolean;
  getLastSaveFailureCode?: () => string | null;
  getLastSaveFailureStatus?: () => number | null;
  isLastSaveFailureRetryable?: () => boolean;
  readSettledSave?: () => unknown;
  /** Catching up with a page another window saved (its edits go onto it). */
  workbookCatchingUp?: boolean;
  retrySave: () => Promise<PageItem | null>;
  saveNow: () => Promise<PageItem | null>;
  discardLocalAndReload: () => Promise<unknown> | unknown;
  overwriteRemote: () => Promise<unknown> | unknown;
  saveConflictAsCopy: () => Promise<unknown> | unknown;
}

/** 409 codes that refuse this save without a remote update (see the hook's
 * `nonConflictRefusalCodes`). */
export const SPREADSHEET_NON_CONFLICT_REFUSAL_CODES = Object.freeze([
  "workbook_blocked",
  "canonical_receipt_required",
  "page_authority_changed",
  "workbook_not_active",
  "activation_not_ready",
  "materializer_incomplete",
  "snapshot_storage_corrupt",
]);

export interface SpreadsheetSaveFailureText {
  /** The catalog key of the reason (spreadsheet.saveResilience.failure.*). */
  key: string;
  /** Saving is retried by itself; the notice does not need to open. */
  transient: boolean;
}

/** The reason a save was refused, from its HTTP status and error code. */
export function describeSpreadsheetSaveFailure(input: {
  status: number | null;
  code: string | null;
  offline?: boolean;
}): SpreadsheetSaveFailureText {
  const { status, code } = input;
  const byCode: Record<string, SpreadsheetSaveFailureText> = {
    workbook_blocked: { key: "workbookBlocked", transient: false },
    canonical_receipt_required: { key: "refreshRequired", transient: false },
    page_authority_changed: { key: "pageMoved", transient: false },
    workbook_not_active: { key: "notReady", transient: true },
    activation_not_ready: { key: "notReady", transient: true },
    materializer_incomplete: { key: "notReady", transient: true },
    snapshot_storage_corrupt: { key: "storageCorrupt", transient: false },
    empty_content_overwrite: { key: "emptyRefused", transient: false },
    materializer_source_conflict: { key: "remoteChanged", transient: false },
    // Another member typing on in the rows a sort writes (tiled-sheets SORT_RANGE_REFUSALS): retried.
    workbook_sort_range_written: { key: "sortRangeBusy", transient: true },
    // A large workbook's sheet not read yet (its import's first part read the
    // sheet it opens on): the cells stay in the window, sent again by
    // themselves, and land when the whole read is in (the switch to it saves
    // what the window holds).
    workbook_still_loading: { key: "stillLoading", transient: true },
  };
  if (code && byCode[code]) return byCode[code];
  if (code && code.endsWith("_too_large")) return { key: "tooLarge", transient: false };
  if (input.offline || status === 0) return { key: "offline", transient: true };
  if (status === 403) return { key: "forbidden", transient: false };
  if (status === 404 || status === 410) return { key: "notFound", transient: false };
  if (status === 413) return { key: "tooLarge", transient: false };
  if (status === 402) return { key: "planLimit", transient: false };
  if (status === 408) return { key: "timeout", transient: true };
  if (status === 429) return { key: "busy", transient: true };
  if (status === 400 || status === 422) return { key: "invalid", transient: false };
  if (status !== null && status >= 500) return { key: "server", transient: true };
  // No answer of the server to read (a shared workbook's live rooms holding
  // the save): the save machinery's own sentence says why.
  if (status === null) return { key: "held", transient: true };
  return { key: "generic", transient: false };
}

const DERIVED_KEYS = new Set(["display", "chartValueCache", "activeSheetId"]);

/** A workbook body without what the window derives on its own (display
 * caches, the active tab), keys sorted: two bodies with the same authored
 * content give the same text. */
export function workbookContentFingerprint(value: unknown): string {
  const walk = (item: unknown): unknown => {
    if (Array.isArray(item)) return item.map(walk);
    if (!item || typeof item !== "object") return item;
    const out: Record<string, unknown> = {};
    for (const key of Object.keys(item as Record<string, unknown>).sort()) {
      if (DERIVED_KEYS.has(key)) continue;
      const member = (item as Record<string, unknown>)[key];
      if (member === undefined) continue;
      out[key] = walk(member);
    }
    return out;
  };
  return JSON.stringify(walk(value));
}

interface KeptCopy {
  content: Record<string, unknown>;
  title: string;
  savedAt: number;
  reason: AutoRecoverReason;
  slot: string | null;
}

interface RecoveryState {
  copies: AutoRecoverCopy[];
  /** Opened by itself (a copy differing from the window was found). */
  autoOpen: boolean;
  /** Bumped to reopen the notice. */
  nonce: number;
  






  passive?: boolean;
}

export interface SpreadsheetSaveResilienceOptions {
  pageId: string;
  enabled: boolean;
  windowId?: string;
  title: string;
  autosave: SpreadsheetResilienceAutosave;
  tiled: () => TiledSheets | null;
  /** The window's workbook as it would be saved now, or null. */
  readCurrentContent: () => Promise<Record<string, unknown> | null>;
  /** Show this body in the window and queue it as an ordinary edit. */
  applyRecoveredContent: (content: Record<string, unknown>, extra: Record<string, unknown> | undefined) => void;
  

  cellDraft?: () => SpreadsheetCellDraftCopy | null;
  t: Translate;
}

export function useSpreadsheetSaveResilience(options: SpreadsheetSaveResilienceOptions) {
  const { pageId, enabled, windowId, autosave, t } = options;
  const optionsRef = useRef(options);
  optionsRef.current = options;
  const lastContentRef = useRef<Record<string, unknown> | null>(null);
  const [recoveryChecked, setRecoveryChecked] = useState(false);
  const recoveryCheckedRef = useRef(false);
  const initialReadRef = useRef<Promise<AutoRecoverCopy[]> | null>(null);
  const [recovery, setRecovery] = useState<RecoveryState | null>(null);
  const [keptCopy, setKeptCopy] = useState<KeptCopy | null>(null);
  const [sessionHeld, setSessionHeld] = useState(false);
  const [accountChanged, setAccountChanged] = useState(false);
  const heldPrincipalRef = useRef<string | null>(null);
  const [tiledFailure, setTiledFailure] = useState<{ message: string; status: number | null; code: string | null; attempt: number } | null>(null);
  const [busy, setBusy] = useState(false);
  const [online, setOnline] = useState(() => typeof navigator === "undefined" ? true : navigator.onLine !== false);
  const statusRef = useRef({ saveStatus: autosave.saveStatus, isDirty: autosave.isDirty, hasConflict: autosave.hasConflict });
  statusRef.current = { saveStatus: autosave.saveStatus, isDirty: autosave.isDirty, hasConflict: autosave.hasConflict };

  const tiledPending = () => Boolean(optionsRef.current.tiled()?.hasPendingEdits);
  const holdsUnsaved = useCallback(() => {
    const status = statusRef.current;
    return status.saveStatus !== "saved" || status.isDirty || status.hasConflict || tiledPending();
  }, []);

  // ── AutoRecover: note every change ───────────────────────────────────────
  // A tiled workbook's save of its edits on its way: the copy waits for it.
  const tiledSaving = useCallback(() => optionsRef.current.tiled()?.saving === true, []);
  const buildEntry = useCallback(() => {
    const page = optionsRef.current.autosave.page;
    let cellDraft: SpreadsheetCellDraftCopy | null = null;
    try { cellDraft = optionsRef.current.cellDraft?.() ?? null; } catch { cellDraft = null; }
    // An entry typed on a page with nothing else unsaved: the copy is that
    
    const content = lastContentRef.current ??
      (cellDraft && page?.content_json ? page.content_json as Record<string, unknown> : null);
    if (!content) return null;
    const tiledEdits = optionsRef.current.tiled()?.pendingSnapshot() ?? null;
    // What was typed, by the cell, against the page it was typed on: kept on a
    // page another window has saved since, only these cells go in, not the whole
    // copy over the other window's work.
    const base = unsavedBaseRef.current ??
      (page?.content_json ? { content: page.content_json, version: page.content_version ?? 0 } : null);
    const cellEdits = base ? workbookClosingEdits(base.content, content, base.version) : null;
    const extra = { ...(tiledEdits ? { tiledEdits } : {}), ...(cellEdits ? { cellEdits } : {}), ...(cellDraft ? { cellDraft } : {}) };
    return {
      payload: {
        content,
        title: optionsRef.current.title,
        ...(Object.keys(extra).length ? { extra } : {}),
      },
      baseContentVersion: optionsRef.current.autosave.page?.content_version ?? 0,
      reason: "unsaved" as const,
    };
  }, []);
  // The page as it stood when the edits not yet saved began.
  const unsavedBaseRef = useRef<{ content: unknown; version: number } | null>(null);
  // The cells this window typed itself since then, by sheet index: what each
  // draft changed over the document the window had just before it (`roomBefore`:
  // its earlier drafts and the collaborators' changes it received). A cell a
  // collaborator changed and changed back is in the window's drafts but is not
  // its typing: counted as typed, it read as lost and the recovery prompt
  
  // not known (a draft without that document, or a sheet added / moved), and
  // every cell that differs from the base counts, as before.
  const typedCellsRef = useRef<Map<number, Set<string>> | null>(new Map());
  const noteContent = useCallback((content: Record<string, unknown> | undefined | null, roomBefore?: Record<string, unknown> | null) => {
    if (!enabled || !pageId) return;
    if (content) {
      if (!unsavedBaseRef.current) typedCellsRef.current = new Map();
      const typedNow = roomBefore ? typedCellKeys(roomBefore, content) : null;
      if (!typedNow) typedCellsRef.current = null;
      else if (typedCellsRef.current) {
        for (const [index, keys] of typedNow) {
          const held = typedCellsRef.current.get(index);
          if (held) keys.forEach((key) => held.add(key));
          else typedCellsRef.current.set(index, keys);
        }
      }
      lastContentRef.current = content;
      const page = optionsRef.current.autosave.page;
      unsavedBaseRef.current ??= page?.content_json
        ? { content: page.content_json, version: page.content_version ?? 0 }
        : null;
    }
    // Nothing is written over the copies of an earlier session before they
    // were read (the read sets them aside first, then writes this change).
    const reading = initialReadRef.current;
    if (!reading) return;
    void reading.then(() => noteAutoRecoverChange(pageId, buildEntry, tiledSaving));
  }, [buildEntry, enabled, pageId, tiledSaving]);
  
  // keystroke, never in it (runOffKeyPath); the copy's write itself waits
  // AUTORECOVER_WRITE_DELAY_MS. An entry ended with nothing else unsaved
  // leaves no copy.
  const noteCellDraftNow = useCallback(() => {
    if (!enabled || !pageId) return;
    let open: SpreadsheetCellDraftCopy | null = null;
    try { open = optionsRef.current.cellDraft?.() ?? null; } catch { open = null; }
    if (!open && !lastContentRef.current && statusRef.current.saveStatus === "saved" && !statusRef.current.isDirty) {
      clearCurrentAutoRecover(pageId);
      return;
    }
    noteContent(null);
  }, [enabled, noteContent, pageId]);
  const noteCellDraft = useCallback(() => runOffKeyPath(noteCellDraftNow), [noteCellDraftNow]);
  
  // several entries owed at once took each other's place.
  const [cellDraftOffers, setCellDraftOffers] = useState<Array<{
    slot: string;
    outcome: Exclude<SpreadsheetCellDraftOutcome, { kind: "saved" }>;
     
    lineEditRefused?: boolean;
    

    currentUnread?: boolean;
  }>>([]);
  const cellDraftOffer = cellDraftOffers[0] ?? null;
  type CellDraftOffer = (typeof cellDraftOffers)[number];
  const offerCellDraft = useCallback((offer: CellDraftOffer) => {
    setCellDraftOffers((queue) => queueCellDraftOffer(queue, offer));
  }, []);
  /** The offer of `draft` is answered (null: the one shown); the next shows. */
  const setCellDraftOffer = useCallback((answered: SpreadsheetCellDraftCopy | null) => {
    setCellDraftOffers((queue) => (answered ? dismissCellDraftOffer(queue, answered) : queue.slice(1)));
  }, []);
  // Cells this browser's copy put back on opening (the server did not have
  
  const [cellsPutBackNotice, setCellsPutBackNotice] = useState<string[] | null>(null);
  // The page as the server gave it when this window opened, before anything
  // this browser kept was put back into it.
  const openedPageRef = useRef<{ pageId: string; content: unknown } | null>(null);
  if (enabled && autosave.page && !autosave.isCachedPreview && openedPageRef.current?.pageId !== pageId) {
    openedPageRef.current = { pageId, content: autosave.page.content_json };
  }
  const noteDraft = useCallback((draft: PageDocumentDraft | undefined, roomBefore?: Record<string, unknown> | null) => {
    if (draft?.content_json && typeof draft.content_json === "object") {
      noteContent(draft.content_json as Record<string, unknown>, roomBefore);
    }
  }, [noteContent]);

  // Open: read this account's copies of the page once (the comparison below
  // decides whether each is offered or forgotten).
  useEffect(() => {
    if (!enabled || !pageId) return;
    let cancelled = false;
    // Another tab's copy is listed only once that tab is closed (its
    // window was still saving its own edits otherwise).
    const reading = listAutoRecoverCopies(pageId).catch(() => [] as AutoRecoverCopy[]);
    initialReadRef.current = reading;
    void reading.then(() => {
      if (cancelled) return;
      // A change made while the copies were read is written now.
      if (lastContentRef.current && statusRef.current.saveStatus !== "saved") noteAutoRecoverChange(pageId, buildEntry, tiledSaving);
    });
    return () => {
      cancelled = true;
      if (initialReadRef.current === reading) initialReadRef.current = null;
      recoveryCheckedRef.current = false;
    };
  }, [buildEntry, enabled, pageId, tiledSaving]);

  // Once the page is loaded and settled (the session draft and the rooms'
  // replay restored what they hold), compare: a copy equal to the window is
  // already back and is forgotten; a different one is offered.
  const ready = enabled && !autosave.loading && Boolean(autosave.page) && !autosave.isCachedPreview &&
    !autosave.isLocalAuthorityPending;
  useEffect(() => {
    if (!ready || recoveryCheckedRef.current) return;
    const reading = initialReadRef.current;
    if (!reading) return;
    let cancelled = false;
    void (async () => {
      let copies = await reading;
      
      // keepHeldEntriesNow) is made a copy of its own first, unless the tab
      // lived to write one, and is then offered as any other.
      const principal = autoRecoverPrincipal();
      const page = optionsRef.current.autosave.page;
      const storage = (() => { try { return window.localStorage; } catch { return null; } })();
      if (principal && page?.content_json) {
        let adopted = false;
        // A closing tab that went on writing copies as its page went (each
        // copy written is struck from its record) leaves the copies listed
        // above short of what the record no longer names: with a record
        // read at all, the copies are listed again.
        let sawRecord = false;
        for (const record of readHeldEntriesKept(storage, `${HELD_ENTRIES_KEPT_PREFIX}${principal}|${pageId}|`)) {
          // This tab's own record is its live hold's, not a closed tab's.
          if (record.name.endsWith(`|${autoRecoverTabId()}`)) continue;
          sawRecord = true;
          let all = true;
          for (const draft of record.drafts) {
            if (heldEntryHasCopy(draft, copies.map((copy) => copy.payload.extra?.cellDraft))) continue;
            const slot = await setAsideAutoRecoverCopy(pageId, {
              payload: { content: page.content_json as Record<string, unknown>, title: optionsRef.current.title, extra: { cellDraft: draft } },
              baseContentVersion: page.content_version ?? 0,
              reason: "unsaved",
            }).catch(() => null);
            if (slot) adopted = true;
            else all = false;
          }
          if (all) keepHeldEntriesNow(storage, record.name, []);
        }
        if (cancelled) return;
        if (adopted || sawRecord) copies = await listAutoRecoverCopies(pageId).catch(() => copies);
      }
      // No copy kept: nothing to compare, and reading the workbook to compare
      // with would build its whole content and start its calculation in the
      
      if (copies.length === 0) {
        if (cancelled) return;
        recoveryCheckedRef.current = true;
        setRecoveryChecked(true);
        return;
      }
      // Up to ~10 s for the window to settle (its first save confirmed).
      for (let waited = 0; waited < 10_000; waited += 500) {
        if (cancelled) return;
        const view = optionsRef.current.autosave;
        if (view.saveStatus === "saved" && !view.isDirty && (!view.readSettledSave || view.readSettledSave() !== null)) break;
        await new Promise((resolve) => window.setTimeout(resolve, 500));
      }
      if (cancelled) return;
      let offered: AutoRecoverCopy[] = [];
      let differs = false;
      let draftOffers: Array<{ slot: string; outcome: Exclude<SpreadsheetCellDraftOutcome, { kind: "saved" }> }> = [];
      let putBack: string[] = [];
      const opened = openedPageRef.current?.pageId === pageId ? openedPageRef.current.content : null;
      // A window that closed while its rooms prepared sent these edits to be saved:
      // this one follows that save soon. Only what is still different then is offered.
      for (;;) {
        let current: Record<string, unknown> | null = null;
        try {
          current = await optionsRef.current.readCurrentContent();
        } catch {
          current = null;
        }
        if (cancelled) return;
        current ??= lastContentRef.current ??
          (optionsRef.current.autosave.page?.content_json as Record<string, unknown> | undefined) ?? null;
        const shown = current ? workbookContentFingerprint(current) : null;
        offered = [];
        differs = false;
        draftOffers = [];
        putBack = [];
        for (const copy of copies) {
          const wasCurrent = isCurrentAutoRecoverSlot(copy.slot);
          const hasTiledEdits = Boolean(copy.payload.extra?.tiledEdits);
          
          // the page has it now: offered back, or both shown to choose from.
          const keptDraft = copy.payload.extra?.cellDraft;
          const outcome = current && isSpreadsheetCellDraftCopy(keptDraft) ? cellDraftCopyOutcome(keptDraft, current) : null;
          // Any entry the page does not hold as typed is shown before its copy
          // can go: a cell the page as read does not have (its sheet not in
          // the body, a tiled sheet's cells not read yet) is offered back, not
          
          const draftOpen = cellDraftOwed(outcome);
          if (cellDraftOwed(outcome)) draftOffers.push({ slot: copy.slot, outcome });
          const same = shown !== null && !hasTiledEdits && workbookContentFingerprint(copy.payload.content) === shown;
          if (same && !draftOpen) putBack.push(...cellsPutBack(copy.payload.extra, opened, current));
          if (same && draftOpen) continue;
          if (same) {
            void deleteAutoRecoverCopy(pageId, copy.slot);
            continue;
          }
          offered.push(copy);
          // Typing the window could not place (its line was gone) is said at
          // once, as when it was set aside.
          if (wasCurrent || copy.reason === "not-applied") differs = true;
        }
        if (offered.length === 0 || !closingEditsSentRecently(pageId)) break;
        await new Promise((resolve) => window.setTimeout(resolve, 3_000));
        if (cancelled) return;
      }
      recoveryCheckedRef.current = true;
      setRecoveryChecked(true);
      // In the corner, as Excel's Document Recovery pane is beside the workbook:
      // held as a dialog it made the window inert under the other reports
      
      if (offered.length) setRecovery({ copies: offered, autoOpen: differs, nonce: 0, passive: true });
      for (const offer of draftOffers) offerCellDraft(offer);
      if (putBack.length) setCellsPutBackNotice([...new Set(putBack)]);
    })();
    return () => { cancelled = true; };
  }, [offerCellDraft, pageId, ready]);

  // The rooms' own replay (edits a closed tab queued for them) can land after
  // the first comparison: while copies are offered, they are compared again
  // for a minute, and one the window now shows is forgotten (never offered
  // twice for what came back by itself).
  const offeredCount = recovery?.copies.length ?? 0;
  useEffect(() => {
    if (!enabled || offeredCount === 0) return;
    let cancelled = false;
    void (async () => {
      for (let round = 0; round < 20 && !cancelled; round += 1) {
        await new Promise((resolve) => window.setTimeout(resolve, 3_000));
        if (cancelled) return;
        let current: Record<string, unknown> | null = null;
        try {
          current = await optionsRef.current.readCurrentContent();
        } catch {
          current = null;
        }
        if (!current || cancelled) continue;
        const shown = workbookContentFingerprint(current);
        const opened = openedPageRef.current?.pageId === pageId ? openedPageRef.current.content : null;
        setRecovery((state) => {
          if (!state) return state;
          const putBack: string[] = [];
          const kept = state.copies.filter((copy) => {
            const same = !copy.payload.extra?.tiledEdits && workbookContentFingerprint(copy.payload.content) === shown;
            if (same) {
              void deleteAutoRecoverCopy(pageId, copy.slot);
              // Came back by itself (the rooms' replay of what this browser
              
              putBack.push(...cellsPutBack(copy.payload.extra, opened, current));
            }
            return !same;
          });
          if (putBack.length) {
            queueMicrotask(() => setCellsPutBackNotice((previous) => [...new Set([...(previous ?? []), ...putBack])]));
          }
          if (kept.length === state.copies.length) return state;
          return kept.length ? { ...state, copies: kept } : null;
        });
      }
    })();
    return () => { cancelled = true; };
  }, [enabled, offeredCount, pageId]);

  // Everything confirmed by the server: the current copy is forgotten.
  const settled = autosave.saveStatus === "saved" && !autosave.isDirty && !autosave.hasConflict;
  const livePageRef = useRef(pageId);
  livePageRef.current = pageId;
  useEffect(() => {
    if (!enabled || !recoveryChecked || !settled) return;
    if (tiledPending()) return;
    const readSettled = optionsRef.current.autosave.readSettledSave;
    const settledSave = readSettled ? readSettled() : undefined;
    if (readSettled && !settledSave) return;
    // "Saved" can also mean the view was replaced by the server's page while its
    // edits were still waiting (a generation another window's save replaced). Then
    // this copy is the only place they are: it is kept and offered, not forgotten.
    const typedSince = unsavedBaseRef.current;
    unsavedBaseRef.current = null;
    const typedCells = typedCellsRef.current;
    typedCellsRef.current = new Map();
    const typed = lastContentRef.current;
    const missingFrom = (page: unknown) => Boolean(typedSince && typed &&
      typedCellsMissingFromPage(typedSince.content, typed, page, typedCells));
    if (!missingFrom(optionsRef.current.autosave.page?.content_json)) {
      
      let open: SpreadsheetCellDraftCopy | null = null;
      try { open = optionsRef.current.cellDraft?.() ?? null; } catch { open = null; }
      if (open) noteContent(null);
      else clearCurrentAutoRecover(pageId);
      return;
    }
    // The view is not the server's page: it can still stand at a page from before
    // this window's own save landed (replaced by a delivery that went ahead of
    // it) while "saved" already answers that save. Read as lost, a card moved on
    // a board in one window opened Document Recovery over a page that held the
    
    // decides: the body it returned for the settled version, else the page read
    // again; the copy is offered only when the typing is not there either (or the
    // server cannot be read: kept, never dropped on a guess).
    const pageAtCheck = pageId;
    void (async () => {
      const settledBody = (settledSave as { content?: unknown } | undefined)?.content;
      let held = settledBody && !missingFrom(settledBody) ? settledBody : null;
      if (!held) {
        try {
          const read = await getPage(pageAtCheck);
          if (read?.id === pageAtCheck && read.content_json && !missingFrom(read.content_json)) held = read.content_json;
        } catch {
          held = null;
        }
      }
      if (livePageRef.current !== pageAtCheck) return;
      if (held) {
        // Nothing new typed while the server was read: the current copy goes.
        if (!unsavedBaseRef.current && statusRef.current.saveStatus === "saved") clearCurrentAutoRecover(pageAtCheck);
        return;
      }
      clearCurrentAutoRecover(pageAtCheck);
      await setAsideAutoRecoverCopy(pageAtCheck, {
        payload: { content: typed as Record<string, unknown>, title: optionsRef.current.title },
        baseContentVersion: typedSince?.version ?? 0,
        reason: "unsaved",
      }).then(() => listAutoRecoverCopies(pageAtCheck)).then((copies) => {
        if (copies.length && livePageRef.current === pageAtCheck) setRecovery({ copies, autoOpen: true, nonce: Date.now() });
      }).catch(() => undefined);
    })();
  }, [enabled, noteContent, pageId, recoveryChecked, settled]);

  // ── tiled workbooks: unsent cell edits and refused flushes ─────────────
  const tiledInstance = options.tiled();
  useEffect(() => {
    if (!enabled || !tiledInstance) return;
    const update = () => {
      const detail = tiledInstance.saveFailureDetail;
      setTiledFailure((previous) =>
        previous?.attempt === detail?.attempt ? previous : detail);
      if (tiledInstance.hasPendingEdits) noteContent(null);
    };
    update();
    return tiledInstance.subscribe(update);
  }, [enabled, noteContent, tiledInstance]);

  // ── permission withdrawn: keep the refused edit as a copy ──────────────
  const keptSlotRef = useRef<string | null>(null);
  const onReadOnlyEditKept = useCallback((draft: PageDocumentDraft) => {
    if (!enabled || !draft.content_json || typeof draft.content_json !== "object") return;
    const content = draft.content_json as Record<string, unknown>;
    const title = typeof draft.title === "string" ? draft.title : optionsRef.current.title;
    const savedAt = Date.now();
    const kept: KeptCopy = { content, title, savedAt, reason: "permission-lost", slot: null };
    setKeptCopy(kept);
    const previousSlot = keptSlotRef.current;
    void setAsideAutoRecoverCopy(pageId, {
      payload: { content, title },
      baseContentVersion: optionsRef.current.autosave.page?.content_version ?? 0,
      reason: "permission-lost",
    }).then((slot) => {
      keptSlotRef.current = slot;
      if (previousSlot) void deleteAutoRecoverCopy(pageId, previousSlot);
      setKeptCopy((current) => (current === kept ? { ...kept, slot } : current));
    });
  }, [enabled, pageId]);

  // ── signed out: hold the tab, sign in beside it ─────────────────────────
  useEffect(() => {
    if (!enabled || !pageId) return;
    return registerUnsavedWorkHold(`spreadsheet:${pageId}`, holdsUnsaved);
  }, [enabled, holdsUnsaved, pageId]);
  useEffect(() => {
    if (!enabled) return;
    const onHeld = () => {
      if (!holdsUnsaved()) return;
      heldPrincipalRef.current = autoRecoverPrincipal();
      setSessionHeld(true);
      void flushAutoRecoverWrites();
    };
    const onRestored = () => setSessionHeld(false);
    window.addEventListener(AUTH_SESSION_HELD_EVENT, onHeld);
    window.addEventListener(AUTH_SESSION_RESTORED_EVENT, onRestored);
    if (isAuthSessionHeld()) onHeld();
    return () => {
      window.removeEventListener(AUTH_SESSION_HELD_EVENT, onHeld);
      window.removeEventListener(AUTH_SESSION_RESTORED_EVENT, onRestored);
    };
  }, [enabled, holdsUnsaved]);
  useEffect(() => {
    if (!sessionHeld) return;
    return watchSessionRestore(() => {
      setSessionHeld(false);
      const before = heldPrincipalRef.current;
      const now = autoRecoverPrincipal();
      if (before && now && before !== now) {
        setAccountChanged(true);
        return;
      }
      void optionsRef.current.autosave.retrySave().then(() => optionsRef.current.autosave.saveNow()).catch(() => null);
    });
  }, [sessionHeld]);
  const [popupBlocked, setPopupBlocked] = useState(false);
  const signIn = useCallback(() => {
    setPopupBlocked(!openReauthWindow());
  }, []);

  // ── online / offline ───────────────────────────────────────────────────
  // Tiled flushes that failed for a passing reason are tried again.
  const tiledRetryRef = useRef({ count: 0, timer: null as number | null });
  useEffect(() => {
    const update = () => setOnline(navigator.onLine !== false);
    window.addEventListener("online", update);
    window.addEventListener("offline", update);
    return () => {
      window.removeEventListener("online", update);
      window.removeEventListener("offline", update);
    };
  }, []);
  // Back online with a failed save waiting: send it now (Office resumes the
  // upload when the connection returns).
  // `passing`: only a failure that may pass by itself (the network, a busy
  // server) is sent again, not one a person has to act on (a refused
  // permission, a conflict), each time the window gets the focus.
  const resumeFailedSave = useCallback((passing = false) => {
    const view = optionsRef.current.autosave;
    const tiled = optionsRef.current.tiled();
    const transient = (status: number | null, code: string | null) =>
      describeSpreadsheetSaveFailure({ status, code }).transient;
    if (tiled?.saveFailure) {
      const detail = tiled.saveFailureDetail;
      if (passing && !transient(detail?.status ?? null, detail?.code ?? null)) return;
      // Sent now: the retry ladder starts again from its first step.
      tiledRetryRef.current.count = 0;
      void view.saveNow().catch(() => null);
    } else if (view.saveStatus === "unsaved" && view.error && !view.hasConflict) {
      if (passing && !transient(view.getLastSaveFailureStatus?.() ?? null, view.getLastSaveFailureCode?.() ?? null)) return;
      void view.retrySave().catch(() => null);
    }
  }, []);
  useEffect(() => {
    if (!online || !enabled) return;
    resumeFailedSave();
  }, [enabled, online, resumeFailedSave]);
  // The connection back with navigator.onLine never having changed (another
  // Wi-Fi, a VPN reconnecting, a proxy back): the first answer of any request
  // (a poll, a socket's ticket) sends the failed save now, as does the window
  // shown or focused again, instead of the retry timer (restoregreen5,
  
  useEffect(() => {
    if (!enabled) return;
    const resume = () => resumeFailedSave(true);
    const shown = () => { if (document.visibilityState === "visible") resume(); };
    window.addEventListener(API_REACHABLE_AGAIN_EVENT, resume);
    window.addEventListener("focus", resume);
    document.addEventListener("visibilitychange", shown);
    return () => {
      window.removeEventListener(API_REACHABLE_AGAIN_EVENT, resume);
      window.removeEventListener("focus", resume);
      document.removeEventListener("visibilitychange", shown);
    };
  }, [enabled, resumeFailedSave]);

  // ── the failure being shown ─────────────────────────────────────────────
  const failureStatus = autosave.getLastSaveFailureStatus?.() ?? null;
  const failureCode = autosave.getLastSaveFailureCode?.() ?? null;
  const saveFailure = useMemo(() => {
    if (!enabled || sessionHeld || accountChanged || keptCopy) return null;
    if (tiledFailure) {
      const described = describeSpreadsheetSaveFailure({ status: tiledFailure.status, code: tiledFailure.code, offline: !online });
      return { ...described, tiled: true };
    }
    if (autosave.hasConflict || autosave.saveStatus === "saved" || !autosave.error) return null;
    return { ...describeSpreadsheetSaveFailure({ status: failureStatus, code: failureCode, offline: !online }), tiled: false };
  }, [accountChanged, autosave.error, autosave.hasConflict, autosave.saveStatus, enabled, failureCode, failureStatus,
    keptCopy, online, sessionHeld, tiledFailure]);
  // The save status says why saving stopped, in the window's own words (a
  // signed-out session's raw "Not authenticated" is not shown).
  const failureText = sessionHeld || accountChanged
    ? t("spreadsheet.saveResilience.signedOut.title")
    : keptCopy
      ? t("spreadsheet.saveResilience.permissionLost.title")
      : saveFailure
        ? saveFailure.key === "held"
          ? autosave.error ?? t("spreadsheet.saveResilience.failure.generic")
          : t(`spreadsheet.saveResilience.failure.${saveFailure.key}`)
        : null;
  /** The conflict notice's sentence for the code that latched it. */
  const conflictText = autosave.hasConflict && failureCode === "materializer_source_conflict"
    ? t("spreadsheet.saveResilience.failure.remoteChanged")
    : null;

  useEffect(() => {
    const state = tiledRetryRef.current;
    if (state.timer !== null) {
      window.clearTimeout(state.timer);
      state.timer = null;
    }
    if (!tiledFailure) {
      state.count = 0;
      return;
    }
    if (!describeSpreadsheetSaveFailure({ status: tiledFailure.status, code: tiledFailure.code }).transient) return;
    // At most 10 s apart: each typed cell's save refused while the network was
    // gone moved the ladder on, and the last steps (30 s, 60 s) were what a
    // save waited after it came back. An answer from the API, the window
    // shown again or the network back sends it at once (above).
    const delays = [1_000, 2_000, 5_000, 10_000];
    const delay = delays[Math.min(state.count, delays.length - 1)];
    state.count += 1;
    state.timer = window.setTimeout(() => {
      state.timer = null;
      void optionsRef.current.autosave.saveNow().catch(() => null);
    }, delay);
    return () => {
      if (state.timer !== null) window.clearTimeout(state.timer);
      state.timer = null;
    };
  }, [tiledFailure]);

  // ── closing ────────────────────────────────────────────────────────────
  const sessionHeldRef = useRef(sessionHeld);
  sessionHeldRef.current = sessionHeld;
  useEffect(() => {
    if (!enabled) return;
    const beforeUnload = (event: BeforeUnloadEvent) => {
      if (!holdsUnsaved() && !sessionHeldRef.current) return;
      void flushAutoRecoverWrites();
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", beforeUnload);
    return () => window.removeEventListener("beforeunload", beforeUnload);
  }, [enabled, holdsUnsaved]);
  const unsavedNow = autosave.saveStatus !== "saved" || autosave.isDirty || autosave.hasConflict;
  const closeActions = useMemo(() => (!enabled || !unsavedNow ? null : {
    save: async () => {
      try {
        const view = optionsRef.current.autosave;
        if (view.hasConflict) return false;
        await (view.error ? view.retrySave() : view.saveNow());
        return true;
      } catch {
        return false;
      }
    },
    // AutoSave model: nothing is thrown away; the recovery copy is kept and
    // offered on the next open.
    discard: () => { void flushAutoRecoverWrites(); },
    discardLabel: t("spreadsheet.saveResilience.close.keepCopy"),
    body: t("spreadsheet.saveResilience.close.body"),
  }), [enabled, t, unsavedNow]);
  useRegisterWindowSaveActions(windowId, closeActions);

  // ── actions ────────────────────────────────────────────────────────────
  const fileName = (title: string) => safeWorkbookFileName(title, t("pages.defaultSpreadsheetTitle"));
  const currentContentForCopy = useCallback(async (): Promise<Record<string, unknown> | null> => {
    try {
      const built = await optionsRef.current.readCurrentContent();
      if (built) return built;
    } catch {
      // read-only or still settling: the last edit the window queued
    }
    return lastContentRef.current ??
      (optionsRef.current.autosave.page?.content_json as Record<string, unknown> | undefined) ?? null;
  }, []);
  const downloadContent = useCallback(async (content: Record<string, unknown> | null, title: string) => {
    if (!content) {
      toast({ title: t("spreadsheet.saveResilience.downloadFailed"), variant: "destructive" });
      return;
    }
    setBusy(true);
    try {
      const result = await downloadUnsavedWorkbookCopy({ pageId: pageId || null, content, fileName: fileName(title) });
      toast({
        title: result.kind === "xlsx"
          ? result.lossCount > 0
            ? t("spreadsheet.saveResilience.downloadLossCount", { count: result.lossCount })
            : t("spreadsheet.saveResilience.downloadStarted")
          : t("spreadsheet.saveResilience.downloadCsvFallback"),
      });
    } catch {
      toast({ title: t("spreadsheet.saveResilience.downloadFailed"), variant: "destructive" });
    } finally {
      setBusy(false);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps -- fileName reads t only
  }, [pageId, t]);
  const downloadCopy = useCallback(async () => {
    await downloadContent(await currentContentForCopy(), optionsRef.current.title);
  }, [currentContentForCopy, downloadContent]);
  const saveContentAsCopy = useCallback(async (content: Record<string, unknown>, title: string): Promise<boolean> => {
    setBusy(true);
    try {
      const copyTitle = t("spreadsheet.saveResilience.copyTitle", { title: title || t("pages.defaultSpreadsheetTitle") });
      const result = await saveWorkbookCopyToNotebook({
        sourceNotebookId: optionsRef.current.autosave.page?.notebook_id,
        title: copyTitle,
        content,
        recoveredNotebookTitle: t("spreadsheet.saveResilience.recoveredNotebookTitle"),
      });
      toast({
        title: result.notebookTitle
          ? t("spreadsheet.saveResilience.copySavedIn", { title: result.page.title || copyTitle, notebook: result.notebookTitle })
          : t("spreadsheet.saveResilience.copySaved", { title: result.page.title || copyTitle }),
      });
      dispatchNotebookPagesChanged(result.page.notebook_id, result.page.id);
      return true;
    } catch {
      toast({ title: t("spreadsheet.saveResilience.copyFailed"), variant: "destructive" });
      return false;
    } finally {
      setBusy(false);
    }
  }, [t]);
  const retry = useCallback(() => {
    setTiledFailure(null);
    void optionsRef.current.autosave.retrySave().then(() => optionsRef.current.autosave.saveNow()).catch(() => null);
  }, []);

  // Conflict: Load remote sets the window's edits aside first (they stay in
  // Document Recovery); Keep both saves them as a copy.
  const discardForRemote = useCallback(async () => {
    const content = await currentContentForCopy();
    if (content) {
      await setAsideAutoRecoverCopy(pageId, {
        payload: { content, title: optionsRef.current.title },
        baseContentVersion: optionsRef.current.autosave.page?.content_version ?? 0,
        reason: "discarded-for-remote",
      });
    }
    clearCurrentAutoRecover(pageId);
    await optionsRef.current.autosave.discardLocalAndReload();
  }, [currentContentForCopy, pageId]);

  // Typing the window could not enter where it was typed (the line it named
  // was deleted, or inserted by an edit the server refused), or could not keep
  // across a reload: set aside as a copy of its own and offered at once in
  // Document Recovery, to download, save as a copy, or (when it can still go
  // where it was typed) keep. Never dropped without a word.
  const keepAside = useCallback(async (entry: { content: Record<string, unknown>; extra?: Record<string, unknown>; reason: "not-applied" | "unsaved" }) => {
    if (!enabled || !pageId) return;
    const pageAtKeep = pageId;
    await setAsideAutoRecoverCopy(pageAtKeep, {
      payload: { content: entry.content, title: optionsRef.current.title, ...(entry.extra ? { extra: entry.extra } : {}) },
      baseContentVersion: optionsRef.current.autosave.page?.content_version ?? 0,
      reason: entry.reason,
    }).catch(() => null);
    const copies = await listAutoRecoverCopies(pageAtKeep).catch(() => [] as AutoRecoverCopy[]);
    if (copies.length && livePageRef.current === pageAtKeep) setRecovery({ copies, autoOpen: true, nonce: Date.now(), passive: true });
  }, [enabled, pageId]);

  // An entry typed into a line an insert refused by the server had added,
  
  
  // offered at once beside that value, to choose which the cell keeps. The
  // value is never written over without a word, nor the entry dropped.
  // Also where an entry offered back on opening goes when, as it is opened in
  // its cell, the cell is found to hold a value, or its value cannot be read,
  
  // false, the copy it came from deleted by the caller once this one is kept.
  const offerEntryAside = useCallback(async (
    draft: SpreadsheetCellDraftCopy,
    current: string,
    options?: { lineEditRefused?: boolean; currentUnread?: boolean },
  ): Promise<"kept" | "shown" | false> => {
    if (!enabled || !pageId) return false;
    const pageAtKeep = pageId;
    const page = optionsRef.current.autosave.page;
    const content = lastContentRef.current ?? (page?.content_json as Record<string, unknown> | undefined) ?? null;
    const slot = content
      ? await setAsideAutoRecoverCopy(pageAtKeep, {
        payload: { content, title: optionsRef.current.title, extra: { cellDraft: draft } },
        baseContentVersion: page?.content_version ?? 0,
        reason: "unsaved",
      }).catch(() => null)
      : null;
    if (livePageRef.current !== pageAtKeep) return false;
    offerCellDraft({
      slot: slot ?? "",
      outcome: { kind: "choose", draft, current },
      lineEditRefused: options?.lineEditRefused ?? true,
      ...(options?.currentUnread ? { currentUnread: true } : {}),
    });
    // "shown": offered with no copy of its own (the copy could not be
    // written); a copy it came from is then kept.
    return slot ? "kept" : "shown";
  }, [enabled, offerCellDraft, pageId]);

  // The entry open in a cell as the window reloads the page over it (a line
  
  // copy before the reload, and offered back by the check on opening (the
  // window and its notices do not outlive the reload). False when it could
  // not be kept: the caller does not reload over it.
  const keepEntryCopy = useCallback(async (draft: SpreadsheetCellDraftCopy): Promise<boolean> => {
    if (!enabled || !pageId) return false;
    const page = optionsRef.current.autosave.page;
    const content = lastContentRef.current ?? (page?.content_json as Record<string, unknown> | undefined) ?? null;
    if (!content) return false;
    const slot = await setAsideAutoRecoverCopy(pageId, {
      payload: { content, title: optionsRef.current.title, extra: { cellDraft: draft } },
      baseContentVersion: page?.content_version ?? 0,
      reason: "unsaved",
    }).catch(() => null);
    return Boolean(slot);
  }, [enabled, pageId]);

  // What the import holds (typed or pasted while a large workbook is still
  // being read) is written as this browser's copy as it is held, not only
  
  // crash during the import lost it without a word. A copy that cannot be
  // written is said, with what was typed.
  const heldEntries = useMemo(() => {
    const pageAtHold = pageId;
    return createHeldEntryCopies({
      delayMs: AUTORECOVER_WRITE_DELAY_MS,
      write: async (draft) => {
        if (!enabled || !pageAtHold) return null;
        const page = optionsRef.current.autosave.page;
        const content = lastContentRef.current ?? (page?.content_json as Record<string, unknown> | undefined) ?? null;
        if (!content || livePageRef.current !== pageAtHold) return null;
        return setAsideAutoRecoverCopy(pageAtHold, {
          payload: { content, title: optionsRef.current.title, extra: { cellDraft: draft } },
          baseContentVersion: page?.content_version ?? 0,
          reason: "unsaved",
        }).catch(() => null);
      },
      remove: (slot) => deleteAutoRecoverCopy(pageAtHold, slot),
      keepNow: (drafts) => {
        const principal = autoRecoverPrincipal();
        if (!enabled || !pageAtHold || !principal) return false;
        let storage: Storage | null = null;
        try { storage = window.localStorage; } catch { storage = null; }
        return keepHeldEntriesNow(storage, `${HELD_ENTRIES_KEPT_PREFIX}${principal}|${pageAtHold}|${autoRecoverTabId()}`, drafts);
      },
      onUnkept: (drafts) => {
        for (const draft of drafts) {
          toast({
            title: optionsRef.current.t("spreadsheet.saveResilience.cellDraft.notKept", { cell: `${columnName(draft.col)}${draft.row + 1}` }),
            description: draft.text,
            variant: "destructive",
          });
        }
      },
    });
  }, [enabled, pageId]);
  // Hidden or going: what was held in the last moment is kept at once, not
  // left to the delay (a closed tab gets no later moment).
  useEffect(() => {
    const going = () => heldEntries.flushNow();
    const hidden = () => { if (document.visibilityState === "hidden") heldEntries.flushNow(); };
    window.addEventListener("pagehide", going);
    document.addEventListener("visibilitychange", hidden);
    return () => {
      window.removeEventListener("pagehide", going);
      document.removeEventListener("visibilitychange", hidden);
    };
  }, [heldEntries]);

  return {
    /** Call with every draft the window queues or saves. */
    noteDraft,
    offerEntryAside,
    keepEntryCopy,
     
    heldEntries,
    /** Call when the entry typed in a cell changes, begins or ends. */
    noteCellDraft,
    keepAside,
    /** Pass to useAutosavedPageDocument's `onReadOnlyEditKept`. */
    onReadOnlyEditKept,
    /** The refused save's reason, for the save status. */
    failureText,
    conflictText,
    state: {
      recovery, setRecovery, keptCopy, setKeptCopy, keptSlotRef, sessionHeld, accountChanged, popupBlocked,
      saveFailure, failureText, busy, catchingUp: autosave.workbookCatchingUp === true,
      cellDraftOffer, setCellDraftOffer, cellsPutBackNotice, setCellsPutBackNotice,
    },
    actions: { downloadCopy, downloadContent, saveContentAsCopy, retry, signIn, discardForRemote, currentContent: currentContentForCopy },
  };
}

export type SpreadsheetSaveResilience = ReturnType<typeof useSpreadsheetSaveResilience>;

function reasonKey(reason: AutoRecoverReason): string {
  switch (reason) {
    case "permission-lost": return "reasonPermissionLost";
    case "signed-out": return "reasonSignedOut";
    case "discarded-for-remote": return "reasonDiscarded";
    case "kept-server-version": return "reasonKeptServer";
    case "not-applied": return "reasonNotApplied";
    default: return "reasonUnsaved";
  }
}

function Action({ onClick, disabled, children, testId }: {
  onClick: () => void;
  disabled?: boolean;
  children: ReactNode;
  testId?: string;
}) {
  return (
    <button type="button" className={noticeStyles.action} onClick={onClick} disabled={disabled} data-testid={testId}>
      {children}
    </button>
  );
}

/** The notices of the adapter, rendered by the spreadsheet window. */
export function SpreadsheetSaveResilienceNotices({
  resilience,
  pageId,
  title,
  readOnly,
  serverVersion,
  applyRecoveredContent,
  onRestoreCellDraft,
  t,
}: {
  





  onRestoreCellDraft?: (draft: SpreadsheetCellDraftCopy, text: string, chosen: boolean) => Promise<"entered" | "offered" | "kept">;
  resilience: SpreadsheetSaveResilience;
  pageId: string;
  title: string;
  readOnly: boolean;
  serverVersion: number;
  applyRecoveredContent: (content: Record<string, unknown>, extra: Record<string, unknown> | undefined) => void;
  t: Translate;
}) {
  const { state, actions } = resilience;
  const [confirm, setConfirm] = useState<null | {
    title: string;
    body: string;
    confirmLabel: string;
    destructive?: boolean;
    run: () => void | Promise<void>;
  }>(null);
  const timeFormat = useMemo(() => {
    try {
      return new Intl.DateTimeFormat(pageInterfaceLocale(), { dateStyle: "medium", timeStyle: "short" });
    } catch {
      return null;
    }
  }, []);
  const k = (key: string, values?: Record<string, string | number>) => t(`spreadsheet.saveResilience.${key}`, values);
  const removeCopy = (copy: AutoRecoverCopy) => {
    void deleteAutoRecoverCopy(pageId, copy.slot);
    state.setRecovery((current) => {
      if (!current) return current;
      const copies = current.copies.filter((entry) => entry.slot !== copy.slot);
      return copies.length ? { ...current, copies } : null;
    });
  };
  // Kept on a page saved since by someone else: the copy's own cells go onto it.
  const keepMerges = (copy: AutoRecoverCopy) =>
    copy.baseContentVersion > 0 && serverVersion > copy.baseContentVersion &&
    isWorkbookClosingEdits(copy.payload.extra?.cellEdits) && !copy.payload.extra?.tiledEdits;
  const keepCopy = async (copy: AutoRecoverCopy) => {
    const { cellEdits, ...extra } = copy.payload.extra ?? {};
    if (keepMerges(copy) && isWorkbookClosingEdits(cellEdits)) {
      const merged = applyWorkbookEdits(await actions.currentContent(), cellEdits);
      if (merged) {
        applyRecoveredContent(merged, Object.keys(extra).length ? extra : undefined);
        removeCopy(copy);
        toastApplied();
        return;
      }
    }
    applyRecoveredContent(copy.payload.content, copy.payload.extra);
    removeCopy(copy);
    toastApplied();
  };
  const toastApplied = () => toast({ title: k("recovery.applied") });

  const notices: ReactNode[] = [];

  if (state.keptCopy) {
    const kept = state.keptCopy;
    notices.push(
      <WindowNotice
        key="kept"
        scopeKey={`${pageId}:kept:${kept.savedAt}`}
        title={k("permissionLost.title")}
        label={k("permissionLost.label")}
        description={k("permissionLost.body")}
        testId="spreadsheet-permission-lost-notice"
      >
        <div role="alert" data-testid="spreadsheet-permission-lost">
          <div className={styles.actions}>
            <Action disabled={state.busy} onClick={() => void actions.downloadContent(kept.content, kept.title)}
              testId="spreadsheet-kept-copy-download">{k("downloadCopy")}</Action>
            <Action disabled={state.busy} testId="spreadsheet-kept-copy-save"
              onClick={() => void actions.saveContentAsCopy(kept.content, kept.title).then((saved) => {
                if (!saved) return;
                if (kept.slot) void deleteAutoRecoverCopy(pageId, kept.slot);
                state.setKeptCopy(null);
              })}>{k("saveCopyToNotebook")}</Action>
            <Action disabled={state.busy} testId="spreadsheet-kept-copy-discard" onClick={() => setConfirm({
              title: k("permissionLost.discardConfirmTitle"),
              body: k("permissionLost.discardConfirmBody"),
              confirmLabel: k("permissionLost.discard"),
              destructive: true,
              run: () => {
                if (kept.slot) void deleteAutoRecoverCopy(pageId, kept.slot);
                state.setKeptCopy(null);
              },
            })}>{k("permissionLost.discard")}</Action>
          </div>
        </div>
      </WindowNotice>,
    );
  }

  if (state.sessionHeld || state.accountChanged) {
    notices.push(
      <WindowNotice
        key="signed-out"
        scopeKey={`${pageId}:signed-out:${state.accountChanged ? "account" : "held"}`}
        title={k("signedOut.title")}
        label={k("signedOut.label")}
        description={state.accountChanged ? k("signedOut.accountChanged") : k("signedOut.body")}
        testId="spreadsheet-signed-out-notice"
      >
        <div role="alert" data-testid="spreadsheet-signed-out">
          {state.popupBlocked ? (
            <p>
              {k("signedOut.popupBlocked")}{" "}
              <a href={reauthLoginUrl()} target="_blank" rel="noopener" data-testid="spreadsheet-sign-in-link">
                {k("signedOut.openSignIn")}
              </a>
            </p>
          ) : null}
          <div className={styles.actions}>
            {state.accountChanged ? (
              <Action onClick={() => reloadPage("spreadsheet_signed_out")} testId="spreadsheet-account-reload">{k("signedOut.reload")}</Action>
            ) : (
              <Action onClick={actions.signIn} testId="spreadsheet-sign-in">{k("signIn")}</Action>
            )}
            <Action disabled={state.busy} onClick={() => void actions.downloadCopy()}
              testId="spreadsheet-signed-out-download">{k("downloadCopy")}</Action>
          </div>
        </div>
      </WindowNotice>,
    );
  }

  if (state.catchingUp) {
    notices.push(
      <WindowNotice
        key="catching-up"
        scopeKey={`${pageId}:catching-up`}
        title={k("catchingUp.title")}
        label={k("catchingUp.label")}
        description={t("pages.workbookSyncingLatest")}
        autoOpen={false}
        testId="spreadsheet-catching-up-notice"
      >
        <p role="status" data-testid="spreadsheet-catching-up">{t("pages.workbookSyncingLatest")}</p>
      </WindowNotice>,
    );
  }

  if (state.saveFailure && state.failureText) {
    notices.push(
      <WindowNotice
        key="failure"
        scopeKey={`${pageId}:failure:${state.saveFailure.key}`}
        title={k("failure.title")}
        label={k("failure.label")}
        description={`${state.failureText} ${k("failure.kept")}`}
        autoOpen={false}
        testId="spreadsheet-save-failure-notice"
      >
        <div role="alert" data-testid="spreadsheet-save-failure" data-failure={state.saveFailure.key}>
          {state.saveFailure.tiled ? <p>{k("failure.tiled")}</p> : null}
          <div className={styles.actions}>
            <Action disabled={state.busy} onClick={actions.retry} testId="spreadsheet-save-failure-retry">{k("retry")}</Action>
            <Action disabled={state.busy} onClick={() => void actions.downloadCopy()}
              testId="spreadsheet-save-failure-download">{k("downloadCopy")}</Action>
          </div>
        </div>
      </WindowNotice>,
    );
  }

  if (state.cellsPutBackNotice?.length) {
    const cells = state.cellsPutBackNotice.slice(0, 3).join(", ") + (state.cellsPutBackNotice.length > 3 ? " …" : "");
    notices.push(
      <WindowNotice
        key="cells-put-back"
        scopeKey={`${pageId}:cells-put-back`}
        title={k("cellPutBack.title")}
        label={k("cellPutBack.label", { cells })}
        description={k("cellPutBack.body", { cells })}
        autoOpen
        // Shown as Excel's message bar is, in the window's corner with the
        // workbook behind it live: held as a dialog, it made the whole window
        
        // still brings it up as a dialog.
        passive
        panelClassName={sheetNoticeStyles.aboveSheetTabs}
        testId="spreadsheet-cells-put-back-notice"
      >
        <div className={styles.actions} data-testid="spreadsheet-cells-put-back" data-cells={state.cellsPutBackNotice.join(" ")}>
          <Action testId="spreadsheet-cells-put-back-ok" onClick={() => state.setCellsPutBackNotice(null)}>
            {k("cellPutBack.ok")}
          </Action>
        </div>
      </WindowNotice>,
    );
  }

  if (state.cellDraftOffer && onRestoreCellDraft) {
    const { slot, outcome } = state.cellDraftOffer;
    const draft = outcome.draft;
    const cell = `${columnName(draft.col)}${draft.row + 1}`;
    const done = () => {
      if (slot) void deleteAutoRecoverCopy(pageId, slot);
      state.setCellDraftOffer(draft);
    };
    // The copy goes only once the entry is back in its cell, or kept in a
    
    // the copy and the editor had not opened, the typing lost).
    const reopen = () => {
      // Chosen over a value the person saw; over one not read, the cell is
      // read again first.
      void onRestoreCellDraft(draft, draft.text, outcome.kind === "choose" && !state.cellDraftOffer?.currentUnread).then((result) => {
        if (result === "entered") done();
        else if (result === "offered" && slot) void deleteAutoRecoverCopy(pageId, slot);
      });
    };
    notices.push(
      <WindowNotice
        key="cell-draft"
        scopeKey={`${pageId}:cell-draft:${slot || `${draft.sheetId}:${draft.row}:${draft.col}`}`}
        title={k("cellDraft.title")}
        label={k("cellDraft.label", { cell })}
        // A paste the import held and the window did not live to put in
        
        description={draft.paste ? k("cellDraft.pasteRestore", { cell })
          
          // not as an entry a closing window left open.
          : draft.held === "import" ? k(outcome.kind === "choose" ? "cellDraft.importHeldChoose" : "cellDraft.importHeldRestore", { cell })
          : state.cellDraftOffer.lineEditRefused ? k("cellDraft.lineEditRefused", { cell })
          : outcome.kind === "choose" ? k("cellDraft.choose", { cell }) : k("cellDraft.restore", { cell })}
        autoOpen
        
        passive
        panelClassName={sheetNoticeStyles.aboveSheetTabs}
        testId="spreadsheet-cell-draft-notice"
      >
        <div data-testid="spreadsheet-cell-draft" data-outcome={outcome.kind}>
          {draft.invalid ? <p data-testid="spreadsheet-cell-draft-invalid">{k("cellDraft.invalid")}</p> : null}
          <ul className={noticeStyles.list}>
            <li className={noticeStyles.issue}><h3>{draft.paste ? k("cellDraft.pasted") : k("cellDraft.typed")}</h3><p data-testid="spreadsheet-cell-draft-typed">{draft.text}</p></li>
            {outcome.kind === "choose" && !draft.paste
              ? <li className={noticeStyles.issue}><h3>{k("cellDraft.current")}</h3><p data-testid="spreadsheet-cell-draft-current" data-unread={state.cellDraftOffer.currentUnread ? "true" : undefined}>{state.cellDraftOffer.currentUnread ? k("cellDraft.currentUnread") : outcome.current}</p></li>
              : null}
          </ul>
          <div className={styles.actions}>
            {!readOnly ? (
              <Action testId="spreadsheet-cell-draft-restore" onClick={reopen}>
                {draft.paste ? k("cellDraft.pasteAgain") : outcome.kind === "choose" ? k("cellDraft.useTyped") : k("cellDraft.reopen")}
              </Action>
            ) : null}
            <Action testId="spreadsheet-cell-draft-discard" onClick={done}>
              {outcome.kind === "choose" && !draft.paste ? k("cellDraft.keepCurrent") : k("cellDraft.discard")}
            </Action>
          </div>
        </div>
      </WindowNotice>,
    );
  }

  if (state.recovery) {
    const recovery = state.recovery;
    notices.push(
      <WindowNotice
        key="recovery"
        scopeKey={`${pageId}:recovery:${recovery.nonce}`}
        title={k("recovery.title")}
        label={k("recovery.label", { count: recovery.copies.length })}
        description={readOnly ? k("recovery.readOnlyHint") : k("recovery.body")}
        autoOpen={recovery.autoOpen}
        passive={recovery.passive === true}
        panelClassName={sheetNoticeStyles.aboveSheetTabs}
        testId="spreadsheet-recovery-notice"
      >
        <div data-testid="spreadsheet-recovery">
          <ul className={noticeStyles.list}>
            {recovery.copies.map((copy) => {
              const when = timeFormat ? timeFormat.format(new Date(copy.savedAt)) : new Date(copy.savedAt).toLocaleString(pageInterfaceLocale());
              const moved = copy.baseContentVersion > 0 && serverVersion > copy.baseContentVersion;
              const copyTitle = copy.payload.title || title;
              return (
                <li key={copy.slot} className={noticeStyles.issue} data-testid="spreadsheet-recovery-copy" data-slot={copy.slot}>
                  <h3>{k(`recovery.${reasonKey(copy.reason)}`)} - {when}</h3>
                  {moved ? <p>{k("recovery.versionNote", { base: copy.baseContentVersion, server: serverVersion })}</p> : null}
                  <div className={styles.actions}>
                    {!readOnly && copy.reason !== "not-applied" ? (
                      <Action disabled={state.busy} testId="spreadsheet-recovery-keep" onClick={() => {
                        if (!moved || keepMerges(copy)) {
                          void keepCopy(copy);
                          return;
                        }
                        setConfirm({
                          title: k("recovery.keepConfirmTitle"),
                          body: k("recovery.keepConfirmBody", { base: copy.baseContentVersion, server: serverVersion }),
                          confirmLabel: k("recovery.keep"),
                          destructive: true,
                          run: () => keepCopy(copy),
                        });
                      }}>{k("recovery.keep")}</Action>
                    ) : null}
                    <Action disabled={state.busy} testId="spreadsheet-recovery-save-copy"
                      onClick={() => void actions.saveContentAsCopy(copy.payload.content, copyTitle).then((saved) => {
                        if (saved) removeCopy(copy);
                      })}>{k("recovery.saveCopy")}</Action>
                    <Action disabled={state.busy} testId="spreadsheet-recovery-download"
                      onClick={() => void actions.downloadContent(copy.payload.content, copyTitle)}>{k("recovery.download")}</Action>
                    <Action disabled={state.busy} testId="spreadsheet-recovery-delete" onClick={() => setConfirm({
                      title: k("recovery.deleteConfirmTitle"),
                      body: k("recovery.deleteConfirmBody"),
                      confirmLabel: k("recovery.delete"),
                      destructive: true,
                      run: () => removeCopy(copy),
                    })}>{k("recovery.delete")}</Action>
                  </div>
                </li>
              );
            })}
          </ul>
          <small>{k("recovery.keepSavedHint")}</small>
        </div>
      </WindowNotice>,
    );
  }

  return (
    <>
      {notices}
      <ConfirmDialog
        open={confirm !== null}
        title={confirm?.title ?? ""}
        body={confirm?.body}
        confirmLabel={confirm?.confirmLabel}
        confirmVariant={confirm?.destructive ? "destructive" : "default"}
        autoFocusConfirm={false}
        onConfirm={() => {
          const run = confirm?.run;
          setConfirm(null);
          void run?.();
        }}
        onCancel={() => setConfirm(null)}
      />
    </>
  );
}

/**
 * The first time a workbook the import had to repair is opened, its repair
 * report is shown (the open-and-repair dialog: what was repaired or removed so
 * the file could open). Closed once per report on this browser; the same
 * lines stay in the import status afterwards. The dialog is every editor's
 * (ImportRepairDialog); these are the workbook's words.
 */
export function SpreadsheetImportRepairDialog({
  pageId,
  name,
  content,
  t,
}: {
  pageId: string;
  name: string;
  content: unknown;
  t: Translate;
}) {
  const repairs = useMemo(() => readImportRepairs(
    content && typeof content === "object" ? (content as Record<string, unknown>)["importRepairs"] : null,
  ), [content]);
  return (
    <ImportRepairDialog
      pageId={pageId}
      repairs={repairs}
      title={t("spreadsheet.importRepair.title", { name })}
      headline={importRepairHeadlineIn(repairs, (key, values) => String(t(key as never, values as never)))}
      body={t("spreadsheet.importRepair.body")}
      closeLabel={t("spreadsheet.importRepair.close")}
      actionLabel={(action) => t(`importStatus.repairAction.${action}`)}
      controlId="spreadsheet-import-repairs"
    />
  );
}
