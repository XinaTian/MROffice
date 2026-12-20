"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useRef, useState } from "react";

import {
  AUTORECOVER_BASE_KEY,
  clearCurrentAutoRecover,
  deleteAutoRecoverCopy,
  flushAutoRecoverWrites,
  setAsideAutoRecoverCopy,
  type AutoRecoverCopy,
} from "../../../lib/autorecover-store";
import { PAGE_VERDICT_ENDING_EVENT } from "../../../lib/collab/page-verdict-ending";
import { pageHoldsRefusedEdits, refusedDocumentEdits } from "../../../lib/editor/refused-document-edits";
import { notebookSDK } from "../../../lib/notebook-sdk";

/** How long the page is read for when it is asked whether it holds the kept edits. */
const READ_FOR_MS = 15_000;
/** Asked again this long after a copy is offered: a room's last words are written into the page a moment later. */
const ASK_AGAIN_MS = [15_000, 60_000] as const;

export interface RefusedDocumentEditsInput {
  readonly pageId: string;
  readonly enabled: boolean;
  /** The server says this person may not write the page. */
  readonly denied: boolean;
  /** Who may write it cannot be read, and the verdict of before stands no longer. */
  readonly unverified: boolean;
  /** Nothing unsaved and everything on the server, as the page's own save says. */
  readonly settled: boolean;
  /** The document as this view holds it. */
  readonly readContent: () => Record<string, unknown> | null;
  /** The saved page the view's edits were made on. */
  readonly baseOf: () => { readonly content: unknown; readonly version: number };
  /** This reader changed the page in this view. What a view fills in by
   * itself on a page only read is drafted too, and is nobody's loss. */
  readonly edited: () => boolean;
  /** No edit waits here, in the save or in a room. */
  readonly holdsNothing: () => boolean;
  /** The kept copy is shown to the reader, or shown no longer. */
  readonly offer: (copy: AutoRecoverCopy) => void;
  readonly withdraw: (slot: string) => void;
}

/**
 * A document's unsaved edits when its page takes them no more (a deck's and a
 * workbook's permission-lost copies, for Docs). The server's "no" used to end
 * them without a word: the autosave dropped the draft, said "saved", and the
 * view then cleared the copy AutoRecover had. Now a copy is stored first, and
 * nothing is let go before it is (`keepRefusedEdit` of the autosave hook); it
 * is taken back only when the page, read again, holds every block this reader
 * changed as they left it (a room may have carried them there); otherwise it
 * is offered and the document says unsaved.
 */
export function useRefusedDocumentEdits(input: RefusedDocumentEditsInput) {
  const latest = useRef(input);
  latest.current = input;
  const { pageId, enabled, denied, unverified, settled } = input;
  const [state, setState] = useState<{ pageId: string; unsaved: boolean; notKept: boolean }>({ pageId, unsaved: false, notKept: false });
  const runRef = useRef<{ pageId: string; done: Promise<boolean> } | null>(null);
  const keptRef = useRef<AutoRecoverCopy | null>(null);
  const timersRef = useRef<number[]>([]);

  const pageHolds = useCallback(async (copy: AutoRecoverCopy): Promise<boolean> => {
    const stored = await Promise.race([
      notebookSDK.getPage(copy.pageId, { cache: "no-store" }).then((page) => page?.content_json ?? null, () => null),
      new Promise<null>((resolve) => { window.setTimeout(() => resolve(null), READ_FOR_MS); }),
    ]);
    return stored !== null && pageHoldsRefusedEdits(copy.payload.content, copy.payload.extra?.[AUTORECOVER_BASE_KEY], stored);
  }, []);

  /** The page holds the kept edits after all: the copy goes. */
  const settle = useCallback(async (copy: AutoRecoverCopy): Promise<boolean> => {
    if (!(await pageHolds(copy))) return false;
    if (keptRef.current === copy) {
      keptRef.current = null;
      if (latest.current.pageId === copy.pageId) setState({ pageId: copy.pageId, unsaved: false, notKept: false });
    }
    latest.current.withdraw(copy.slot);
    void deleteAutoRecoverCopy(copy.pageId, copy.slot);
    return true;
  }, [pageHolds]);

  const keepNow = useCallback(async (drafted?: unknown): Promise<boolean> => {
    const { pageId: page, readContent, baseOf, offer, edited } = latest.current;
    if (!edited()) return true;
    // The view's own document; what the save was given when the view is gone.
    const content = readContent() ?? (drafted && typeof drafted === "object" ? drafted as Record<string, unknown> : null);
    if (!content) return false;
    const base = baseOf();
    const edits = refusedDocumentEdits(content, base.content);
    if (edits && edits.changed.size === 0 && edits.removed.length === 0 && !edits.moved) return true;
    const before = keptRef.current?.pageId === page ? keptRef.current : null;
    if (before && JSON.stringify(before.payload.content) === JSON.stringify(content)) return true;
    setState({ pageId: page, unsaved: true, notKept: false });
    const entry = {
      payload: { content, ...(base.content ? { extra: { [AUTORECOVER_BASE_KEY]: base.content } } : {}) },
      baseContentVersion: base.version, reason: "permission-lost" as const,
    };
    const slot = await setAsideAutoRecoverCopy(page, entry).catch(() => null);
    if (!slot) {
      if (latest.current.pageId === page) setState({ pageId: page, unsaved: true, notKept: true });
      return false;
    }
    const copy: AutoRecoverCopy = { ...entry, pageId: page, slot, savedAt: Date.now() };
    keptRef.current = copy;
    if (before) {
      latest.current.withdraw(before.slot);
      void deleteAutoRecoverCopy(page, before.slot);
    }
    // This tab's running copy is of the same edits, and would be merged into
    // the page unasked at its next opening beside the one offered.
    clearCurrentAutoRecover(page);
    if (await settle(copy)) return true;
    if (latest.current.pageId !== page) return true;
    offer(copy);
    for (const ms of ASK_AGAIN_MS) {
      timersRef.current.push(window.setTimeout(() => { if (keptRef.current === copy) void settle(copy); }, ms));
    }
    return true;
  }, [settle]);

  /** True once the unsaved edits are stored as a copy, or known to be the page's. */
  const keepRefusedEdit = useCallback((drafted?: unknown): Promise<boolean> => {
    const { pageId: page, enabled: on } = latest.current;
    if (!on || !page) return Promise.resolve(true);
    if (runRef.current?.pageId === page) return runRef.current.done;
    const done: Promise<boolean> = keepNow(drafted).catch(() => false).finally(() => { if (runRef.current?.done === done) runRef.current = null; });
    runRef.current = { pageId: page, done };
    return done;
  }, [keepNow]);

  // The page says no while edits wait that its save has not heard of (a room's
  // only, a pause in the typing not over).
  useEffect(() => {
    if (enabled && denied && !latest.current.holdsNothing()) void keepRefusedEdit();
  }, [denied, enabled, keepRefusedEdit, pageId]);
  // The window is about to take no typing: what was typed is on the device
  // first, and the last keys before it as it does.
  useEffect(() => {
    if (!enabled) return undefined;
    if (unverified) void flushAutoRecoverWrites();
    const ending = (event: Event) => {
      if ((event as CustomEvent<{ pageId?: string }>).detail?.pageId === pageId) void flushAutoRecoverWrites();
    };
    window.addEventListener(PAGE_VERDICT_ENDING_EVENT, ending);
    return () => window.removeEventListener(PAGE_VERDICT_ENDING_EVENT, ending);
  }, [enabled, pageId, unverified]);
  // Given back, and the page saved since: the copy goes if its edits are in.
  useEffect(() => {
    const copy = keptRef.current;
    if (enabled && !denied && settled && copy && copy.pageId === pageId) void settle(copy);
  }, [denied, enabled, pageId, settle, settled]);
  useEffect(() => () => {
    for (const timer of timersRef.current.splice(0)) window.clearTimeout(timer);
    keptRef.current = null;
    runRef.current = null;
  }, [pageId]);

  const mine = state.pageId === pageId;
  return {
    keepRefusedEdit,
    /** Edits of this reader's the page is not known to hold, while it takes none. */
    unsaved: mine && state.unsaved && denied,
    /** They could not be stored on the device: they are on the page alone. */
    notKept: mine && state.notKept && denied,
  };
}
