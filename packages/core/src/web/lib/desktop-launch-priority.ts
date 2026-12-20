/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { holdKeysForOpeningDocument } from "./editor/held-keys";
import { IS_DESKTOP_CLASSIC } from "./desktop-classic";
import { documentShown, pageSpeaks } from "./desktop-instant";
import { PRESENTATION_FIRST_SLIDE_PAINTED_EVENT } from "./presentation/first-slide-painted";

/** Reads of the first screen no document's opening waits for. */
const DEFERRED_UNTIL_IMPORT =
  /^\/api\/v1\/(office-data\/|billing\/|notifications\/|desktop\/sync\/status|collaboration-windows\/instances\/|messaging\/|notebook-shelf\/opened)/;
/** A document's import request (a Word document, a workbook, a PDF: the
 * batch's PUT; a deck: its upload's reservation). */
const LAUNCH_IMPORT = /^\/api\/v1\/notebooks\/[^/?]+\/(import-batches\/[^/?]+|source-uploads)$/;
export const LONGEST_HOLD_MS = 2_500;

type Hold = { promise: Promise<void>; release: () => void };
let hold: Hold | null = null;
/** This page load's hold was made and let go: never made again. */
let done = false;

function launchOpensDocuments(): boolean {
  try {
    return new URL(window.location.href).searchParams.get("openFiles") === "desktop";
  } catch {
    return false;
  }
}

function currentHold(): Hold | null {
  if (hold || done || !IS_DESKTOP_CLASSIC || typeof window === "undefined") return hold;
  if (!launchOpensDocuments()) return null;
  let release: () => void = () => undefined;
  const promise = new Promise<void>((resolve) => {
    release = resolve;
  });
  const made: Hold = { promise, release: () => undefined };
  const timer = window.setTimeout(() => made.release(), LONGEST_HOLD_MS);
  made.release = () => {
    window.clearTimeout(timer);
    if (hold === made) hold = null;
    done = true;
    release();
  };
  hold = made;
  return made;
}

/** The page has nothing of its launch to import (every document already a
 * page, or none): the held reads go now. */
export function releaseLaunchImportHold(): void {
  if (hold) hold.release();
  else done = true;
}














const DEFERRED_WHILE_OPENING =
  /^\/api\/v1\/(notebooks|notebooks\/[^/?]+\/(pages|folders|study-assets)|pages\/[^/?]+\/(macros|mention-candidates|changes-since-read|native-xlsx-copy-capabilities|spreadsheet\/data-from-picture\/capability)|data-items\/[^/?]+\/(annotations|preview)|attachments\/page\/[^/?]+\/transcription|editor-plugins|resources(\/[^?]*)?|ai\/turn-runs\/copilot\/pending|collaboration-windows\/instances\/accessible|auth\/me|workspaces\/me\/storage-usage)(\?|$)/;
/** The page catalogue's read is a POST (lib/notebook-page-catalogue). */
const DEFERRED_POST_WHILE_OPENING = /^\/api\/v1\/notebooks\/[^/?]+\/page-changes(\?|$)/;




export const OPENING_HOLD_MS = 4_000;


export const OPENING_IMPORT_HOLD_MS = 60_000;
const OPENING_CHECK_MS = 50;
/** The event the notebook's page imports opened documents on (lib/open-files/desktop
 * DESKTOP_OPEN_FILES_EVENT; named here: that module reads the API through this one). */
const OPEN_FILES_EVENT = "mrnote:desktop-open-files";

let opening: Hold | null = null;

function openingHoldOff(): boolean {
  return (window as { __openingHoldOff?: boolean }).__openingHoldOff === true;
}

/** The document the current hold waits for (null: any shown in the front window). */
let openingName: string | null = null;

/** When the current hold lets go at the latest. */
let openingDeadline = 0;

/** Hold the background reads while the document named `name` opens (see
 * DEFERRED_WHILE_OPENING), for at most `longestMs`. A hold already on waits
 * for this one instead, no shorter than it was to: what it holds is not let
 * go meanwhile. */
export function holdReadsWhileDocumentOpens(name: string | null, longestMs = OPENING_HOLD_MS): void {
  if (!IS_DESKTOP_CLASSIC || typeof window === "undefined" || openingHoldOff()) return;
  openingName = name;
  openingDeadline = Math.max(opening ? openingDeadline : 0, Date.now() + longestMs);
  if (opening) return;
  let release: () => void = () => undefined;
  const promise = new Promise<void>((resolve) => {
    release = resolve;
  });
  const made: Hold = { promise, release: () => undefined };
  const painted = () => made.release();
  const timer = window.setInterval(() => {
    if (Date.now() >= openingDeadline || pageSpeaks() || documentShown(document, openingName)) made.release();
  }, OPENING_CHECK_MS);
  window.addEventListener(PRESENTATION_FIRST_SLIDE_PAINTED_EVENT, painted);
  made.release = () => {
    window.clearInterval(timer);
    window.removeEventListener(PRESENTATION_FIRST_SLIDE_PAINTED_EVENT, painted);
    if (opening === made) opening = null;
    release();
  };
  opening = made;
}

// (Read off globalThis: a build folds `typeof window` in a worker's chunk too,
// and the PDF workers load this module through lib/api --

const launchWindow = IS_DESKTOP_CLASSIC ? (globalThis as { window?: Window }).window : undefined;
if (launchWindow) {
  launchWindow.addEventListener(OPEN_FILES_EVENT, (event) => {
    const files = (event as CustomEvent<unknown>).detail;
    const first = Array.isArray(files) ? files[0] : null;
    if (!first) return;
    // Not for a PDF: its page counts as shown (canvas and text layer in the
    // page) before it is drawn, and the reads let go then were answered on
    
    const named = typeof (first as { name?: unknown }).name === "string" ? (first as File).name : "";
    // A Word document: what is typed from now on is held until its editor
    // takes it, before even its window exists (lib/editor/held-keys).
    if (/\.(docx?|dotx?|docm|dotm|rtf|odt)$/i.test(named)) holdKeysForOpeningDocument();
    if (/\.pdf$/i.test(named) || (first as { type?: unknown }).type === "application/pdf") return;
    holdReadsWhileDocumentOpens(typeof (first as { name?: unknown }).name === "string" ? (first as File).name : null, OPENING_IMPORT_HOLD_MS);
  }, true);
}

/** The import of a document opened from the system has answered (its page
 * made, or the import failed): the hold waits OPENING_HOLD_MS more at most. */
export function noteOpenedDocumentImported(): void {
  if (!opening) return;
  openingDeadline = Date.now() + OPENING_HOLD_MS;
}

/**
 * Settles once no document opened from the system is opening (at once when
 * none is): work of the notebook's own that is no request of the API's
 * client but competes for the same API and main thread -- a page list's
 * thumbnails, which read each new page whole and draw a PDF's first page --
 * waits for it as the reads above do.
 */
export function whileDocumentOpens(): Promise<void> {
  return opening ? opening.promise : Promise.resolve();
}



















const SITE_DEFERRED_WHILE_OPENING = /^\/api\/v1\/(notebooks|notebooks\/[^/?]+\/(pages|members))(\?|$)/;
export const SITE_OPENING_HOLD_MS = 1_500;
/** The session's renewal (lib/api refreshAuthSession: answered within 15 s or
 * given up): the requests sent again after it wait for nothing, so no hold is
 * on, and none is made, while one may be in flight. */
const SESSION_REFRESH_REQUEST = /^\/api\/v1\/auth\/refresh(\?|$)/;
const SITE_QUIET_AFTER_REFRESH_MS = 20_000;
/** What stands in the front window for a Word document while its page is
 * made and taken over (DocxFirstPagesPreview, ImportPreviewWindow): its words
 * are an editor's too, and are not the page shown. */
const SITE_STAND_IN = '[data-testid="docx-first-pages-preview"], [data-testid="import-preview-window"]';

let siteOpening: Hold | null = null;
let siteRefreshSeenAt = Number.NEGATIVE_INFINITY;

/** A/B and roll-out switch, off by default: `window.__siteOpeningHoldOn = true`,
 * or localStorage `mrai.siteOpeningHold` = "1". */
export function siteOpeningHoldEnabled(): boolean {
  if (typeof window === "undefined") return false;
  if ((window as { __siteOpeningHoldOn?: boolean }).__siteOpeningHoldOn === true) return true;
  try {
    return window.localStorage?.getItem("mrai.siteOpeningHold") === "1";
  } catch {
    return false;
  }
}

function siteDocumentShown(name: string | null): boolean {
  if (document.querySelector(".wm-window--focused")?.querySelector(SITE_STAND_IN)) return false;
  return documentShown(document, name);
}

/** The website's import of the document titled `name` has answered (its page
 * made): hold the notebook's four background reads while its window opens.
 * A hold already on is left as it is: its limit is counted from the first. */
export function holdReadsWhileSiteImportOpens(name: string | null): void {
  if (IS_DESKTOP_CLASSIC || typeof window === "undefined" || openingHoldOff() || !siteOpeningHoldEnabled()) return;
  if (siteOpening || Date.now() - siteRefreshSeenAt < SITE_QUIET_AFTER_REFRESH_MS) return;
  let release: () => void = () => undefined;
  const promise = new Promise<void>((resolve) => {
    release = resolve;
  });
  const made: Hold = { promise, release: () => undefined };
  const deadline = Date.now() + SITE_OPENING_HOLD_MS;
  const from = window.location.pathname;
  const letGo = () => made.release();
  const timer = window.setInterval(() => {
    if (Date.now() >= deadline || window.location.pathname !== from || pageSpeaks() || siteDocumentShown(name)) made.release();
  }, OPENING_CHECK_MS);
  window.addEventListener(PRESENTATION_FIRST_SLIDE_PAINTED_EVENT, letGo);
  window.addEventListener("pagehide", letGo);
  made.release = () => {
    window.clearInterval(timer);
    window.removeEventListener(PRESENTATION_FIRST_SLIDE_PAINTED_EVENT, letGo);
    window.removeEventListener("pagehide", letGo);
    if (siteOpening === made) siteOpening = null;
    release();
  };
  siteOpening = made;
}

function siteOpeningWait(path: string, method: string): Promise<void> | null {
  if (IS_DESKTOP_CLASSIC) return null;
  if (SESSION_REFRESH_REQUEST.test(path)) {
    siteRefreshSeenAt = Date.now();
    siteOpening?.release();
    return null;
  }
  if (!siteOpening) return null;
  const verb = method.toUpperCase();
  if (verb === "GET" ? SITE_DEFERRED_WHILE_OPENING.test(path) : verb === "POST" && DEFERRED_POST_WHILE_OPENING.test(path)) {
    return siteOpening.promise;
  }
  return null;
}

function openingWait(path: string, method: string): Promise<void> | null {
  if (!opening) return null;
  const verb = method.toUpperCase();
  if (verb === "GET" ? DEFERRED_WHILE_OPENING.test(path) : verb === "POST" && DEFERRED_POST_WHILE_OPENING.test(path)) {
    return opening.promise;
  }
  return null;
}

/**
 * Before an API request goes out: what it waits for first (a held read), or
 * null. A launch's import lets the held reads go once it is itself handed to
 * the network (the next task: its fetch is queued for a connection first).
 */
export function launchPriorityWait(path: string, method: string): Promise<void> | null {
  const whileOpening = openingWait(path, method);
  if (whileOpening) return whileOpening;
  const whileSiteOpening = siteOpeningWait(path, method);
  if (whileSiteOpening) return whileSiteOpening;
  const current = currentHold();
  if (!current) return null;
  const bare = path.split("?")[0];
  const verb = method.toUpperCase();
  if ((verb === "PUT" || verb === "POST") && LAUNCH_IMPORT.test(bare)) {
    window.setTimeout(() => current.release(), 0);
    return null;
  }
  return DEFERRED_UNTIL_IMPORT.test(path) ? current.promise : null;
}

/** Tests: a fresh page load. */
export function forgetLaunchPriorityForTests(): void {
  hold?.release();
  hold = null;
  done = false;
  opening?.release();
  opening = null;
  siteOpening?.release();
  siteOpening = null;
  siteRefreshSeenAt = Number.NEGATIVE_INFINITY;
}
