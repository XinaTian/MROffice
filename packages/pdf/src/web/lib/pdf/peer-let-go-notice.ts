/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export type PdfPeerLetGoNotice = Readonly<{
  /** The words of the edit not saved (a line retyped), when it had any. */
  words: string | null;
  /** They are kept as the line's draft: opening the line shows them. */
  retained: boolean;
  at: number;
}>;

const STORAGE_KEY = "mrai.pdf.peerLetGoNotice.v1";
/** A notice older than a day is not shown again. */
const MAX_AGE_MS = 24 * 60 * 60_000;
const MAX_WORDS = 2_000;
const MAX_PAGES = 20;

function readAll(): Record<string, PdfPeerLetGoNotice> {
  try {
    if (typeof sessionStorage === "undefined") return {};
    const parsed = JSON.parse(sessionStorage.getItem(STORAGE_KEY) ?? "{}") as unknown;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, PdfPeerLetGoNotice> : {};
  } catch {
    return {};
  }
}

function writeAll(all: Record<string, PdfPeerLetGoNotice>): void {
  try {
    if (typeof sessionStorage === "undefined") return;
    const entries = Object.entries(all).sort((left, right) => right[1].at - left[1].at).slice(0, MAX_PAGES);
    if (!entries.length) sessionStorage.removeItem(STORAGE_KEY);
    else sessionStorage.setItem(STORAGE_KEY, JSON.stringify(Object.fromEntries(entries)));
  } catch {
    // Blocked or full storage: the bar stands until the window goes.
  }
}

export function keepPdfPeerLetGoNotice(pageId: string,
  notice: Readonly<{ words: string | null; retained: boolean }>, now = Date.now()): PdfPeerLetGoNotice {
  // A notice still standing for the page (not closed yet) keeps its words:
  // edits let go one after the other -- eight words typed into one line,
  // each its own edit (rw0994) -- were each said over the one before, and
  // the bar showed the last edit's words alone.
  const all = pageId ? readAll() : {};
  const standing = pageId ? readPdfPeerLetGoNotice(pageId, now) : null;
  const kept: PdfPeerLetGoNotice = Object.freeze({
    words: joinPdfLetGoWords(standing?.words ?? null, notice.words?.trim() ? notice.words : null),
    retained: notice.retained || standing?.retained === true, at: now });
  if (pageId) writeAll({ ...all, [pageId]: kept });
  return kept;
}

/** The words of edits let go, each said once (a blank line between two
 * edits' words): words a later edit holds whole (the same line typed
 * further) are said as the later edit's; the oldest go first when they
 * outgrow the bar. */
export function joinPdfLetGoWords(standing: string | null, next: string | null): string | null {
  const said = (standing ?? "").split("\n\n").filter((words) => words.trim());
  const words = next?.trim() ? next.replace(/\n{2,}/g, "\n").slice(0, MAX_WORDS) : null;
  if (words !== null && !said.some((earlier) => earlier.includes(words))) {
    for (let index = said.length - 1; index >= 0; index -= 1) if (words.includes(said[index])) said.splice(index, 1);
    said.push(words);
  }
  while (said.length > 1 && said.join("\n\n").length > MAX_WORDS) said.shift();
  return said.length ? said.join("\n\n") : null;
}

export function readPdfPeerLetGoNotice(pageId: string, now = Date.now()): PdfPeerLetGoNotice | null {
  if (!pageId) return null;
  const kept = readAll()[pageId];
  if (!kept || typeof kept !== "object" || typeof kept.at !== "number" || now - kept.at > MAX_AGE_MS) return null;
  return Object.freeze({ words: typeof kept.words === "string" ? kept.words : null, retained: kept.retained === true, at: kept.at });
}

export function clearPdfPeerLetGoNotice(pageId: string): void {
  const all = readAll();
  if (!(pageId in all)) return;
  delete all[pageId];
  writeAll(all);
}
