/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export type PdfTurn = Readonly<{ page: number; rotation: number }>;
export type PdfTurnsAhead = Readonly<{ transforms: readonly PdfTurn[]; base: readonly PdfTurn[]; at: number }>;
export type PdfTurnPress = Readonly<{ page: number; direction: "clockwise" | "counterclockwise" | "half-turn" }>;

/** Turns older than this are not put back: the reader has moved on. */
export const PDF_TURNS_AHEAD_KEEP_MS = 30 * 60_000;

const key = (pageId: string) => `mrai-pdf-turns-ahead:${pageId}`;

function storage(): Storage | null {
  try {
    return typeof window === "undefined" ? null : window.sessionStorage;
  } catch {
    return null;
  }
}

const turnList = (value: unknown): PdfTurn[] | null => {
  if (!Array.isArray(value)) return null;
  const turns: PdfTurn[] = [];
  for (const entry of value) {
    const page = (entry as { page?: unknown } | null)?.page, rotation = (entry as { rotation?: unknown } | null)?.rotation;
    if (typeof page !== "number" || !Number.isSafeInteger(page) || page < 1 || typeof rotation !== "number" ||
      !Number.isFinite(rotation)) return null;
    turns.push({ page, rotation });
  }
  return turns;
};

export function keepPdfTurnsAhead(pageId: string, turns: Readonly<{ transforms: readonly PdfTurn[]; base: readonly PdfTurn[] }>,
  now = Date.now()): void {
  const store = storage();
  if (!store || !pageId) return;
  try {
    store.setItem(key(pageId), JSON.stringify({
      transforms: turns.transforms.map(({ page, rotation }) => ({ page, rotation })),
      base: turns.base.map(({ page, rotation }) => ({ page, rotation })),
      at: now,
    }));
  } catch { /* a full or blocked store keeps nothing: the turn is written as before */ }
}

export function readPdfTurnsAhead(pageId: string, now = Date.now()): PdfTurnsAhead | null {
  const store = storage();
  if (!store || !pageId) return null;
  try {
    const parsed = JSON.parse(store.getItem(key(pageId)) ?? "null") as { transforms?: unknown; base?: unknown; at?: unknown } | null;
    const transforms = turnList(parsed?.transforms), base = turnList(parsed?.base);
    const at = parsed?.at;
    if (!transforms || !base || typeof at !== "number" || now - at > PDF_TURNS_AHEAD_KEEP_MS || at > now + 60_000) return null;
    return { transforms, base, at };
  } catch {
    return null;
  }
}

export function clearPdfTurnsAhead(pageId: string): void {
  try { storage()?.removeItem(key(pageId)); } catch { /* nothing kept */ }
}

const quarter = (rotation: number) => ((Math.round(rotation / 90) * 90) % 360 + 360) % 360;

/**
 * The presses that turn the pages as the page now holds them (`saved`) into
 * the turns kept ahead of their write. Empty: the page holds them already
 * (the write landed before the reload). Null: a page holds a turn that is
 * neither the one the presses were made on nor the one they made -- another
 * window or tab turned it since, and its turn stands.
 */
export function pdfTurnsToRestore(saved: readonly PdfTurn[], kept: PdfTurnsAhead): PdfTurnPress[] | null {
  const of = (turns: readonly PdfTurn[], page: number) => quarter(turns.find((turn) => turn.page === page)?.rotation ?? 0);
  const pages = [...new Set([...saved, ...kept.transforms, ...kept.base].map((turn) => turn.page))].sort((a, b) => a - b);
  const presses: PdfTurnPress[] = [];
  for (const page of pages) {
    const now = of(saved, page), wanted = of(kept.transforms, page), before = of(kept.base, page);
    if (now === wanted) continue;
    if (now !== before) return null;
    const delta = (wanted - now + 360) % 360;
    presses.push({ page, direction: delta === 90 ? "clockwise" : delta === 270 ? "counterclockwise" : "half-turn" });
  }
  return presses;
}
