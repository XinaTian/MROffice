/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Where the new-comment layer's stores are kept for each window and page, so a
 * box and its words outlive the editor under them (an unmount that is a
 * hand-over, not a close). A window really closed forgets its stores
 * (WindowManager's CLOSE_WINDOW): a window opened again with the same id finds
 * no old draft, and nothing stays in memory for a page nobody has open.
 */
const KEPT = new Map<string, { read: () => { open: boolean } }>();
const KEPT_MAX = 64;

export function keptNewCommentLayerStore<T extends { read: () => { open: boolean } }>(
  windowId: string,
  pageId: string,
  make: () => T,
): T {
  const key = `${windowId}|${pageId}`;
  const kept = KEPT.get(key);
  if (kept) return kept as T;
  const made = make();
  KEPT.set(key, made);
  if (KEPT.size > KEPT_MAX) {
    for (const [oldKey, store] of KEPT) {
      if (oldKey !== key && !store.read().open) { KEPT.delete(oldKey); break; }
    }
  }
  return made;
}

/** The window is closed for good: its stores (one for each page it showed) go. */
export function forgetKeptNewCommentLayerStores(windowId: string): void {
  const prefix = `${windowId}|`;
  for (const key of [...KEPT.keys()]) if (key.startsWith(prefix)) KEPT.delete(key);
}
