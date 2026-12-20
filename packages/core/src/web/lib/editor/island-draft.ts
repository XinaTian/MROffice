/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** How long the typing rests before the island is written. */
export const ISLAND_DRAFT_IDLE_MS = 300;

export interface IslandDraft {
  /** A key went into the island. */
  typed(): void;
  /** An input method is composing: nothing is written until it commits. */
  composing(on: boolean): void;
  /** Writes what the island holds, now. */
  flush(): void;
  /** The island was left: no more watching (the caller flushed first). */
  stop(): void;
}

/** The islands being typed into now, each with how to write it. */
interface OpenIslandDraft { element: HTMLElement; owner: () => Node | null; flush: () => void; unwritten: () => boolean }
const openIslandDrafts = new Set<OpenIslandDraft>();

/** Whether the island is of the document whose editor's element is `root`: in
 * it, or (a note drawn on its sheet, around the editor) named its owner. */
function islandIsOf(root: Node, open: OpenIslandDraft): boolean {
  return root.contains(open.element) || open.owner() === root;
}

/**
 * Writes every island under `root` (an editor's element) that is being typed
 * into, now. The document's host calls it before it reads the document for
 * someone else: a save taking its snapshot, the page or the window going
 * (the recovery copy and the last save are read from the document then), the
 * view turning read-only. An island's own listeners for the page hiding or
 * closing run after the host's, which had read the document without its
 * words by then.
 */
export function flushIslandDrafts(root: Node | null | undefined): void {
  if (!root) return;
  for (const open of Array.from(openIslandDrafts)) {
    if (islandIsOf(root, open)) open.flush();
  }
}

/** Whether an island under `root` holds typing no transaction has yet. */
export function islandDraftsUnwritten(root: Node | null | undefined): boolean {
  if (!root) return false;
  for (const open of openIslandDrafts) {
    if (open.unwritten() && islandIsOf(root, open)) return true;
  }
  return false;
}

/** The longest a rest waits before it is written, however dear the writing. */
export const ISLAND_DRAFT_IDLE_MAX_MS = 2_000;











export function islandDraftIdleMs(idleMs: number, lastWriteMs: number | undefined): number {
  if (lastWriteMs === undefined || !(lastWriteMs > 0)) return idleMs;
  return Math.max(idleMs, Math.min(ISLAND_DRAFT_IDLE_MAX_MS, Math.round(lastWriteMs * 10)));
}

/** Typing that never rests is written this long after the first key not yet
 * written, in a document of any length: a browser that dies takes five
 * seconds of an entry at most, not the minute typed without a pause. */
export const ISLAND_DRAFT_LONGEST_UNWRITTEN_MS = 5_000;

// What the last writing of an island cost, by the document it is in.
const lastIslandWriteMs = new WeakMap<object, number>();

export function watchIslandDraft(
  element: HTMLElement,
  write: () => void | boolean,
  options: { idleMs?: number; idleWrites?: () => boolean; now?: () => number; owner?: () => Node | null } = {},
): IslandDraft {
  const doc = element.ownerDocument;
  const view = doc.defaultView;
  const idleMs = options.idleMs ?? ISLAND_DRAFT_IDLE_MS;
  const now = options.now ?? (() => (typeof performance !== "undefined" ? performance.now() : Date.now()));
  // The document the island is in (its editor's root), else the page.
  const costKey = (): object => element.closest(".ProseMirror") ?? doc;
  // The clock of the longest wait (the timers' own; `now` when one is given).
  const wall = options.now ?? (() => Date.now());
  let firstUnwrittenAt: number | null = null;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let composing = false;
  let stopped = false;
  let unwritten = false;
  const flush = () => {
    if (timer !== null) clearTimeout(timer);
    timer = null;
    if (stopped) return;
    unwritten = false;
    firstUnwrittenAt = null;
    try {
      const began = now();
      // false: nothing was written (the island holds what it last wrote).
      if (write() !== false) lastIslandWriteMs.set(costKey(), now() - began);
    } catch {
      // The editor went first: nothing left to write into.
    }
  };
  const rest = () => {
    if (timer !== null) clearTimeout(timer);
    timer = null;
    if (!stopped) unwritten = true;
    if (!stopped && firstUnwrittenAt === null) firstUnwrittenAt = wall();
    if (stopped || composing || (options.idleWrites && !options.idleWrites())) return;
    // The rest, or what is left of the longest wait since the first key not
    // written, whichever ends first.
    const left = firstUnwrittenAt === null ? ISLAND_DRAFT_LONGEST_UNWRITTEN_MS
      : Math.max(0, firstUnwrittenAt + ISLAND_DRAFT_LONGEST_UNWRITTEN_MS - wall());
    timer = setTimeout(() => {
      timer = null;
      if (!composing) flush();
    }, Math.min(islandDraftIdleMs(idleMs, lastIslandWriteMs.get(costKey())), left));
  };
  const hidden = () => {
    if (doc.visibilityState === "hidden") flush();
  };
  const saveKey = (event: KeyboardEvent) => {
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === "s") flush();
  };
  doc.addEventListener("visibilitychange", hidden);
  view?.addEventListener("pagehide", flush);
  view?.addEventListener("beforeunload", flush);
  view?.addEventListener("keydown", saveKey, true);
  const open: OpenIslandDraft = { element, owner: options.owner ?? (() => null), flush, unwritten: () => unwritten };
  openIslandDrafts.add(open);
  return {
    typed: rest,
    composing: (on) => {
      composing = on;
      if (!on) rest();
    },
    flush,
    stop: () => {
      stopped = true;
      unwritten = false;
      firstUnwrittenAt = null;
      openIslandDrafts.delete(open);
      if (timer !== null) clearTimeout(timer);
      timer = null;
      doc.removeEventListener("visibilitychange", hidden);
      view?.removeEventListener("pagehide", flush);
      view?.removeEventListener("beforeunload", flush);
      view?.removeEventListener("keydown", saveKey, true);
    },
  };
}
