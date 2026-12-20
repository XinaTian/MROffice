"use client";






















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useSyncExternalStore } from "react";

type Listener = () => void;

/** Per window: what each source holds (only sources holding something). */
const held = new Map<string, Map<string, number>>();
const listeners = new Map<string, Set<Listener>>();

function tell(windowId: string): void {
  const hearing = listeners.get(windowId);
  if (!hearing) return;
  for (const listener of Array.from(hearing)) {
    try {
      listener();
    } catch {
      // one listener's failure is not the others'
    }
  }
}

/**
 * `source` holds `count` inputs of window `windowId` outside its document
 * now (the whole number it holds, not a change to it). 0 -- or anything that
 * is not a positive number -- clears the source. Listeners are told only when
 * the source's number changed.
 */
export function reportInputOutsideDocument(windowId: string, source: string, count: number): void {
  if (!windowId || !source) return;
  const next = Number.isFinite(count) && count > 0 ? Math.floor(count) : 0;
  const sources = held.get(windowId);
  const before = sources?.get(source) ?? 0;
  if (next === before) return;
  if (next === 0) {
    sources?.delete(source);
    if (sources && sources.size === 0) held.delete(windowId);
  } else if (sources) {
    sources.set(source, next);
  } else {
    held.set(windowId, new Map([[source, next]]));
  }
  tell(windowId);
}

/** How many inputs window `windowId` holds outside its document, all sources together. */
export function inputOutsideDocument(windowId: string | null | undefined): number {
  const sources = windowId ? held.get(windowId) : undefined;
  if (!sources) return 0;
  let total = 0;
  for (const count of sources.values()) total += count;
  return total;
}

/** Whether any window of this tab holds input outside its document (leaving the tab would leave it behind). */
export function anyInputOutsideDocument(): boolean {
  return held.size > 0;
}

/** `listener` is called whenever a source of window `windowId` reports another number. Returns its release. */
export function subscribeInputOutsideDocument(windowId: string, listener: Listener): () => void {
  let hearing = listeners.get(windowId);
  if (!hearing) {
    hearing = new Set();
    listeners.set(windowId, hearing);
  }
  hearing.add(listener);
  return () => {
    const still = listeners.get(windowId);
    if (!still) return;
    still.delete(listener);
    if (still.size === 0) listeners.delete(windowId);
  };
}







export interface InputOutsideDocumentActions {
  /**
   * All this source holds for the window now, as text to show and to copy.
   * The format is the source's own (the spreadsheet names each cell, one
   * paragraph an input); the prompt joins the sources' texts as they are, a
   * blank line between.
   */
  text(): string;
  /**
   * Puts all it holds into the document at the author's own place. True (or a
   * promise of it) only once every input of this source is in the document
   * and the source has reported 0. A source may have no insert at all (the
   * spreadsheet's held typing goes back to its cells by itself once the
   * import is done).
   */
  insert?(): boolean | Promise<boolean>;
  /** Whether `insert` has a place of the author's own to put it at now (Docs: a caret they put in this editor's body). Absent: it has, whenever there is an `insert`. */
  canInsert?(): boolean;
  /** Why this source cannot insert now, in its own words and the window's language ("Click in the text where it should go, then press Insert."; "It goes back to its cell when the import is done"). Shown beside the disabled press. */
  insertUnavailable?(): string | null;
  /**
   * Whether every input this source holds has a copy on this device that
   * comes back to the author at the window's next opening. Worked out when
   * asked, and it may act: a source flushes what it has not written yet
   * first (synchronously) and then answers; one input it could not write is
   * false. The prompt asks once as it opens and once more when the author
   * presses "Close anyway" -- more may have been typed in between -- and the
   * second answer decides the words and whether the close goes on.
   */
  keptOnDevice(): boolean;
}

const actionsOf = new Map<string, Map<string, InputOutsideDocumentActions>>();

/** `source` says what it can do with the input it holds for window `windowId` (replacing what it said before). Returns its release. */
export function registerInputOutsideDocumentActions(windowId: string, source: string, actions: InputOutsideDocumentActions): () => void {
  if (!windowId || !source) return () => undefined;
  let sources = actionsOf.get(windowId);
  if (!sources) actionsOf.set(windowId, sources = new Map());
  sources.set(source, actions);
  return () => {
    const still = actionsOf.get(windowId);
    if (still?.get(source) !== actions) return;
    still.delete(source);
    if (still.size === 0) actionsOf.delete(windowId);
  };
}

/** What the prompt of a window holding input outside its document can offer, all its holding sources together. */
export interface InputOutsideDocumentChoices {
  /** How many inputs (`inputOutsideDocument`). */
  readonly count: number;
  /** The sources' texts as each gave it, a blank line between. */
  readonly text: string;
  /** Every holding source can insert now. */
  readonly canInsert: boolean;
  /** The words of each source that cannot insert now (its own; a source that gave none is not in it). */
  readonly insertUnavailable: readonly string[];
  /** Every holding source says all it holds has a copy on this device (asked now: see `keptOnDevice`). */
  readonly keptOnDevice: boolean;
  /** Each holding source inserts in turn; true once all did and the window holds nothing outside its document. */
  insertAll(): Promise<boolean>;
}

/**
 * The choices for window `windowId` now. Only sources holding something are
 * asked. A source holding input that registered no actions can neither be
 * shown, inserted nor trusted to have kept it: nothing to copy from it, no
 * insert, not kept on this device.
 */
export function inputOutsideDocumentChoices(windowId: string | null | undefined): InputOutsideDocumentChoices {
  const holding = windowId ? Array.from(held.get(windowId)?.keys() ?? []) : [];
  const said = windowId ? actionsOf.get(windowId) : undefined;
  const texts: string[] = [];
  const unavailable: string[] = [];
  let canInsert = holding.length > 0;
  let keptOnDevice = holding.length > 0;
  for (const source of holding) {
    const actions = said?.get(source);
    if (!actions) {
      canInsert = false;
      keptOnDevice = false;
      continue;
    }
    let able = false;
    try {
      // (Kept first: it may flush, and what the others read is then what is written.)
      if (!actions.keptOnDevice()) keptOnDevice = false;
      const text = actions.text();
      if (text.trim()) texts.push(text);
      able = Boolean(actions.insert) && (actions.canInsert ? actions.canInsert() : true);
      if (!able) {
        const why = actions.insertUnavailable?.();
        if (why) unavailable.push(why);
      }
    } catch {
      able = false;
      keptOnDevice = false;
    }
    if (!able) canInsert = false;
  }
  return {
    count: inputOutsideDocument(windowId),
    text: texts.join("\n\n"),
    canInsert,
    insertUnavailable: unavailable,
    keptOnDevice,
    insertAll: async () => {
      if (!windowId) return false;
      for (const source of Array.from(held.get(windowId)?.keys() ?? [])) {
        const actions = actionsOf.get(windowId)?.get(source);
        if (!actions?.insert || (actions.canInsert && !actions.canInsert())) return false;
        let typed = false;
        try {
          typed = await actions.insert();
        } catch {
          typed = false;
        }
        if (!typed) return false;
      }
      return inputOutsideDocument(windowId) === 0;
    },
  };
}

/** Windows whose author chose to close them with input held outside the document (`answerInputOutsideDocument`). */
const answered = new Set<string>();

/**
 * The author answered the prompt for window `windowId` with "Close anyway"
 * (`closing` true): for the close now going on the input held outside its
 * document is no longer a reason to ask or to wait -- the window's own unsaved
 * changes still are. False takes the answer back (the close did not go on).
 */
export function answerInputOutsideDocument(windowId: string, closing: boolean): void {
  if (!windowId) return;
  if (closing) answered.add(windowId);
  else answered.delete(windowId);
}

/** Whether window `windowId` holds input outside its document that its author has not chosen to close over. */
export function inputOutsideDocumentUnanswered(windowId: string | null | undefined): boolean {
  return Boolean(windowId) && inputOutsideDocument(windowId) > 0 && !answered.has(windowId as string);
}

/** Sources that count what they hold from the page itself (a notice standing in a window). */
const recounters = new Set<() => void>();

/**
 * A source that counts from the page (its notices in the window's element)
 * says how to count again. It is asked when a window leaves the desk
 * (`recountInputOutsideDocument`): the window's element goes with whatever
 * stood in it and nothing of the page tells the source, so its number would
 * stand for a window that is no more -- and the tab would ask before leaving
 * for input no window shows. Returns its release.
 */
export function onRecountInputOutsideDocument(recount: () => void): () => void {
  recounters.add(recount);
  return () => {
    recounters.delete(recount);
  };
}

/** Every source that counts from the page counts again (a window went, or came back). */
export function recountInputOutsideDocument(): void {
  for (const recount of Array.from(recounters)) {
    try {
      recount();
    } catch {
      // one source's failure is not the others'
    }
  }
}

const none = () => 0;
const nothingToHear = () => () => undefined;

/** The total of window `windowId`, kept current (0 with no window). */
export function useInputOutsideDocument(windowId: string | null | undefined): number {
  const subscribe = useCallback(
    (listener: Listener) => (windowId ? subscribeInputOutsideDocument(windowId, listener) : nothingToHear()),
    [windowId],
  );
  const read = useCallback(() => inputOutsideDocument(windowId), [windowId]);
  return useSyncExternalStore(subscribe, read, none);
}











export function statusLabelWithInputOutside(label: string, plainSaved: boolean, outside: string | null | undefined): string {
  if (!outside) return label;
  return plainSaved || !label ? outside : `${label} · ${outside}`;
}
