/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect } from "react";
import type { Editor, JSONContent } from "@tiptap/core";

import {
  forgetAutoRecoverPreviewEdits,
  leaveAutoRecoverPreviewEdits,
  listAutoRecoverPreviewEdits,
  noteAutoRecoverOutcome,
  type AutoRecoverPreviewEdits,
} from "@mrnote/core/web/lib/autorecover-store.ts";
import { onRecountInputOutsideDocument, registerInputOutsideDocumentActions, reportInputOutsideDocument, type InputOutsideDocumentActions } from "@mrnote/core/web/lib/input-outside-document.ts";
import {
  applyAuthorsBlocksApart,
  applyPreviewEdits,
  previewEditsText,
  refusalWhy,
  type PreviewEdit,
} from "./preview-edits";

function textOfJson(node: JSONContent): string {
  if (typeof node.text === "string") return node.text;
  return (node.content ?? []).map(textOfJson).join("");
}

/** The blocks of the first pages each edit names (`applyPreviewEdits` reads them whole). */
function namedBlocks(edits: readonly PreviewEdit[], blocks: number): Set<number> {
  const named = new Set<number>();
  for (const edit of edits) {
    if (edit.kind === "insert") {
      if (edit.after >= 0) named.add(edit.after);
      else if (blocks > 0) named.add(0);
    } else {
      named.add(edit.at);
    }
  }
  return named;
}

/**
 * The first pages as read, condensed for keeping: the blocks the edits name
 * whole (their attrs are the reference of a change), every other block by its
 * kind and words only -- all that pairing them with the page reads.
 */
export function condensedPreviewInitial(initial: readonly JSONContent[], edits: readonly PreviewEdit[]): JSONContent[] {
  const named = namedBlocks(edits, initial.length);
  return initial.map((node, index) => {
    if (named.has(index)) return node;
    const text = textOfJson(node);
    return { type: node.type, ...(text ? { content: [{ type: "text", text }] } : {}) };
  });
}

/**
 * What was typed, given back to copy when it cannot be made in the page (the
 * notice a part's refused edit has), in the window that shows the page or
 * over the whole app. `dismissed` runs when the author copies it or closes it.
 */
export function offerPreviewTyped(
  windowElement: HTMLElement | null,
  text: string,
  labels: { readonly lead: string; readonly copy: string; readonly insert?: string } | null | undefined,
  dismissed?: () => void,
  /** Puts the words in the page at the author's caret (`typedInserter`); true when it did. */
  insert?: ((text: string) => boolean) | null,
): void {
  if (!text.trim()) {
    dismissed?.();
    return;
  }
  giveBack(windowElement, "import-preview-typed-offered", text, labels, dismissed, insert);
}

/**
 * The document's settings the author changed in the first pages that were not
 * kept (preview-unkept-settings), by name, and what was typed in them to copy:
 * the same notice, there until the author closes it.
 */
export function offerUnkeptSettings(
  windowElement: HTMLElement | null,
  line: string,
  text: string,
  copy: string,
): void {
  giveBack(windowElement, "import-preview-settings-not-kept", text, { lead: line, copy });
}

/** Under this name the notices here that hold words are counted as input a window holds outside its document (lib/input-outside-document). */
export const PREVIEW_TYPED_OUTSIDE_SOURCE = "docx-preview-typed";

 
function previewTypedReportsOutsideOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsPreviewTypedReportsOutsideOff?: boolean }).__docsPreviewTypedReportsOutsideOff === true;
}

/** The notices holding words, and the windows last told a number for them. */
const givenBack = new Set<HTMLElement>();
const givenBackCounted = new Set<string>();
const givenBackWatched = new WeakSet<Element>();
const givenBackActions = new Map<string, () => void>();
/** On a notice whose words still have their record on this device (until copied, inserted or closed). */
const KEPT_ATTR = "data-preview-typed-kept";

/**
 * What the notices holding words in window `windowId` can do with them, for
 * the prompt that closing the window opens (lib/input-outside-document
 * InputOutsideDocumentActions): read from the notices as they stand when
 * asked; Insert is each notice's own press.
 */
function givenBackActionsFor(windowId: string): InputOutsideDocumentActions {
  const mine = () => Array.from(givenBack).filter((notice) =>
    notice.isConnected && notice.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId === windowId);
  const press = (notice: HTMLElement) => notice.querySelector<HTMLButtonElement>('[data-testid="import-preview-typed-insert"]');
  return {
    text: () => mine().map((notice) => notice.querySelector("textarea")?.value ?? "").filter((text) => text.trim()).join("\n\n"),
    canInsert: () => {
      const notices = mine();
      return notices.length > 0 && notices.every((notice) => press(notice) !== null);
    },
    insert: () => {
      for (const notice of mine()) press(notice)?.click();
      reportGivenBack();
      return mine().length === 0;
    },
    // (No Insert on a notice: the page takes no typing now, or the notice is of settings. Its own line says what it is.)
    insertUnavailable: () => mine().find((notice) => press(notice) === null)?.firstElementChild?.textContent ?? null,
    keptOnDevice: () => {
      const notices = mine();
      return notices.length > 0 && notices.every((notice) => notice.hasAttribute(KEPT_ATTR));
    },
  };
}










function reportGivenBack(): void {
  const counts = new Map<string, number>();
  for (const notice of Array.from(givenBack)) {
    if (!notice.isConnected) {
      givenBack.delete(notice);
      continue;
    }
    const windowId = notice.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId;
    if (windowId && !previewTypedReportsOutsideOff()) counts.set(windowId, (counts.get(windowId) ?? 0) + 1);
  }
  for (const windowId of Array.from(givenBackCounted)) {
    if (counts.has(windowId)) continue;
    givenBackCounted.delete(windowId);
    givenBackActions.get(windowId)?.();
    givenBackActions.delete(windowId);
    reportInputOutsideDocument(windowId, PREVIEW_TYPED_OUTSIDE_SOURCE, 0);
  }
  for (const [windowId, count] of counts) {
    givenBackCounted.add(windowId);
    if (!givenBackActions.has(windowId)) {
      givenBackActions.set(windowId, registerInputOutsideDocumentActions(windowId, PREVIEW_TYPED_OUTSIDE_SOURCE, givenBackActionsFor(windowId)));
    }
    reportInputOutsideDocument(windowId, PREVIEW_TYPED_OUTSIDE_SOURCE, count);
  }
}

// (In the page only: a server module that imports this one holds lib/input-outside-document
// as a client reference, and calling it there fails the build of every route that reaches it.)
if (typeof window !== "undefined") onRecountInputOutsideDocument(reportGivenBack);

/** `notice` holds words in `place`: counted now, and again when a child of `place` comes or goes or its window's id changes. */
function countGivenBack(notice: HTMLElement, place: Element): void {
  givenBack.add(notice);
  if (!givenBackWatched.has(place) && typeof MutationObserver !== "undefined") {
    givenBackWatched.add(place);
    const watch = new MutationObserver(() => {
      reportGivenBack();
      if (!Array.from(givenBack).some((one) => place.contains(one))) {
        watch.disconnect();
        givenBackWatched.delete(place);
      }
    });
    watch.observe(place, { childList: true, attributes: true, attributeFilter: ["data-window-id"] });
  }
  reportGivenBack();
}

function giveBack(
  windowElement: HTMLElement | null,
  testId: string,
  text: string,
  labels: { readonly lead: string; readonly copy: string; readonly insert?: string } | null | undefined,
  dismissed?: () => void,
  insert?: ((text: string) => boolean) | null,
): void {
  const notice = document.createElement("div");
  notice.className = "note-editor-parts-notice";
  notice.setAttribute("role", "status");
  notice.setAttribute("data-testid", testId);
  notice.style.cssText = windowElement
    ? "position:absolute;left:16px;right:16px;bottom:16px;z-index:4"
    : "position:fixed;left:50%;bottom:24px;transform:translateX(-50%);width:min(560px,90vw);z-index:2147483000";
  // Another such notice stands there: above it, both read.
  const place = windowElement ?? document.body;
  const standing = Array.from(place.children).filter((child): child is HTMLElement =>
    child instanceof HTMLElement && child.classList.contains("note-editor-parts-notice") && /^import-preview-/.test(child.dataset.testid ?? ""));
  if (standing.length) notice.style.bottom = `${standing.reduce((sum, one) => sum + one.offsetHeight + 8, windowElement ? 16 : 24)}px`;
  const lead = document.createElement("div");
  lead.textContent = labels?.lead ?? "";
  const area = document.createElement("textarea");
  area.className = "note-editor-parts-notice__text";
  area.readOnly = true;
  area.rows = 3;
  area.value = text;
  const copy = document.createElement("button");
  copy.type = "button";
  copy.className = "note-editor-parts-notice__action";
  copy.textContent = labels?.copy ?? "Copy";
  // The words' record on this device stands until `dismissed` (its caller forgets it there): said on the notice,
  // for a window closed over it (the record gives them back at the page's next opening).
  if (dismissed) notice.setAttribute(KEPT_ATTR, "");
  copy.addEventListener("click", () => {
    void navigator.clipboard?.writeText(text).then(() => {
      notice.removeAttribute(KEPT_ATTR);
      dismissed?.();
    }, () => undefined);
  });
  const close = document.createElement("button");
  close.type = "button";
  close.className = "note-editor-parts-notice__action";
  close.textContent = "×";
  close.addEventListener("click", () => {
    notice.remove();
    dismissed?.();
  });
  if (text.trim()) notice.append(lead, area, copy);
  else notice.append(lead);
  if (insert && labels?.insert) {
    const put = document.createElement("button");
    put.type = "button";
    put.className = "note-editor-parts-notice__action";
    put.setAttribute("data-testid", "import-preview-typed-insert");
    put.textContent = labels.insert;
    // The caret stays where the author put it in the page.
    put.addEventListener("mousedown", (event) => event.preventDefault());
    put.addEventListener("click", () => {
      if (!insert(text)) return;
      notice.remove();
      dismissed?.();
    });
    notice.append(put);
  }
  notice.append(close);
  place.appendChild(notice);
  if (text.trim()) countGivenBack(notice, place);
}

/**
 * Puts words given back into the page at the author's caret, a paragraph for
 * each block they were typed in; undefined for a page that takes no input.
 */
export function typedInserter(editor: Editor | null | undefined): ((text: string) => boolean) | undefined {
  if (!editor || editor.isDestroyed || !editor.view || !editor.isEditable) return undefined;
  return (text) => {
    if (editor.isDestroyed || !editor.isEditable) return false;
    const lines = text.split(/\n{2,}/u).map((line) => line.replace(/\s*\n\s*/gu, " ")).filter((line) => line.trim());
    if (!lines.length) return false;
    try {
      const content = lines.length === 1
        ? { type: "text", text: lines[0]! }
        : lines.map((line) => ({ type: "paragraph", content: [{ type: "text", text: line }] }));
      return editor.chain().focus().insertContent(content).run();
    } catch {
      return false;
    }
  };
}








export function notePreviewHandOverRefused(why: string, blocks: number, result: "rescued" | "partly" | "refused"): void {
  trace(`counted ${result} why=${why} blocks=${blocks}`);
  try {
    const holder = window as Window & { __previewEditsRefused?: Record<string, number> };
    const counts = (holder.__previewEditsRefused ??= {});
    counts[`${result}:${why}`] = (counts[`${result}:${why}`] ?? 0) + 1;
  } catch {
    // counting never matters
  }
  noteAutoRecoverOutcome(`event=preview_handover result=${result} why=${why} blocks=${Math.min(blocks, 9999)}`);
}

/** How often a kept record's edits are tried while the page reads the parts they need. */
const RETRY_MS = 500;
/** How long after the page's opening they wait for its blocks (as the hand-over does once the page is open). */
const WAIT_MS = 2 * 60_000;

/** Records being made in a page by a view of this tab now (two windows of one page make them once). */
const replaying = new Set<string>();

/** A short trace, read by probes (`window.__previewEditsTrace`, as the preview's). */
function trace(step: string): void {
  try {
    const holder = window as Window & { __previewEditsTrace?: string[] };
    (holder.__previewEditsTrace ??= []).push(`${Math.round(performance.now())}:recovery ${step}`);
    if (holder.__previewEditsTrace.length > 80) holder.__previewEditsTrace.shift();
  } catch {
    // tracing never matters
  }
}

function replay(editor: Editor, record: AutoRecoverPreviewEdits, stopped: () => boolean): void {
  const key = `${record.tab}|${record.entry}`;
  if (replaying.has(key)) return;
  replaying.add(key);
  const started = performance.now();
  const initial = record.initial as JSONContent[];
  const edits = record.edits as PreviewEdit[];
  trace(`found ${edits.length} edits of ${record.entry} (tab ${record.tab})`);
  const done = () => replaying.delete(key);
  const inWindow = () => (editor.view.dom as HTMLElement).closest<HTMLElement>(".wm-window");
  // The settings changed in those first pages were in no edit: told here, as
  // the hand-over tells them when the tab stays open.
  const tellUnkept = () => {
    const { unkept } = record;
    if (unkept && typeof unkept.line === "string" && typeof unkept.text === "string") {
      offerUnkeptSettings(inWindow(), unkept.line, unkept.text, record.labels?.copy ?? "Copy");
    }
  };
  const attempt = () => {
    // The view went (closed, or built anew): the record stays for the next one.
    if (stopped() || editor.isDestroyed || !editor.view) {
      done();
      return;
    }
    const waited = performance.now() - started > WAIT_MS;
    if (edits.length === 0) {
      // Words no edit carries (none was known as the author's): given back.
      trace(`typed words kept: ${record.typed?.length ?? 0} characters given back to copy`);
      tellUnkept();
      const windowElement = (editor.view.dom as HTMLElement).closest<HTMLElement>(".wm-window");
      offerPreviewTyped(windowElement, record.typed ?? "", record.labels, () => {
        forgetAutoRecoverPreviewEdits(record.entry, record.tab);
      }, typedInserter(editor));
      done();
      return;
    }
    if (!editor.isEditable && !waited) {
      window.setTimeout(attempt, RETRY_MS);
      return;
    }
    const placed: { focusAt?: number; reason?: string } = {};
    const outcome = editor.isEditable ? applyPreviewEdits(editor, initial, edits, placed) : "wait";
    if (outcome === "wait" && !waited) {
      window.setTimeout(attempt, RETRY_MS);
      return;
    }
    if (outcome === "applied") {
      trace("applied");
      tellUnkept();
      if (record.typed?.trim()) {
        // Words kept beside the edits (a block the preview editor reshaped): given back.
        leaveAutoRecoverPreviewEdits(record.entry, record.tab, []);
        const windowElement = (editor.view.dom as HTMLElement).closest<HTMLElement>(".wm-window");
        offerPreviewTyped(windowElement, record.typed, record.labels, () => {
          forgetAutoRecoverPreviewEdits(record.entry, record.tab);
        }, typedInserter(editor));
      } else {
        forgetAutoRecoverPreviewEdits(record.entry, record.tab);
      }
      done();
      return;
    }
    trace(`refused: ${placed.reason ?? (outcome === "wait" ? "waited out" : "?")}`);
    tellUnkept();
    const why = outcome === "wait" ? "waited_out" : refusalWhy(placed.reason);
    // Again with the author's blocks alone, each by itself where it must be:
    // what the page takes is made, the rest is kept and given back.
    const left = editor.isEditable ? applyAuthorsBlocksApart(editor, initial, edits, {}) : edits;
    const tried = edits.filter((edit) => edit.kind !== "delete").length;
    notePreviewHandOverRefused(why, edits.length, left.length === 0 ? "rescued" : left.length < tried ? "partly" : "refused");
    if (left.length === 0 && !record.typed) {
      forgetAutoRecoverPreviewEdits(record.entry, record.tab);
      done();
      return;
    }
    if (left.length !== edits.length) leaveAutoRecoverPreviewEdits(record.entry, record.tab, left);
    const windowElement = (editor.view.dom as HTMLElement).closest<HTMLElement>(".wm-window");
    offerPreviewTyped(windowElement, [previewEditsText(left), record.typed ?? ""].filter((text) => text.trim()).join("\n\n"), record.labels, () => {
      forgetAutoRecoverPreviewEdits(record.entry, record.tab);
    }, typedInserter(editor));
    done();
  };
  attempt();
}

/**
 * Makes the edits a closed tab (or a view of this tab that went) typed in the
 * page's import preview in `editor`, the page's own, once it holds the blocks
 * they need; or gives them back to copy. Returns a stop (the view goes: what is
 * not made yet stays kept for the next opening).
 */
export function recoverPreviewEdits(editor: Editor, pageId: string): () => void {
  let stopped = false;
  void listAutoRecoverPreviewEdits(pageId).then((records) => {
    for (const record of records) {
      if (stopped) return;
      replay(editor, record, () => stopped);
    }
  }, () => undefined);
  return () => {
    stopped = true;
  };
}

/**
 * `recoverPreviewEdits` for the page's editor once it holds its content.
 * `active`: a page of its own (not a preview, not a guest's), hydrated.
 */
export function usePreviewEditsRecovery(editor: Editor | null, pageId: string, active: boolean): void {
  useEffect(() => {
    if (!active || !editor || !pageId) return undefined;
    return recoverPreviewEdits(editor, pageId);
  }, [editor, pageId, active]);
}
