/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** The islands: where the keyboard may be in a document without its editor having it. */
const ISLAND_SELECTOR = "[data-toc-entry-text], [data-cover-field], [data-footnote-body]";
const NOTE_BODY_SELECTOR = "[data-footnote-body]";

/** Commands of the whole document: they act whatever the keyboard is in. */
const DOCUMENT_COMMANDS: ReadonlySet<string> = new Set([
  "trackChanges",
  "find",
  "findReplace",
  "goTo",
  "formattingMarks",
  "spellingAndGrammar",
  "nextProofingError",
  "revealFormatting",
  "toggleAllFieldCodes",
]);
/** What a note's body does itself with its own keys (pagedEditingExtension). */
const NOTE_BODY_COMMANDS: ReadonlySet<string> = new Set(["subscript", "superscript"]);

/** `window.__docsIslandCommandsOff = true`: shortcuts in an island do nothing, as before (A/B). */
export function islandCommandsOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsIslandCommandsOff?: boolean }).__docsIslandCommandsOff === true;
}

/** The island of the document on `surface` that has the keyboard (`active`), or null. */
export function documentIslandWithKeyboard(active: Element | null, surface: Element | null): HTMLElement | null {
  if (!active || !surface || islandCommandsOff()) return null;
  const island = active.closest<HTMLElement>(ISLAND_SELECTOR);
  if (!island || !surface.contains(island)) return null;
  // Typed into: the island (or what has the keyboard in it) editable, not the editor around it.
  const host = active.closest("[contenteditable]");
  const editable = active.matches("input, textarea") ||
    (host !== null && island.contains(host) && host.getAttribute("contenteditable") !== "false");
  return editable ? island : null;
}

/** What a Word command does pressed in `island`: run it, say it did not run, or leave the key to the island. */
export function islandCommandDecision(command: string, island: Element): "run" | "notRun" | "island" {
  if (DOCUMENT_COMMANDS.has(command)) return "run";
  if (island.matches(NOTE_BODY_SELECTOR) && NOTE_BODY_COMMANDS.has(command)) return "island";
  return "notRun";
}

const NOT_RUN_ATTR = "data-command-not-run";
/** How long the line that a command did not run stays. */
export const COMMAND_NOT_RUN_SHOWN_MS = 5_000;

/** Says, in the window of `element`, that the command pressed there did not run (`line`, the window's words). */
export function tellCommandNotRun(element: Element, line: string): void {
  const doc = element.ownerDocument;
  const host = element.closest<HTMLElement>(".wm-window") ?? null;
  const place = host ?? doc.body;
  place.querySelector(`[${NOT_RUN_ATTR}]`)?.remove();
  const notice = doc.createElement("div");
  notice.setAttribute(NOT_RUN_ATTR, "");
  notice.setAttribute("role", "status");
  notice.textContent = line;
  notice.style.cssText = `position:${host ? "absolute" : "fixed"};left:50%;bottom:16px;transform:translateX(-50%);z-index:2147483000;` +
    "max-width:min(520px,90%);padding:8px 12px;border-radius:8px;background:rgba(32,33,36,.92);color:#fff;font:13px/1.4 system-ui,sans-serif;pointer-events:none;box-shadow:0 2px 8px rgba(0,0,0,.3);";
  place.appendChild(notice);
  doc.defaultView?.setTimeout(() => notice.remove(), COMMAND_NOT_RUN_SHOWN_MS);
}
