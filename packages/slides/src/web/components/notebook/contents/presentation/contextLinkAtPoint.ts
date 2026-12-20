/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { isMacPlatform } from "@mrnote/core/web/lib/mac-platform.ts";

/**
 * The link under a right click in a box being typed in (PPT-B414): PowerPoint
 * offers Open Hyperlink on a linked word whether the box is selected or its
 * text is being edited. A drawn word carries its link (`data-run-href`); the
 * editing surface does not, so the word is found by the character under the
 * pointer (or, failing that, the caret) and read from the block's runs.
 */

/**
 * The link a press follows while the deck is edited: PowerPoint follows a
 * linked word on Ctrl+click (Cmd+click on a Mac, where Ctrl+click is the right
 * click), and any other press is the editor's. The drawn word says its own
 * (`data-run-href`).
 */
export function followedTextLink(
  event: {
    readonly target: EventTarget | null; readonly button: number;
    readonly ctrlKey: boolean; readonly metaKey: boolean; readonly shiftKey: boolean; readonly altKey: boolean;
  },
  mac = isMacPlatform(),
): string | undefined {
  if (event.button !== 0 || event.shiftKey || event.altKey || !(mac ? event.metaKey : event.ctrlKey)) return undefined;
  return event.target instanceof Element ? event.target.closest<HTMLElement>("[data-run-href]")?.dataset.runHref || undefined : undefined;
}

interface RunLike {
  readonly text?: unknown;
  readonly style?: { readonly href?: unknown } | null;
}

/** The link of the run holding character `offset` of the runs' text. */
export function runHrefAtOffset(runs: readonly RunLike[], offset: number): string | undefined {
  let start = 0;
  for (const run of runs) {
    const end = start + String(run.text ?? "").length;
    if (offset >= start && offset < end) {
      const href = run.style?.href;
      return typeof href === "string" && href ? href : undefined;
    }
    start = end;
  }
  return undefined;
}

/** The character offset in `surface`'s text under the point, or null. */
export function textOffsetAtPoint(surface: HTMLElement, x: number, y: number): number | null {
  const doc = surface.ownerDocument;
  let node: Node | null = null;
  let offset = 0;
  const withPosition = doc as Document & {
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
  };
  const position = withPosition.caretPositionFromPoint?.(x, y);
  if (position) {
    node = position.offsetNode;
    offset = position.offset;
  } else {
    const range = doc.caretRangeFromPoint?.(x, y);
    if (range) {
      node = range.startContainer;
      offset = range.startOffset;
    }
  }
  if (!node || !surface.contains(node)) return null;
  const before = doc.createRange();
  before.setStart(surface, 0);
  before.setEnd(node, offset);
  return before.toString().length;
}

/** The link of the word under the point in an editing surface, if any. */
export function editingSurfaceLinkAt(
  surface: HTMLElement,
  runs: readonly RunLike[],
  x: number,
  y: number,
): string | undefined {
  if (surface instanceof HTMLTextAreaElement) return runHrefAtOffset(runs, surface.selectionStart);
  const at = textOffsetAtPoint(surface, x, y);
  if (at !== null) {
    // The character under the pointer, or the one before it at a word's end.
    return runHrefAtOffset(runs, at) ?? (at > 0 ? runHrefAtOffset(runs, at - 1) : undefined);
  }
  const selection = surface.ownerDocument.getSelection();
  if (selection && selection.rangeCount > 0 && surface.contains(selection.anchorNode)) {
    const range = surface.ownerDocument.createRange();
    range.setStart(surface, 0);
    range.setEnd(selection.anchorNode as Node, selection.anchorOffset);
    return runHrefAtOffset(runs, range.toString().length);
  }
  return undefined;
}
