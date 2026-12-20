/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const TRAILING_SPACE_ATTRIBUTE = "data-ppt-trailing-spaces";

/** What a line of words ends on: spaces, then a break or the end of the paragraph. */
const ENDS_IN_SPACES = / (?:\n|[\u200b\s]*$)/;
const ALIGNED = /center|right|end/;

interface Hung { readonly span: HTMLElement; readonly width: number }

let canvas: CanvasRenderingContext2D | null | undefined;
function spaceWidth(css: CSSStyleDeclaration, document: Document): number {
  canvas ??= document.createElement("canvas").getContext("2d");
  if (!canvas) return 0;
  canvas.font = `${css.fontStyle} ${css.fontWeight} ${css.fontSize} ${css.fontFamily}`;
  const spacing = Number.parseFloat(css.letterSpacing);
  return canvas.measureText(" ").width + (Number.isFinite(spacing) ? spacing : 0);
}

/** The spans of `column` that end a line in spaces, each with the spaces' width. */
function hungSpaces(column: HTMLElement): Hung[] {
  const view = column.ownerDocument.defaultView;
  if (!view || !ENDS_IN_SPACES.test(column.textContent ?? "")) return [];
  const own = view.getComputedStyle(column);
  // A right-to-left line ends at its left: `start` and `end` are sides of their own there, left to the browser.
  if (own.direction === "rtl" || !ALIGNED.test(own.textAlign)) return [];
  const texts: Text[] = [];
  const walker = column.ownerDocument.createTreeWalker(column, 0x4);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = node as Text;
    // The zero-width character that stands for a last empty line.
    if (text.data && !text.parentElement?.closest("[data-trailing-line-box]")) texts.push(text);
  }
  const hung: Hung[] = [];
  let ends = true;
  for (let index = texts.length - 1; index >= 0; index -= 1) {
    const { data } = texts[index];
    const spaces: number = ends ? / *$/.exec(data)![0].length : 0;
    const span = texts[index].parentElement;
    if (spaces > 0 && span && span !== column && column.contains(span) && span.lastChild === texts[index]) {
      const width = spaces * spaceWidth(view.getComputedStyle(span), column.ownerDocument);
      if (width > 0) hung.push({ span, width });
    }
    // What stands before this text ends its line when this one opens with a break, or is spaces alone.
    ends = data.startsWith("\n") || (ends && spaces === data.length);
  }
  return hung;
}

/** Hang the spaces that end the lines of these columns; what a column hung before and no longer ends in is let go. */
export function hangTrailingSpaces(columns: Iterable<HTMLElement>): void {
  const plans = [...columns].map((column) => ({ column, hung: hungSpaces(column) }));
  for (const { column, hung } of plans) {
    const kept = new Set(hung.map(({ span }) => span));
    for (const span of column.querySelectorAll<HTMLElement>(`[${TRAILING_SPACE_ATTRIBUTE}]`)) {
      if (kept.has(span)) continue;
      span.style.marginInlineEnd = "";
      span.removeAttribute(TRAILING_SPACE_ATTRIBUTE);
    }
    for (const { span, width } of hung) {
      const margin = `${-Math.round(width * 1000) / 1000}px`;
      if (span.style.marginInlineEnd !== margin) span.style.marginInlineEnd = margin;
      span.setAttribute(TRAILING_SPACE_ATTRIBUTE, "");
    }
  }
}
