/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
let segmenter: Intl.Segmenter | null = null;
export function graphemes(text: string): { segment: string; index: number }[] {
  segmenter ??= typeof Intl !== "undefined" && "Segmenter" in Intl ? new Intl.Segmenter(undefined, { granularity: "grapheme" }) : null;
  if (!segmenter) return Array.from(text, (segment, index) => ({ segment, index }));
  return Array.from(segmenter.segment(text), ({ segment, index }) => ({ segment, index }));
}

/** The size a browser draws a lower-case letter's capital at where it makes the small capitals itself. */
const SMALL_CAPITAL = 0.7;






export function drawnCharacters(
  segment: string, style: Pick<CSSStyleDeclaration, "textTransform" | "fontVariantCaps">,
): readonly { readonly text: string; readonly size: number }[] {
  const upper = segment.toUpperCase();
  const small = style.fontVariantCaps === "small-caps" && upper !== segment;
  const text = small || style.textTransform === "uppercase" ? upper : style.textTransform === "lowercase" ? segment.toLowerCase() : segment;
  const size = small && style.textTransform !== "uppercase" ? SMALL_CAPITAL : 1;
  return text === segment ? [{ text, size }] : graphemes(text).map((part) => ({ text: part.segment, size }));
}
