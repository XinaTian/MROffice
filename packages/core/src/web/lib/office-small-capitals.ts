/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { CSSProperties } from "react";






export const SMALL_CAPITAL_SHARE = 0.8;

/** Text cut where its letters turn lower-case or back: what Small Caps draws at the smaller size, and what it leaves. */
export function smallCapitalPieces(text: string): { readonly text: string; readonly small: boolean }[] {
  const pieces: { text: string; small: boolean }[] = [];
  for (const character of text) {
    const small = character !== character.toUpperCase();
    const last = pieces[pieces.length - 1];
    if (last && last.small === small) last.text += character;
    else pieces.push({ text: character, small });
  }
  return pieces;
}

/** A stretch of small capitals inside its run's span: the run's own line box stands, and its own letters are kept in the text. */
export const SMALL_CAPITAL_CSS: CSSProperties = { fontSize: `${SMALL_CAPITAL_SHARE}em`, textTransform: "uppercase", lineHeight: 0 };
