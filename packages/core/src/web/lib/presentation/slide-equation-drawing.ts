/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { officeMathLatex } from "../../components/console/editor/extensions/officeMathSpacing";
import italicCorrections from "../office-fonts/math-faces/italic-corrections.json";
import { officePrivateSymbol } from "../spreadsheet/office-symbol-fonts";

/** What KaTeX is given to draw a slide's equation from. */
export function slideEquationLatex(latex: string): string {
  return officeMathLatex(latex)
    
    .replace(/\{\\left/g, "\\mathopen{}{\\left")
    .replace(/[\uf020-\uf0ff]/g, (code) => officePrivateSymbol("Symbol", code))
    .replace(/(\d),(?=\d)/g, "$1{,}")
    // Words keep a percent sign and an ampersand as typed; to KaTeX they are a comment and an alignment point.
    .replace(/\\text\{[^{}]*\}/g, (words) => words.replace(/(\\[\s\S])|[%&]/g, (sign, command: string | undefined) => command ?? `\\${sign}`))
    .replace(/\\([\s\S])|,\s*\\[;]/g, (whole, name: string | undefined) => (name === undefined ? "," : name === ";" ? "\\ " : whole))
    // A prime read as its own superscript (`m:sSup` of a prime) stands where a prime does, not raised twice.
    .replace(/\^\{\{\}('+)\}/g, (_whole, primes: string) => `^{${"\\prime".repeat(primes.length)}}`);
}

const CORRECTIONS: Readonly<Record<string, number>> = italicCorrections;
const ITALIC_LETTERS = /<span class="(mord mathnormal[^"]*)"(?: style="([^"]*)")?>([^<]*)<\/span>(?=(<span class="mord(?: mathnormal[^"]*"|"><span class="mord mathnormal))?)/g;

/** KaTeX's markup of the equation, each italic letter leaning by Cambria Math's own correction. */
export function slideEquationMarkup(markup: string): string {
  return markup.replace(ITALIC_LETTERS, (_whole, classes: string, style: string | undefined, text: string, italicNext: string | undefined) => {
    const lean = italicNext ? 0 : CORRECTIONS[Array.from(text).pop() ?? ""] ?? 0;
    const css = `${(style ?? "").replace(/(^|;)margin-right:[^;]*;?/, "$1")}${lean ? `margin-right:${lean}em;` : ""}`;
    return `<span class="${classes}"${css ? ` style="${css}"` : ""}>${text}</span>`;
  });
}
