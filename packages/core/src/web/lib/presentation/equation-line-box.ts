/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the typesetting measurement, a free compiled component of MR Office
// and not open source. Without it an equation on a slide keeps the line the
// browser gives it.

export interface EquationLineBox {
  readonly ascentEm: number;
  readonly descentEm: number;
}

export function presentationZoneLatex(latex: string): string {
  return latex;
}

export function presentationEquationLineBox(
  _latex: string,
  _display: boolean,
): { readonly box: EquationLineBox; readonly katex: { readonly up: number; readonly down: number } } | null {
  return null;
}

export const EQUATION_LINE_SHARE_VAR = "--presentation-equation-line-share";
export const EQUATION_LINE_GROWS_VAR = "--presentation-equation-line-grows";

export function equationLineVariables(_lineHeight: unknown): Record<string, string | number> {
  return {};
}

export function equationAtomLineCss(_latex: string, _display: boolean): { lineHeight: 0; marginTop: string; marginBottom: string } | null {
  return null;
}
