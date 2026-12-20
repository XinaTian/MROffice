/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
interface EquationRun {
  readonly text: string;
  readonly math?: unknown;
}

/** Whether the run at `index` is all its paragraph holds but blanks: PowerPoint then sets an in-line equation as a display one. */
export function equationStandsAlone(runs: readonly EquationRun[], index: number): boolean {
  const ends = (text: string | undefined, side: 1 | -1): boolean | null => {
    const characters = side === 1 ? [...(text ?? "")] : [...(text ?? "")].reverse();
    for (const character of characters) {
      if (character === "\n" || character === "\v") return true;
      if (!/[\s\u200b]/u.test(character)) return false;
    }
    return null;
  };
  for (const side of [1, -1] as const) {
    for (let at = index + side; at >= 0 && at < runs.length; at += side) {
      if (runs[at]!.math) return false;
      const end = ends(runs[at]!.text, side);
      if (end === false) return false;
      if (end) break;
    }
  }
  return true;
}

/** Whether a paragraph's runs are one equation and blanks. */
export function runsAreOneEquation(runs: readonly EquationRun[] | null | undefined): boolean {
  const index = runs?.findIndex((run) => run.math) ?? -1;
  return index >= 0 && equationStandsAlone(runs!, index);
}
