/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// The names Word gives the drawings it inserts are Office's own words; the
// open-source editors name a new drawing by its kind.

export interface OfficeShapeNameKind {
  readonly drawingPreset: string;
  readonly textBox?: boolean;
  readonly group?: boolean;
  readonly freeform?: boolean;
  readonly arrowhead?: boolean;
}

export function officeShapeNameBase(kind: OfficeShapeNameKind, _locale: string | null | undefined): string {
  if (kind.group) return "Group";
  if (kind.textBox) return "Text Box";
  return "Shape";
}

const NUMBERED = /\s(\d{1,9})$/;

/** The number a drawing inserted now takes: past every number a drawing of the document carries, and past their count. */
export function officeDrawingNextNumber(
  names: Iterable<string | null | undefined>,
  ids: Iterable<number | null | undefined> = [],
  count = 0,
): number {
  let highest = Math.max(0, Math.floor(count));
  for (const name of names) {
    const match = typeof name === "string" ? NUMBERED.exec(name.trim()) : null;
    if (match) highest = Math.max(highest, Number(match[1]));
  }
  for (const id of ids) {
    if (typeof id === "number" && Number.isSafeInteger(id) && id > 0) highest = Math.max(highest, id);
  }
  return highest + 1;
}
