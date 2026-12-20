/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** The reflection a paint gives its words, told to whatever draws it (`office-text-reflection-copy`) in a custom property. */
export const OFFICE_TEXT_REFLECTION = "--office-text-reflection";

export interface OfficeTextReflection {
  /** How much of the words shows at the baseline, and where the fade ends. */
  readonly opacity: number;
  readonly endOpacity: number;
  /** CSS px. */
  readonly blur: number;
  readonly distance: number;
  /** The share of the line's ascent the fade runs over, percent. */
  readonly size: number;
  /** The reflection's height to the words' (`a:reflection@sy`, 1 a true one). */
  readonly scale: number;
}

const FIELDS = ["opacity", "endOpacity", "blur", "distance", "size", "scale"] as const;

/** The property of a paint's own reflection; `none` for a paint without one, inside words that have. */
export function officeTextReflectionMark(
  reflection: { readonly opacity: number; readonly blur: number; readonly distance: number; readonly size?: number } | undefined,
  stated?: { readonly endAlpha?: number; readonly scaleY?: number } | undefined,
): Record<string, string> {
  if (!reflection) return { [OFFICE_TEXT_REFLECTION]: "none" };
  const scale = stated?.scaleY === undefined ? 1 : Math.abs(stated.scaleY) / 100_000;
  const values: OfficeTextReflection = {
    opacity: reflection.opacity, endOpacity: (stated?.endAlpha ?? 0) / 100_000, blur: reflection.blur, distance: reflection.distance,
    size: reflection.size ?? 40, scale: scale > 0 ? scale : 1,
  };
  return { [OFFICE_TEXT_REFLECTION]: FIELDS.map((field) => Math.round(values[field] * 10_000) / 10_000).join(" ") };
}

export function officeTextReflectionOf(value: string): OfficeTextReflection | null {
  const numbers = value.trim().split(/\s+/).map(Number);
  if (numbers.length !== FIELDS.length || !numbers.every((number) => Number.isFinite(number) && number >= 0)) return null;
  const [opacity, endOpacity, blur, distance, size, scale] = numbers;
  return opacity > 0 && size > 0 && scale > 0 ? { opacity, endOpacity, blur, distance, size, scale } : null;
}
