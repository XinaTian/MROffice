/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** A percentage spacing of a size is a share of its line (the API reader's `_PPTX_PERCENT_SPACING_LINE`). */
const PERCENT_SPACING_LINE = 1.2;
const SPACING_KEYS = ["spaceBefore", "spaceAfter"] as const;

type Rec = Record<string, unknown>;

const record = (value: unknown): Rec | null =>
  value && typeof value === "object" && !Array.isArray(value) ? (value as Rec) : null;
const finite = (value: unknown): value is number => typeof value === "number" && Number.isFinite(value);

const drawnAt = (percent: number, size: number) =>
  Math.round(Math.min(1584, (percent / 100) * size * PERCENT_SPACING_LINE) * 100) / 100;

/** A row's largest size as the page states it, or null where it does not (or the box is drawn shrunk). */
function largestSize(block: Rec, row: Rec): number | null {
  const scale = record(record(block.source)?.nativeAutofitReceipt)?.fontScale;
  if (finite(scale) && scale !== 100_000) return null;
  const box = record(block.style)?.fontSize ?? block.fontSize;
  const runs = (Array.isArray(row.runs) ? row.runs : [])
    .map(record)
    .filter((run): run is Rec => run !== null && typeof run.text === "string" && run.text !== "");
  const sizes =
    runs.length > 0 ? runs.map((run) => record(run.style)?.fontSize ?? box) : [row.text ? box : row.endFontSize ?? box];
  return sizes.every(finite) ? Math.max(...(sizes as number[])) : null;
}

const rowsOf = (block: Rec): Rec[] => {
  const rows = Array.isArray(block.paragraphs) ? block.paragraphs.map(record) : null;
  return rows && rows.length > 0 && rows.every((row) => row !== null) ? (rows as Rec[]) : [block];
};










export interface DrawnSpacingBox {
  /** `source.nativeSpacingPercents`, when the import names them. */
  readonly percents: readonly number[];
  /** The box's own size, points. */
  readonly fontSize?: number;
  /** `a:normAutofit@fontScale`, of 1. */
  readonly fontScale?: number;
}

/** The box's side of {@link powerPointDrawnSpacing}. */
export function drawnSpacingBox(block: unknown): DrawnSpacingBox {
  const value = record(block);
  const source = record(value?.source);
  const stated = source?.nativeSpacingPercents;
  const scale = record(source?.nativeAutofitReceipt)?.fontScale;
  const size = record(value?.style)?.fontSize ?? value?.fontSize;
  return {
    percents: Array.isArray(stated) ? stated.filter(finite) : [],
    ...(finite(size) && size > 0 ? { fontSize: size } : {}),
    ...(finite(scale) && scale > 0 && scale < 100_000 ? { fontScale: scale / 100_000 } : {}),
  };
}

/** The points PowerPoint draws a paragraph's spacing of `points` at, its text of `sizes` points (none known: as stated). */
export function powerPointDrawnSpacing(points: number, sizes: readonly number[], box: DrawnSpacingBox): number {
  if (!(points > 0) || Math.abs(points - Math.round(points)) < 0.004) return points;
  const stated = sizes.length > 0 ? sizes : box.fontSize !== undefined ? [box.fontSize] : [];
  if (stated.length === 0) return points;
  const largest = Math.max(...stated);
  const scaled = box.fontScale !== undefined ? largest * box.fontScale : largest;
  // A share of the type as read: its size, or the shrunk one, rounded to a whole point or not.
  const bases = [...new Set([largest, scaled, Math.floor(scaled + 0.5)])];
  const isShare = (percent: number) => bases.some((size) => Math.abs(drawnAt(percent, size) - points) < 0.006);
  // A page read before the import named its percentages: a multiple of 5 % is one.
  const shares = box.percents.length > 0
    ? box.percents
    : bases.map((size) => Math.round((points / (size * PERCENT_SPACING_LINE)) * 20) * 5).filter((percent) => percent > 0);
  return shares.some(isShare) ? points : Math.floor(points + 0.5 + 1e-6);
}

/** `block` with the percentage spacing of the rows whose size changed since `previous` recomputed; `block` itself when none did. */
export function blockWithSpacingPercentsFollowed<B>(block: B, previous: unknown): B {
  const now = record(block);
  const was = record(previous);
  if (!now || !was || now === was) return block;
  const stated = record(now.source)?.nativeSpacingPercents;
  const percents = Array.isArray(stated) ? stated.filter(finite) : [];
  if (percents.length === 0) return block;
  const rows = rowsOf(now);
  const rowsBefore = rowsOf(was);
  if (rows.length !== rowsBefore.length) return block;
  const followed = (key: string, value: unknown, before: unknown, sizes: number | null, sizesBefore: number | null) => {
    if (!finite(value) || value !== before || sizes === null || sizesBefore === null || sizes === sizesBefore) return undefined;
    const percent = percents.find((item) => Math.abs(drawnAt(item, sizesBefore) - value) < 0.006);
    return percent === undefined ? undefined : drawnAt(percent, sizes);
  };
  let changed = false;
  const next = rows.map((row, index) => {
    const before = rowsBefore[index]!;
    const patch: Rec = {};
    for (const key of SPACING_KEYS) {
      const value = followed(key, row[key], before[key], largestSize(now, row), largestSize(was, before));
      if (value !== undefined) patch[key] = value;
    }
    if (Object.keys(patch).length === 0) return row;
    changed = true;
    return { ...row, ...patch };
  });
  // The spacing the box states for rows that state none, all of one size.
  const oneSize = (block: Rec, items: Rec[]) => {
    const sizes = new Set(items.map((row) => largestSize(block, row)));
    return sizes.size === 1 ? [...sizes][0]! : null;
  };
  const style = record(now.style);
  const stylePatch: Rec = {};
  for (const key of SPACING_KEYS) {
    if (rows[0] !== now && rows.some((row) => row[key] !== undefined)) continue;
    const value = followed(key, style?.[key], record(was.style)?.[key], oneSize(now, rows), oneSize(was, rowsBefore));
    if (value !== undefined) stylePatch[key] = value;
  }
  const styled = Object.keys(stylePatch).length > 0;
  if (!changed && !styled) return block;
  return {
    ...(rows[0] === now ? next[0] : changed ? { ...now, paragraphs: next } : now),
    ...(styled ? { style: { ...style, ...stylePatch } } : {}),
  } as B;
}

/** The slides with every text box's percentage spacing following the sizes this edit changed. Blocks match by id. */
export function slidesWithSpacingPercentsFollowed<S extends { blocks?: readonly unknown[] }>(
  nextSlides: readonly S[],
  previousSlides: readonly S[],
): S[] {
  const previousById = new Map<unknown, unknown>();
  for (const slide of previousSlides) {
    for (const block of slide.blocks ?? []) {
      const value = record(block);
      if (value) previousById.set(value.id, value);
    }
  }
  return nextSlides.map((slide) => {
    let changed = false;
    const blocks = (slide.blocks ?? []).map((block) => {
      const next = blockWithSpacingPercentsFollowed(block, previousById.get(record(block)?.id));
      if (next !== block) changed = true;
      return next;
    });
    return changed ? { ...slide, blocks } : slide;
  }) as S[];
}
