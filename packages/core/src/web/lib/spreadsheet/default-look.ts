/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { lineStyleAt, type LineStyleMap } from "./line-styles";

/** What a sheet carries for its default format: alignment, fill, borders and
 *  number format of cellXfs[0], read by the importer (reading 496). */
export type DefaultStyle = object;

export interface DefaultLookSheet {
  cells?: Readonly<Record<string, { readonly style?: object | null } | undefined>>;
  rowStyles?: LineStyleMap;
  columnStyles?: LineStyleMap;
  defaultStyle?: DefaultStyle;
}

export interface CellLook {
  /** The style the position is drawn with; undefined draws Excel's built-in default. */
  display: object | undefined;
  /** The style an edit at the position starts from (the same look, as a style to add to). */
  editBase: object | undefined;
  /** Where the look comes from. */
  source: "cell" | "line" | "default" | "none";
}

function nonEmpty(style: unknown): style is object {
  return typeof style === "object" && style !== null && !Array.isArray(style) && Object.keys(style).length > 0;
}

/**
 * The look at (row, col). `useDefault` is the editor's xlsxDefaultLook switch:
 * off, a cell with no style of its own and a position with no line format draw
 * the built-in default as before.
 */
export function cellLookAt(sheet: DefaultLookSheet, row: number, col: number, useDefault = true): CellLook {
  const fallback = useDefault && nonEmpty(sheet.defaultStyle) ? sheet.defaultStyle : undefined;
  const cell = sheet.cells?.[`${row}:${col}`];
  if (cell) {
    if (nonEmpty(cell.style)) return { display: cell.style, editBase: cell.style, source: "cell" };
    return fallback ? { display: fallback, editBase: fallback, source: "default" } : { display: undefined, editBase: undefined, source: "none" };
  }
  const line = lineStyleAt(sheet.rowStyles, sheet.columnStyles, row, col);
  if (nonEmpty(line)) return { display: line, editBase: line, source: "line" };
  return fallback ? { display: fallback, editBase: fallback, source: "default" } : { display: undefined, editBase: undefined, source: "none" };
}

let defaultLookSwitch: boolean | undefined;






export function xlsxDefaultLookEnabled(): boolean {
  // No window: the command host that runs an AI's or a script's edits, a test.
  // On there too, as in the window by default: only a sheet the server read
  
  // Bold and Fill on a cell of xf 0's look lost its centring through the
  // command layer, where this answered off).
  if (typeof window === "undefined") return true;
  if (defaultLookSwitch !== undefined) return defaultLookSwitch;
  let asked = new RegExp("[?&]xlsxDefaultLook=([01])").exec(window.location.search)?.[1] ?? null;
  if (asked === null) {
    try { asked = window.localStorage.getItem("mrai.xlsxDefaultLook"); } catch { asked = null; }
  }
  // On unless asked off (`?xlsxDefaultLook=0`, or the stored "0"): the server
  // reads the default format from the same release (XLSX_DEFAULT_LOOK).
  defaultLookSwitch = asked !== "0";
  return defaultLookSwitch;
}

/** A default look a position with no cell shows at all: a fill or a border.
 *  An alignment or a number format shows nothing on an empty position. */
function showsOnEmpty(style: object): boolean {
  const look = style as Record<string, unknown>;
  return Boolean(look.backgroundColor || look.fillPattern || look.fillGradient || look.borderEdges ||
    look.borderTop || look.borderBottom || look.borderLeft || look.borderRight || look.borderDiagonal);
}

const dressedByDefault = new WeakMap<object, WeakMap<object, object>>();
const blankOfDefault = new WeakMap<object, object>();

/**
 * The cell the grid draws at (row, col) given what it would draw without xf 0
 * (`cell`: the sheet's own cell, else its line blank), with xf 0's look on a
 * cell holding no style of its own and, where that look shows on an empty
 * position, on a position with no cell inside the sheet's extent. For drawing
 * only: the objects are shared and never written back.
 */
export function gridCellWithDefaultLook<C extends object>(
  sheet: DefaultLookSheet & { rowCount?: number; columnCount?: number },
  row: number,
  col: number,
  cell: C | undefined,
): C | undefined {
  const look = sheet.defaultStyle;
  if (!nonEmpty(look)) return cell;
  if (cell) {
    if (nonEmpty((cell as { style?: unknown }).style)) return cell;
    let dressed = dressedByDefault.get(look);
    if (!dressed) { dressed = new WeakMap(); dressedByDefault.set(look, dressed); }
    let worn = dressed.get(cell);
    if (!worn) { worn = { ...cell, style: look }; dressed.set(cell, worn); }
    return worn as C;
  }
  if (!showsOnEmpty(look)) return undefined;
  if (row >= (sheet.rowCount ?? 0) || col >= (sheet.columnCount ?? 0)) return undefined;
  let blank = blankOfDefault.get(look);
  if (!blank) { blank = { value: "", kind: "text", style: look }; blankOfDefault.set(look, blank); }
  return blank as C;
}












export function copiedCellStyle<S extends object>(
  sheet: DefaultLookSheet,
  cell: { readonly style?: S | null } | undefined,
  useDefault = true,
): S | undefined {
  if (!cell) return undefined;
  if (nonEmpty(cell.style)) return cell.style;
  return useDefault && nonEmpty(sheet.defaultStyle) ? (sheet.defaultStyle as S) : (cell.style ?? undefined);
}












export function entryStyleOverDefaultLook<S extends object>(
  defaultStyle: DefaultStyle | undefined,
  before: object | null | undefined,
  next: S | undefined,
  useDefault = xlsxDefaultLookEnabled(),
): S | undefined {
  if (!useDefault || !nonEmpty(next) || nonEmpty(before) || !nonEmpty(defaultStyle)) return next;
  const look = defaultStyle as { themeColors?: object };
  const added = next as { themeColors?: object };
  const bindings = { ...(look.themeColors ?? {}), ...(added.themeColors ?? {}) };
  return { ...look, ...added, ...(Object.keys(bindings).length > 0 ? { themeColors: bindings } : {}) } as S;
}
