/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  DEFAULT_SPREADSHEET_COLUMN_WIDTH_PX,
  DEFAULT_SPREADSHEET_HEADER_HEIGHT_PX,
  DEFAULT_SPREADSHEET_HEADER_WIDTH_PX,
  DEFAULT_SPREADSHEET_ROW_HEIGHT_PX,
  offsetOfLine,
  type SizeMap,
} from "@mrnote/core/web/lib/spreadsheet/grid-sizing.ts";
import {
  EMU_PER_CSS_PIXEL,
  objectBoundsPixels,
  type DrawingObjectLike,
} from "./object-buttons";

/** The sheet fields that size its rows and columns (CSS pixels). */
export interface SortObjectsGrid {
  rowHeights?: SizeMap;
  columnWidths?: SizeMap;
  defaultRowHeight?: number;
  defaultColumnWidth?: number;
}

const positive = (value: unknown, fallback: number) =>
  typeof value === "number" && Number.isFinite(value) && value >= 0 ? value : fallback;

/**
 * `objects` after the rows of `span` are permuted (`destinationOf(source)`
 * is where source row `source` lands, or undefined when it does not move).
 * The same array when nothing travels.
 */
export function objectsAfterRowSort<O extends DrawingObjectLike>(
  objects: O[] | undefined,
  grid: SortObjectsGrid,
  span: { r1: number; r2: number; c1: number; c2: number },
  destinationOf: (sourceRow: number) => number | undefined,
): O[] | undefined {
  if (!objects?.length) return objects;
  const rowHeight = (row: number) =>
    positive(grid.rowHeights?.[row], positive(grid.defaultRowHeight, DEFAULT_SPREADSHEET_ROW_HEIGHT_PX));
  const colWidth = (column: number) =>
    positive(grid.columnWidths?.[column], positive(grid.defaultColumnWidth, DEFAULT_SPREADSHEET_COLUMN_WIDTH_PX));
  const rowTop = (row: number) => offsetOfLine(row, row, rowHeight);
  const left = offsetOfLine(span.c1, span.c1, colWidth);
  const right = offsetOfLine(span.c2 + 1, span.c2 + 1, colWidth);
  const epsilon = 0.01;
  let changed = false;
  const next = objects.map((object) => {
    // A grouped object travels only as its whole group; ours are kept apart.
    if ((object as { groupId?: unknown }).groupId || !object.anchor) return object;
    const bounds = objectBoundsPixels(object, colWidth, rowHeight);
    const top = bounds.top - DEFAULT_SPREADSHEET_HEADER_HEIGHT_PX;
    const x = bounds.left - DEFAULT_SPREADSHEET_HEADER_WIDTH_PX;
    if (x < left - epsilon || x + bounds.width > right + epsilon) return object;
    // One the file places by two markers reaching into the column after the
    // range stays, even ending right on its left edge, as one reaching into
    
    // probe p1-p4, CRITERIA XC-319: lines from C to AG at offset 0 over the
    // sort C5:AF25 stayed, zero height or not; ending 1 px inside AF they went
    // with their row). window.__xlsxSortColumnMarkerOff = true: by the drawn
    // box only, as before.
    if ((globalThis as { __xlsxSortColumnMarkerOff?: unknown }).__xlsxSortColumnMarkerOff !== true) {
      const toColumn = object.anchor.kind === "twoCell" ? object.anchor.to?.column : undefined;
      if (typeof toColumn === "number" && Number.isFinite(toColumn)) {
        if (toColumn > span.c2) return object;
      } else if (
        (object.anchor.kind === "oneCell" || object.anchor.kind === "absolute") &&
        (object.anchor.fileMarkers === true || object.anchor.editAs === object.anchor.kind) &&
        x + bounds.width > right - epsilon
      ) {
        return object;
      }
    }
    // A Move and size object goes by its anchor's cells, not its drawn box
    
    // sorted): one anchored from row r into a later row stays, even one
    // ending right on that row's top edge (61 ovals, 32 at offset 0); one
    // anchored inside row r goes with row r, even when its offsets reach past
    // the row's height (six ovals with a row offset of up to 159 px went with
    // their anchor row, where their drawn top had sent them elsewhere).
    const anchorRows = object.anchor.kind === "twoCell" ? [object.anchor.from?.row, object.anchor.to?.row] : [];
    const byAnchor = anchorRows.length === 2 && anchorRows.every((value) => typeof value === "number" && Number.isFinite(value));
    let row = span.r1;
    if (byAnchor) {
      if (Number(anchorRows[1]) > Number(anchorRows[0])) return object;
      row = Number(anchorRows[0]);
      if (row < span.r1 || row > span.r2) return object;
    } else {
      // A Move only object goes by its anchor cell's row too, when its row
      // offset reaches past that row's height: Windows Excel 16.0 sorted
      
      // 48.8 pt row offset over 17 pt rows) and both went with row 11, their
      // drawn top's row 13 staying behind (night/n145/x63). Reading the row
      // off the drawn top sent them with the wrong row. (One the file places
      // by two markers goes by them, below.)
      const byMarkers =
        (object.anchor.kind === "oneCell" || object.anchor.kind === "absolute") &&
        (object.anchor.fileMarkers === true || object.anchor.editAs === object.anchor.kind);
      const fromRow =
        object.anchor.kind === "oneCell" && object.anchor.fileMarkers !== true && object.anchor.editAs !== "oneCell"
          ? object.anchor.from?.row
          : undefined;
      // One the file places by two markers and the page keeps a near marker
      // of (Move only: the far marker is not kept, the size is) goes by the
      // markers as Excel has them: the near marker's row is its row, and the
      // far marker is the near one, its offset ending at its row's end, plus
      // the height (officeMarkedDrawingSize; the import measures the height
      // the same way). Past the row's end, or ending on it: it reaches into a
      
      // R596-X74 (night/n312/x74/t1): seven Ink pictures, each a
      // twoCellAnchor editAs oneCell from row r with a row offset of
      // 0.69-1.16 M EMU over a 51 pt row and 0.78 pt tall, written by Excel
      // itself with the far marker in row r+1, stayed where they were; five
      // with both markers in one row went with it. Their drawn top lies two
      // rows further down, and read off it they went with that row
      
      // it into a position): the drawn box, as before.
      // window.__xlsxSortRowMarkerOff = true: the drawn top's row, as before.
      const markerRow =
        byMarkers && (globalThis as { __xlsxSortRowMarkerOff?: unknown }).__xlsxSortRowMarkerOff !== true
          ? object.anchor.from?.row
          : undefined;
      let drawnBox = true;
      if (typeof fromRow === "number" && Number.isFinite(fromRow)) {
        row = fromRow;
        if (row < span.r1 || row > span.r2) return object;
      } else if (typeof markerRow === "number" && Number.isFinite(markerRow)) {
        row = markerRow;
        if (row < span.r1 || row > span.r2) return object;
        const offset = Number(object.anchor.from?.rowOffset ?? 0) / EMU_PER_CSS_PIXEL;
        const near = rowTop(row) + Math.min(Math.max(0, Number.isFinite(offset) ? offset : 0), rowHeight(row));
        if (near + bounds.height > rowTop(row + 1) - epsilon) return object;
        drawnBox = false;
      } else {
        while (row <= span.r2 && rowTop(row + 1) <= top + epsilon) row += 1;
        if (row > span.r2 || top < rowTop(row) - epsilon) return object;
      }
      // "Move but don't size" (a one-cell anchor) travels with the row its
      // top-left corner sits in, whatever rows it reaches into (Excel for Mac
      
      
      // file places it by two cell markers (an `xdr:twoCellAnchor` with
      // editAs oneCell or absolute, as the export writes a placement chosen
      // in Properties): then it goes by them as a Move and size one does,
      // one reaching into a later row, even ending on its top edge, staying
      
      // XC-212; R462-X01 E9: AutoShape 39 over I104:I108 went with row 104).
      if (drawnBox && byMarkers && top + bounds.height > rowTop(row + 1) - epsilon) return object;
      if (object.anchor.kind !== "oneCell" && top + bounds.height > rowTop(row + 1) + epsilon) return object;
    }
    const destination = destinationOf(row);
    if (destination === undefined || destination === row) return object;
    changed = true;
    const anchor = object.anchor;
    if (anchor.kind === "absolute") {
      const yEmu = Math.max(0, Number(anchor.yEmu ?? 0) + Math.round((rowTop(destination) - rowTop(row)) * EMU_PER_CSS_PIXEL));
      return { ...object, anchor: { ...anchor, yEmu } };
    }
    const delta = destination - row;
    return {
      ...object,
      anchor: {
        ...anchor,
        ...(anchor.from ? { from: { ...anchor.from, row: Math.max(0, Number(anchor.from.row ?? 0) + delta) } } : {}),
        ...(anchor.to ? { to: { ...anchor.to, row: Math.max(0, Number(anchor.to.row ?? 0) + delta) } } : {}),
      },
    };
  });
  return changed ? next : objects;
}

/** The sheet's own charts after the same sort: by their cell anchors. */
export function chartsAfterRowSort<C extends { id: string; drawingAnchor?: unknown }>(
  charts: C[] | undefined,
  grid: SortObjectsGrid,
  span: { r1: number; r2: number; c1: number; c2: number },
  destinationOf: (sourceRow: number) => number | undefined,
): C[] | undefined {
  if (!charts?.some((chart) => chart.drawingAnchor)) return charts;
  const anchored = charts.map((chart) => ({
    id: chart.id,
    anchor: chart.drawingAnchor as DrawingObjectLike["anchor"],
  }));
  const sorted = objectsAfterRowSort(anchored, grid, span, destinationOf);
  if (sorted === anchored || !sorted) return charts;
  return charts.map((chart, index) =>
    sorted[index] === anchored[index] ? chart : { ...chart, drawingAnchor: sorted[index].anchor },
  );
}
