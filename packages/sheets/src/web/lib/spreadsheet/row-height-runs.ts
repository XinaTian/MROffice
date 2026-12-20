/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// A workbook page that would not fit its tree budget otherwise holds a sheet's
// long stretches of equal row heights past everything the sheet holds or
// prints as `rowHeightRuns` (the API's file_adapters/xlsx/row_height_runs.py,

// `[[first, last, pixels, metric], ...]`: rows counted as `rowHeights` counts
// them, both ends included; `metric` is the rows' `nativeGrid.rowMetrics`
// entry less its pixels, or null on a sheet without row metrics. A row's own
// `rowHeights` / `rowMetrics.rows` entry wins over a run.
//
// The editor reads them only as a VIEW: the heights the sheet shows and prints
// are those of the same page stated row by row. The runs are never written
// into the sheet's own `rowHeights` or row metrics -- those go back with a
// save, and a page stated row by row is the page that did not fit (it would be
// the read-only preview again: never unsaveable). The save does not depend on
// the editor either: the API keeps the runs it made, moved by the save's
// inserted and deleted rows.
import type { NativeRowMetrics } from "@mrnote/core/web/lib/spreadsheet/native-typography.ts";

export const ROW_HEIGHT_RUNS_KEY = "rowHeightRuns";

/** More rows than this in a sheet's runs are not stated row by row in the
 * view (the schema's limit on a sheet's own row heights, 200,000); such a
 * sheet shows the runs' rows at its default height, as before. */
export const MAX_ROW_HEIGHT_RUN_VIEW_ROWS = 200_000;

export type RowHeightRunMetric = { heightPt: number; customHeight: boolean };
export type RowHeightRun = readonly [first: number, last: number, pixels: number, metric: RowHeightRunMetric | null];

const isCount = (value: unknown): value is number =>
  typeof value === "number" && Number.isInteger(value) && value >= 0;

/** The runs a sheet holds, as the API reads them (`_valid_runs`): an item it
 * would skip is skipped here too. */
export function validRowHeightRuns(raw: unknown): RowHeightRun[] {
  if (!Array.isArray(raw)) return [];
  const runs: RowHeightRun[] = [];
  for (const item of raw) {
    if (!Array.isArray(item) || item.length !== 4) continue;
    const [first, last, pixels, metric] = item as unknown[];
    if (!isCount(first) || !isCount(last) || last < first) continue;
    if (typeof pixels !== "number" || !Number.isFinite(pixels)) continue;
    if (metric !== null) {
      if (typeof metric !== "object" || Array.isArray(metric)) continue;
      const keys = Object.keys(metric as object);
      const { heightPt, customHeight } = metric as Record<string, unknown>;
      if (keys.length !== 2 || typeof heightPt !== "number" || !Number.isFinite(heightPt) || typeof customHeight !== "boolean") continue;
    }
    runs.push([first, last, pixels, metric as RowHeightRunMetric | null]);
  }
  return runs;
}

export interface RowHeightRunSheet {
  rowHeights?: Readonly<Record<string | number, number>>;
  rowHeightRuns?: unknown;
  nativeGrid?: { rowMetrics?: NativeRowMetrics } | null;
}

export interface RowHeightView {
  rowHeights: Readonly<Record<string, number>> | undefined;
  rowMetrics: NativeRowMetrics | undefined;
}

type Kept = { heights: unknown; metrics: unknown; view: RowHeightView };
const keptViews = new WeakMap<object, Kept>();

/**
 * The sheet's row heights and native row metrics as the page stated row by
 * row would hold them: each run's rows, then the sheet's own entries over
 * them. A sheet without runs (every sheet but such a workbook's) gives its own
 * `rowHeights` and `nativeGrid.rowMetrics`, the same objects. For display and
 * print only -- never assign the result back into a sheet.
 */
export function sheetRowHeightView(sheet: RowHeightRunSheet): RowHeightView {
  const own = sheet.rowHeights as Readonly<Record<string, number>> | undefined;
  const metrics = sheet.nativeGrid?.rowMetrics ?? undefined;
  const raw = sheet.rowHeightRuns;
  if (raw === undefined || raw === null || typeof raw !== "object") return { rowHeights: own, rowMetrics: metrics };
  const kept = keptViews.get(raw);
  if (kept && kept.heights === own && kept.metrics === metrics) return kept.view;
  const runs = validRowHeightRuns(raw);
  let total = 0;
  for (const [first, last] of runs) total += last - first + 1;
  let view: RowHeightView;
  if (!runs.length || total > MAX_ROW_HEIGHT_RUN_VIEW_ROWS) view = { rowHeights: own, rowMetrics: metrics };
  else {
    const heights: Record<string, number> = {};
    for (const [first, last, pixels] of runs) for (let row = first; row <= last; row++) heights[String(row)] = pixels;
    if (own) Object.assign(heights, own);
    let rowMetrics = metrics;
    if (metrics?.rows) {
      const rows: NativeRowMetrics["rows"] = {};
      for (const [first, last, pixels, metric] of runs) {
        if (!metric) continue;
        for (let row = first; row <= last; row++)
          rows[String(row)] = { heightPt: metric.heightPt, pixels, customHeight: metric.customHeight };
      }
      Object.assign(rows, metrics.rows);
      rowMetrics = { ...metrics, rows };
    }
    view = { rowHeights: heights, rowMetrics };
  }
  keptViews.set(raw, { heights: own, metrics, view });
  return view;
}
