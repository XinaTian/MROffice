/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The one way the workbook finds a grid cell's element by its address. Every
 * keyed lookup (`row:col`) goes through here, so the grid decides how a cell
 * is represented without each caller knowing: a resting editor, an open
 * entry, or (with the canvas text layer) none at all. A cell the canvas
 * paints at rest is a bare `td[data-ghost-cell]`; asking for its editor
 * mounts it first (the grid's materializer, registered on its table), so a
 * caller that focuses or reads the cell finds it as it always did.
 */

import type { SyntheticEvent } from "react";

const materializers = new WeakMap<Element, (key: string) => void>();

/**
 * The grid table's way to give a ghost cell its editor now (a synchronous
 * render). Page Layout view registers its own on its root, marked
 * `data-spreadsheet-cell-host`: its cells at rest are painted boxes
 * (`[data-page-layout-ghost]`) until something asks for their editor.
 */
export function registerSpreadsheetCellMaterializer(table: Element | null, materialize: (key: string) => void): () => void {
  if (!table) return () => undefined;
  materializers.set(table, materialize);
  // Gone with its grid: the materializer is its window's, and anything still
  // holding the table element (a stale reference, a test's spy) would keep
  // the whole closed window alive through this entry.
  return () => {
    if (materializers.get(table) === materialize) materializers.delete(table);
  };
}

/**
 * The stretch of a canvas row that holds the cell at `key` (`td[data-canvas-run]`, or
 * the frozen columns' `td[data-canvas-pinned]`): a row at rest keeps no element per
 * cell. Missing these, Enter onto such a row found no editor: the selection moved on,
 * the focus fell to the page and everything typed next was lost.
 */
function canvasRunHolding(root: ParentNode, key: string): HTMLElement | undefined {
  const separator = key.indexOf(":");
  const row = key.slice(0, separator);
  const col = key.slice(separator + 1);
  return [...root.querySelectorAll<HTMLElement>(`td[data-canvas-run-row="${row}"]`)].find((run) =>
    (run.dataset.canvasRun ?? run.dataset.canvasPinned ?? "").split(",").includes(col),
  );
}

/** Mounts the editor of the cell at rest at `key` under `root`, when there is one. True when it did. */
function materializeGhost(root: ParentNode, key: string): boolean {
  const ghost = root.querySelector<HTMLElement>(
    `td[data-ghost-cell][data-range-cell="${key}"], [data-page-layout-ghost][data-range-cell="${key}"]`,
  ) ?? canvasRunHolding(root, key);
  const table = ghost?.closest('table[role="grid"], [data-spreadsheet-cell-host]');
  const materialize = table ? materializers.get(table) : undefined;
  if (!materialize) return false;
  materialize(key);
  return true;
}

/** The cell's editor element (its resting span, input or textarea), as `[data-testid="spreadsheet-cell"][data-cell="key"]`, plus `suffix` (more attribute tests). */
export function spreadsheetCellEditorAt<T extends Element = HTMLInputElement>(root: ParentNode, key: string, suffix?: string): T | null;
export function spreadsheetCellEditorAt<T extends Element = HTMLInputElement>(root: ParentNode | null | undefined, key: string, suffix?: string): T | null | undefined;
export function spreadsheetCellEditorAt<T extends Element = HTMLInputElement>(
  root: ParentNode | null | undefined,
  key: string,
  suffix = "",
): T | null | undefined {
  const selector = `[data-testid="spreadsheet-cell"][data-cell="${key}"]${suffix}`;
  const found = root?.querySelector<T>(selector);
  // A ghost is at rest: never the edited cell, so only a plain lookup mounts it.
  if (found || !root || suffix || !materializeGhost(root, key)) return found;
  return root.querySelector<T>(selector);
}

/** The first element carrying the cell's address (`[data-cell="key"]`): its editor, ahead of its display layer. */
export function spreadsheetCellNodeAt<T extends Element = HTMLInputElement>(root: ParentNode, key: string): T | null;
export function spreadsheetCellNodeAt<T extends Element = HTMLInputElement>(root: ParentNode | null | undefined, key: string): T | null | undefined;
export function spreadsheetCellNodeAt<T extends Element = HTMLInputElement>(
  root: ParentNode | null | undefined,
  key: string,
): T | null | undefined {
  const found = root?.querySelector<T>(`[data-cell="${key}"]`);
  if (found || !root || !materializeGhost(root, key)) return found;
  return root.querySelector<T>(`[data-cell="${key}"]`);
}

/** Whether `target` is the grid itself where no cell's element lies: the line round a cell, a bare cell at rest, a mark that
 *  takes no press of its own, or the table between its cells. Headings, buttons, links and a cell's editor are not. */
export function spreadsheetGridBareTarget(table: Element, target: EventTarget | null): target is Element {
  if (!(target instanceof Element) || !table.contains(target)) return false;
  if (target.closest('th, button, a, input, textarea, select, [role="button"], [data-testid="spreadsheet-cell"]')) return false;
  if (target.matches("td:not([data-canvas-run]):not([data-canvas-pinned]), tr, tbody, table")) return target.closest("thead") === null;
  return target.closest('[aria-hidden="true"]') !== null && target.closest("td[data-range-cell]") !== null;
}

/** The cell shown on top at a point of the grid: its key, and its own box when it has one. */
function cellShownAt(table: Element, x: number, y: number): { key: string; cell: HTMLTableCellElement | null } | null {
  const over = typeof document.elementsFromPoint === "function" ? document.elementsFromPoint(x, y) : [];
  for (const element of over) {
    const box = element.closest<HTMLTableCellElement>("td, th");
    if (!box || !table.contains(box)) continue;
    const key = box.getAttribute("data-range-cell");
    if (key) return { key, cell: box };
    // A heading lies over the line it shares with the first cell; a stretch at rest names the cell by its columns.
    const run = box.localName === "td" ? spreadsheetCanvasRunCellAt(box, x) : null;
    return run ? { key: run, cell: null } : null;
  }
  if (over.length > 0) return null;
  for (const cell of table.querySelectorAll<HTMLTableCellElement>("td[data-range-cell]")) {
    const rect = cell.getBoundingClientRect();
    if (x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom) return { key: cell.getAttribute("data-range-cell")!, cell };
  }
  return null;
}







export function spreadsheetCellKeyAtPoint(
  table: Element,
  x: number,
  y: number,
  target?: EventTarget | null,
  keep?: (key: string, onTop: boolean, onStart: boolean) => boolean,
): string | null {
  const pressed = target instanceof Element ? target.closest<HTMLTableCellElement>("td[data-range-cell]") : null;
  const at = pressed && table.contains(pressed) ? { key: pressed.getAttribute("data-range-cell")!, cell: pressed } : cellShownAt(table, x, y);
  // Between two cells (a line wider than either holds): the nearer one before the point.
  if (!at) return (cellShownAt(table, x, y - 1.5) ?? cellShownAt(table, x - 1.5, y) ?? cellShownAt(table, x - 1.5, y - 1.5))?.key ?? null;
  if (!at.cell) return at.key;
  const rect = at.cell.getBoundingClientRect();
  if (!(rect.width > 0 && rect.height > 0)) return at.key;
  const style = getComputedStyle(at.cell);
  const rtl = getComputedStyle(table).direction === "rtl";
  // Screen pixels to one of the cell's own (the workspace's zoom scales the window).
  const scale = at.cell.offsetHeight > 0 ? rect.height / at.cell.offsetHeight : 1;
  const half = (width: string) => (Math.max(1, Number.parseFloat(width) || 0) / 2) * scale;
  const top = half(style.borderTopWidth);
  const start = half(rtl ? style.borderRightWidth : style.borderLeftWidth);
  const onTop = y < rect.top + top;
  const onStart = rtl ? x >= rect.right - start : x < rect.left + start;
  if ((!onTop && !onStart) || keep?.(at.key, onTop, onStart)) return at.key;
  const beforeY = onTop ? rect.top - top - scale / 2 : y;
  const beforeX = !onStart ? x : rtl ? rect.right + start + scale / 2 : rect.left - start - scale / 2;
  return (cellShownAt(table, beforeX, beforeY)
    ?? (onTop && onStart ? cellShownAt(table, x, beforeY) ?? cellShownAt(table, beforeX, y) : null))?.key ?? at.key;
}

/** `event` as if it had landed on `editor` (its target and current target), for a handler written for the editor. */
export function retargetSpreadsheetCellEvent<E extends SyntheticEvent>(event: E, editor: Element): E {
  return new Proxy(event, {
    get(target, property) {
      if (property === "currentTarget" || property === "target") return editor;
      const value = Reflect.get(target, property, target);
      return typeof value === "function" ? value.bind(target) : value;
    },
  });
}

/**
 * A column's box across the grid: its heading's, or, on a sheet with View >
 * Headings off (the headings have no box: native-page-window.css
 * `[data-hide-headings] thead { display: none }`), that of a mounted cell of
 * the column that spans no other (the row pressed or holding the active cell
 * is always mounted). Null when neither has one.
 */
function spreadsheetColumnBox(table: Element, col: string): DOMRect | null {
  const heading = table.querySelector<HTMLElement>(`:scope > thead th[data-header-col="${col}"]`)?.getBoundingClientRect();
  if (heading && heading.width > 0) return heading;
  for (const cell of table.querySelectorAll<HTMLTableCellElement>(`:scope > tbody > tr > td[data-range-cell$=":${col}"]`)) {
    if (cell.colSpan > 1) continue;
    const rect = cell.getBoundingClientRect();
    if (rect.width > 0) return rect;
  }
  return null;
}









export function spreadsheetCanvasRunCellAt(element: Element | null | undefined, clientX: number): string | null {
  const run = element?.closest<HTMLElement>("td[data-canvas-run]");
  if (!run) return null;
  const table = run.closest("table");
  if (!table) return null;
  for (const col of (run.dataset.canvasRun ?? "").split(",")) {
    if (!/^\d+$/.test(col)) continue;
    const rect = spreadsheetColumnBox(table, col);
    if (rect && clientX >= rect.left && clientX < rect.right) return `${run.dataset.canvasRunRow}:${col}`;
  }
  return null;
}
