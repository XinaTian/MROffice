/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { CellMap } from "./cell-buttons";
import { spreadsheetCellIsText } from "./entry-parse";

/** What one walk of a cell map learns for the formula inputs. */
export interface CellMapFacts {
  /** The keys of the cells typed as text, in the map's key order (`textCellKeys`). */
  readonly textKeys: string[];
  /** The cells holding a picture, furigana, a kept result or a legacy array,
   *  in the map's key order, each the map's own cell (`cellsCarryingEngineFacts`). */
  readonly carrying: CellMap;
  /** Whether a formula of the map calls CELL( (`workbookCallsCell`). */
  readonly callsCell: boolean;
}

const factsByCells = new WeakMap<object, CellMapFacts>();

/**
 * The facts three readers each walked a whole cell map for, learnt in one
 * walk and remembered per cell map. Opening a 140,000-cell sheet spelled its
 * keys and read each cell three times (the text cells, the cells carrying
 * engine facts, the search for CELL(), each about a third of the formula
 * inputs' share of the task that makes the grid take keys (import speed
 * 233). Only a map with no recorded edit or row sort behind it is read here:
 * those readers still carry their own lists along an edit or a sort. The
 * search for CELL( asks only for the map its caller reads whole anyway (the
 * sheet on screen): another sheet's map is searched as before, stopping at
 * the first one found, so a large sheet not on screen costs the open no more.
 */
export function cellMapFacts(cells: CellMap): CellMapFacts {
  const known = factsByCells.get(cells);
  if (known) return known;
  const textKeys: string[] = [];
  const carrying: CellMap = {};
  let callsCell = false;
  for (const key of Object.keys(cells)) {
    const cell = cells[key];
    if (!cell) continue;
    // An empty cell is blank whatever its format, except the empty string a
    // workbook file stored (textCellKeys).
    if (!(cell.value === "" && !cell.formula && cell.stringValue !== true) && spreadsheetCellIsText(cell)) textKeys.push(key);
    const facts = cell as { picture?: unknown; phonetic?: unknown; keptResult?: unknown; arrayRef?: unknown };
    if (facts.picture || facts.phonetic || facts.keptResult || facts.arrayRef) carrying[key] = cell;
    if (!callsCell) {
      const value: unknown = cell.value;
      if (typeof value === "string" && value.charCodeAt(0) === 61 && /CELL\s*\(/i.test(value)) callsCell = true;
    }
  }
  const facts: CellMapFacts = { textKeys, carrying, callsCell };
  factsByCells.set(cells, facts);
  return facts;
}
