/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { OfficeColorNames } from "./OfficeColorPalettePanel";
import { OFFICE_STANDARD_COLOR_NAME_KEYS } from "./officeColorCatalog";
import {
  OFFICE_HIGHLIGHT_COLORS,
  officeNamedThemeColor,
  type OfficeThemeColorGrid,
} from "../../lib/office-theme-color-grid";

type Translate = (key: string, values?: Record<string, string | number>) => string;

/**
 * The names Word and PowerPoint show on a swatch's tooltip under a
 * document's own theme grid: "Dark Red" for a standard colour, "Blue,
 * Accent 1" for a theme column's colour (the colour leads when the theme
 * holds a named one), "Blue, Accent 1, Lighter 80%" down its ladder, and the
 * highlighter's names. Without them a swatch is named by its hex, and a
 * screen reader (or anyone reading the palette by name) cannot tell red from
 * dark red.
 */
export function officeThemeColorNames(grid: OfficeThemeColorGrid, t: Translate): OfficeColorNames {
  const slot = (column: number) =>
    column < 4
      ? t(column % 2 ? "spreadsheet.colorName.text" : "spreadsheet.colorName.background", {
          n: column < 2 ? 1 : 2,
        })
      : t("spreadsheet.colorName.accent", { n: column - 3 });
  const named = (column: number) => {
    const id = officeNamedThemeColor(grid.columns[column]?.[0]);
    return id
      ? t("office.colorName.named", { color: t(`office.colorName.${id}`), slot: slot(column) })
      : slot(column);
  };
  return {
    standard: OFFICE_STANDARD_COLOR_NAME_KEYS.map((key) => t(`spreadsheet.colorName.${key}`)),
    theme: (column, row) => {
      if (column > 9) return undefined;
      if (row === 0) return named(column);
      const step = grid.steps[column]?.[row];
      if (step === undefined || step === 0) return undefined;
      return t(step > 0 ? "spreadsheet.colorName.lighter" : "spreadsheet.colorName.darker", {
        slot: named(column),
        percent: Math.round(Math.abs(step) * 100),
      });
    },
    highlight: OFFICE_HIGHLIGHT_COLORS.map(({ id }) => t(`office.highlightColor.${id}`)),
  };
}
