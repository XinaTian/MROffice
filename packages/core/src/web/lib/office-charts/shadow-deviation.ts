/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
let shadowDeviation: number | undefined;

/** Build a chart's plan with its outer shadows blurred at `deviation` per unit of blur radius (undefined: as before). */
export function planChartWithShadowDeviation<T>(deviation: number | undefined, build: () => T): T {
  const previous = shadowDeviation;
  shadowDeviation = deviation;
  try {
    return build();
  } finally {
    shadowDeviation = previous;
  }
}

/** A chart shadow's blur as ECharts' `shadowBlur` / a CSS radius: twice the scoped deviation times the stated radius. */
export function chartShadowBlur(blur: number): number {
  return shadowDeviation === undefined ? blur : Math.round(blur * 2 * shadowDeviation * 100) / 100;
}
