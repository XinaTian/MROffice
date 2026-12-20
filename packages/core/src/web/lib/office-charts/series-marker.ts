/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A series' own marker (Format Data Series ▸ Marker ▸ Marker Options), drawn.
 *
 * The model states it as ECMA-376 does: a `c:symbol` (`ST_MarkerStyle`) and a
 * `c:size` in points (`ST_MarkerSize`, 2-72). Office draws an automatic
 * marker at 5 pt when a symbol is picked without a size. The shapes ECharts
 * lacks are drawn as paths, the ones the worksheet's own renderer draws
 * (a dash is a long bar, a dot a short one: Office's "short bar" marker,
 * which Excel draws as the eighth automatic marker -- C02_auto_marker_excel10,
 * X-047), so one symbol looks the same in every editor.
 */
import type { ChartBlockAttrsV2 } from "../../components/console/editor/extensions/chartBlockShared";
import { ptToPx } from "../office-units";
import type {
  ChartMarkerSymbol,
  ChartSeriesMarker,
} from "../presentation-chart-area-style";

/** Office's automatic marker size, in points. */
export const OFFICE_CHART_AUTOMATIC_MARKER_SIZE_PT = 5;

const ECHARTS_MARKER_SYMBOL: Record<Exclude<ChartMarkerSymbol, "none">, string> = {
  circle: "circle",
  dash: "rect",
  diamond: "diamond",
  dot: "rect",
  plus: "path://M4 0H6V4H10V6H6V10H4V6H0V4H4Z",
  square: "rect",
  star: "path://M5 0L6.5 3.3L10 3.6L7.3 5.9L8.1 9.4L5 7.6L1.9 9.4L2.7 5.9L0 3.6L3.5 3.3Z",
  triangle: "triangle",
  x: "path://M1 0L5 4L9 0L10 1L6 5L10 9L9 10L5 6L1 10L0 9L4 5L0 1Z",
};

/**
 * The ECharts series (or radar data item) options that draw `marker`:
 * `symbol` none hides the markers; a size in points is drawn in CSS pixels.
 */
export function officeChartMarkerEChartsOption(
  marker: ChartSeriesMarker,
): Readonly<Record<string, unknown>> {
  if (marker.symbol === "none") return { showSymbol: false, symbol: "none" };
  const px =
    ptToPx((marker.size ?? OFFICE_CHART_AUTOMATIC_MARKER_SIZE_PT));
  const size =
    marker.symbol === "dash"
      ? [px, Math.max(2, px * 0.3)]
      : marker.symbol === "dot"
        ? [px * 0.5, Math.max(2, px * 0.3)]
        : px;
  return {
    showSymbol: true,
    symbol: ECHARTS_MARKER_SYMBOL[marker.symbol],
    symbolSize: size,
    symbolKeepAspect: true,
  };
}

/** Office's automatic marker border: 0.75 pt (9525 EMU). */
export const OFFICE_CHART_AUTOMATIC_MARKER_BORDER_PT = 0.75;











export function officeChartMarkerBorderWidthPx(marker: ChartSeriesMarker | undefined): number {
  const stated = marker?.shapePaint?.outlineWidthPt;
  return typeof stated === "number" && stated > 0 ? Math.max(1, ptToPx(stated)) : ptToPx(OFFICE_CHART_AUTOMATIC_MARKER_BORDER_PT);
}












export function officeChartAutomaticMarkerSizePt(
  lineWidthPt: number | undefined,
  base: number = OFFICE_CHART_AUTOMATIC_MARKER_SIZE_PT,
): number {
  if (!(typeof lineWidthPt === "number" && lineWidthPt > 0)) return base;
  return Math.max(base, Math.min(72, Math.round(2.4 * lineWidthPt + 1)));
}

/**
 * A line chart's subtype as its series' markers state it, after one series'
 * marker changed (Format Data Series ▸ Marker, or the marker command). Office
 * names the type by what is drawn: Line with Markers while any series shows a
 * marker, Line once every series' marker is None (`xlLineMarkers` / `xlLine`;
 * the reader reads it so, `_chart_line_type_subtype`). With markers, a series
 * that states none draws the subtype's automatic marker; without, it draws
 * none: so turning one on in a line without markers states None on the series
 * that state nothing, and they keep their look.
 */
export function chartWithSubtypeOfItsMarkers(attrs: ChartBlockAttrsV2): ChartBlockAttrsV2 {
  if (attrs.chartType !== "line") return attrs;
  const grouping = /^(standard|stacked|percentStacked)(Markers)?$/.exec(String(attrs.chartSubtype));
  if (!grouping) return attrs;
  const marked = grouping[2] === "Markers";
  const count = (attrs.data as { series?: readonly unknown[] } | undefined)?.series?.length ?? 0;
  if (!count) return attrs;
  const styles = attrs.format?.seriesStyles ?? [];
  const markerOf = (index: number) => styles.find((entry) => entry.seriesIndex === index)?.marker;
  const shows = (index: number) => {
    const marker = markerOf(index);
    return marked ? marker?.symbol !== "none" : marker !== undefined && marker.symbol !== "none";
  };
  const anyShown = Array.from({ length: count }, (_, index) => shows(index)).some(Boolean);
  if (marked === anyShown) return attrs;
  if (!anyShown) return { ...attrs, chartSubtype: grouping[1] } as ChartBlockAttrsV2;
  const rows = [...styles];
  for (let index = 0; index < count; index += 1) {
    if (markerOf(index) !== undefined) continue;
    const at = rows.findIndex((entry) => entry.seriesIndex === index);
    if (at >= 0) rows[at] = { ...rows[at], marker: { symbol: "none" } };
    else rows.push({ seriesIndex: index, marker: { symbol: "none" } });
  }
  rows.sort((left, right) => left.seriesIndex - right.seriesIndex);
  return {
    ...attrs,
    chartSubtype: `${grouping[1]}Markers`,
    format: { ...attrs.format, seriesStyles: rows },
  } as unknown as ChartBlockAttrsV2;
}
