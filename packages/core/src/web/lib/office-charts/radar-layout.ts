/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { ChartBlockAttrsV2 } from "../../components/console/editor/extensions/chartBlockShared";
import { ptToPx } from "../office-units";
import { chartRichLiteral, chartRichPiece } from "./chart-title-runs";

type Option = Record<string, unknown>;
const record = (value: unknown): value is Record<string, unknown> =>
  value !== null && typeof value === "object" && !Array.isArray(value);

const NAME_GAP_OF_RADIUS = 0.04;
const LABEL_GAP_OF_RADIUS = 0.2;
const NAME_SHARE_OF_CHART = 0.25;
const NAME_INSET_PT = 6.4;
const NAME_HEIGHT_INSET_PT = 3;
/** A line of words, per unit of their size (Arial's 1.15, as Office sets a chart's). */
const LINE_SHARE = 1.15;
 
const COUNTED_LINE_SHARE = 1.2;

/** On the planned radar: the height (px) the chart's title and legend leave it. */
export const OFFICE_RADAR_ROOM = "officeRadarRoom";
/** The share of the axis its outer ring stands at, where the scale goes on past it (a logarithmic one). */
export const OFFICE_RADAR_RINGS_SHARE = "officeRadarRingsShare";

const percentOf = (value: unknown, whole: number): number =>
  typeof value === "number" ? value : typeof value === "string" && value.trim().endsWith("%") ? (Number.parseFloat(value) / 100) * whole : Number.parseFloat(String(value)) || 0;

/** Words broken at `room` as Office breaks a name: between words, and inside a word wider than the room. */
export function radarNameLines(name: string, room: number, widthOf: (text: string) => number, most = Number.POSITIVE_INFINITY): string[] {
  const lines: string[] = [];
  for (const paragraph of name.split(/\r\n|\r|\n/)) {
    let line = "";
    for (const word of paragraph.split(" ")) {
      const next = line ? `${line} ${word}` : word;
      if (!line || widthOf(next) <= room) line = next;
      else {
        lines.push(line);
        line = word;
      }
      while (widthOf(line) > room && line.length > 1) {
        let cut = line.length - 1;
        while (cut > 1 && widthOf(line.slice(0, cut)) > room) cut -= 1;
        lines.push(line.slice(0, cut));
        line = line.slice(cut);
      }
    }
    lines.push(line);
  }
  if (lines.length <= most) return lines;
  const kept = lines.slice(0, Math.max(1, most));
  let last = kept[kept.length - 1]!;
  while (last && widthOf(`${last}…`) > room) last = last.slice(0, -1);
  kept[kept.length - 1] = `${last}…`;
  return kept;
}

/** The plotted entries' places in the whole list, where Chart Filters hid some; the places themselves where the plan kept them all. */
function wholePlaces(drawn: number, whole: number, hidden: readonly number[] | undefined): number[] {
  const shown = Array.from({ length: whole }, (_, index) => index).filter((index) => !hidden?.includes(index));
  return shown.length === drawn ? shown : Array.from({ length: drawn }, (_, index) => index);
}

/** The option with its radar laid out; as it was for a chart that draws none. */
export function optionWithRadarLayout(
  option: Option,
  attrs: Pick<ChartBlockAttrsV2, "chartType" | "chartSubtype" | "format" | "data">,
  size: { readonly width: number; readonly height: number },
  measure: (text: string, font: string) => number,
): Option {
  const radar = option.radar;
  if (attrs.chartType !== "radar" || !record(radar) || !Array.isArray(radar.indicator) || !radar.indicator.length) return option;
  const placedByHand = Boolean((attrs.format?.elementLayout as { plotArea?: unknown } | undefined)?.plotArea);
  const center = Array.isArray(radar.center) ? radar.center : ["50%", "50%"];
  const cx = percentOf(center[0], size.width);
  const cy = percentOf(center[1], size.height);
  const half = Math.min(size.width, size.height) / 2;
  let radius = percentOf(Array.isArray(radar.radius) ? radar.radius[1] : radar.radius ?? "50%", half);

  // The names, broken.
  const names = record(radar.axisName) ? radar.axisName : {};
  const indicators = radar.indicator as Record<string, unknown>[];
  const chartStyle = record(option.textStyle) ? option.textStyle : {};
  const fontSize = Number(names.fontSize ?? chartStyle.fontSize) || 12;
  const font = [
    names.fontStyle ?? chartStyle.fontStyle,
    names.fontWeight ?? chartStyle.fontWeight,
    `${fontSize}px`,
    names.fontFamily ?? chartStyle.fontFamily ?? "sans-serif",
  ].filter(Boolean).join(" ");
  const widthOf = (text: string) => measure(text, font);
  const room = Math.max(fontSize, size.width * NAME_SHARE_OF_CHART - ptToPx(NAME_INSET_PT));
  const lineHeight = fontSize * LINE_SHARE;
  const most = Math.max(1, Math.floor((size.height * NAME_SHARE_OF_CHART) / (fontSize * COUNTED_LINE_SHARE)));
  const linesOf = (name: unknown) => radarNameLines(String(name ?? ""), room, widthOf, most);
  const shown = names.show !== false;
  if (shown && !placedByHand) {
    const widest = Math.max(0, ...indicators.flatMap((entry) => linesOf(entry.name).map(widthOf)));
    const upright = indicators.filter((_, spoke) => spoke === 0 || spoke * 2 === indicators.length);
    const tallest = Math.max(0, ...upright.map((entry) => linesOf(entry.name).length * lineHeight));
    const outer = [radius * (1 + NAME_GAP_OF_RADIUS), Math.min(cx, size.width - cx) - widest - ptToPx(NAME_INSET_PT)];
    if (typeof radar[OFFICE_RADAR_ROOM] === "number") outer.push(radar[OFFICE_RADAR_ROOM] / 2 - tallest - ptToPx(NAME_HEIGHT_INSET_PT));
    radius = Math.max(half / 4, Math.min(...outer) / (1 + NAME_GAP_OF_RADIUS));
  }
  const share = Number(radar[OFFICE_RADAR_RINGS_SHARE]) || 1;
  // The names stand past the axis' end, the engine's radius is its outer ring's.
  const gap = radius * (1 + NAME_GAP_OF_RADIUS - share);
  radius *= share;
  const angleOf = (spoke: number) => (2 * Math.PI * spoke) / indicators.length;
  const filled = attrs.chartSubtype === "filled";
  const spokes = record(radar.axisLine) ? radar.axisLine : {};
  const next: Option = {
    ...option,
    radar: {
      ...radar,
      radius,
      axisNameGap: gap,
      axisName: {
        ...names,
        lineHeight,
        // A broken name's lines are centred on each other, the name itself against its spoke.
        formatter: (name: string) => {
          const lines = linesOf(name);
          return lines.length > 1 ? lines.map((line) => chartRichPiece("nameLine", line)).join("\n") : chartRichLiteral(lines[0] ?? "");
        },
        rich: { ...(record(names.rich) ? names.rich : {}), nameLine: { align: "center", lineHeight } },
      },
      ...(filled ? { axisLine: { ...spokes, show: false } } : {}),
    },
  };

  if (filled && spokes.show !== false) {
    const line = record(spokes.lineStyle) ? spokes.lineStyle : {};
    next.graphic = [
      ...(Array.isArray(option.graphic) ? option.graphic : []),
      {
        id: "mrai-radar-spokes",
        type: "group",
        silent: true,
        children: indicators.map((_, spoke) => ({
          type: "line",
          silent: true,
          // Over the series' fill and line (z 2), under its labels (z2 100).
          z: 2,
          z2: 50,
          shape: { x1: cx, y1: cy, x2: cx + Math.sin(angleOf(spoke)) * radius, y2: cy - Math.cos(angleOf(spoke)) * radius },
          style: {
            stroke: line.color ?? "#868686",
            lineWidth: typeof line.width === "number" ? line.width : 1,
            ...(line.type === undefined || line.type === "solid" ? {} : { lineDash: line.type }),
            ...(line.cap ? { lineCap: line.cap } : {}),
          },
        })),
      },
    ];
  }

  // The labels, each on its spoke and at its own offset.
  if (Array.isArray(option.series)) {
    const data = attrs.data as { series?: readonly unknown[]; categories?: readonly unknown[] };
    const spokeOf = wholePlaces(indicators.length, data.categories?.length ?? indicators.length, attrs.format?.hiddenCategories);
    const offsets = (attrs.format?.dataLabelOverrides ?? []).filter((entry) => entry.offset && entry.pointIndex !== undefined);
    next.series = option.series.map((series) => {
      if (!record(series) || series.type !== "radar" || !Array.isArray(series.data)) return series;
      const items = series.data as unknown[];
      const seriesOf = wholePlaces(items.length, data.series?.length ?? items.length, attrs.format?.hiddenSeries);
      // The engine lays an item's labels out one spoke after another.
      const asked = new Map<number, number>();
      return {
        ...series,
        labelLayout: ({ dataIndex }: { dataIndex: number }) => {
          const turn = asked.get(dataIndex) ?? 0;
          asked.set(dataIndex, turn + 1);
          const spoke = turn % indicators.length;
          const item = items[dataIndex];
          const values = record(item) ? item.value : item;
          const value = Array.isArray(values) ? Number(values[spoke]) : Number.NaN;
          const low = Number(indicators[spoke]?.min ?? 0);
          const high = Number(indicators[spoke]?.max ?? 1);
          if (!Number.isFinite(value)) return {};
          const along = radius * ((value - low) / (high - low || 1) + LABEL_GAP_OF_RADIUS);
          const own = offsets.find((entry) => entry.seriesIndex === seriesOf[dataIndex] && entry.pointIndex === spokeOf[spoke])?.offset;
          return {
            x: cx + Math.sin(angleOf(spoke)) * along + (own?.x ?? 0) * size.width,
            y: cy - Math.cos(angleOf(spoke)) * along + (own?.y ?? 0) * size.height,
            align: "center",
            verticalAlign: "middle",
          };
        },
      };
    });
  }
  return next;
}
