/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  officeGradientAngleForBox,
  officeGradientDrawnStops,
  officeGradientStopCss,
  officePathGradientFocus,
  type OfficeShapeGradient,
} from "../office-shape-paint";
import { officeRectPathGradientBackground } from "../office-path-gradient";
import { officePictureFillPattern, type OfficePictureFillOptions } from "../office-picture-fill-options";
import { installOfficeTextOutline } from "./office-text-outline-css";

/** The gradient of an element's words, a quoted percent-encoded JSON. */
export const OFFICE_TEXT_LINE_GRADIENT = "--office-text-line-gradient";

/** The mark that has an element's gradient run over each of its lines. */
export function officeTextLineGradientMark(gradient: OfficeShapeGradient): Record<string, string> {
  installOfficeTextOutline();
  return { [OFFICE_TEXT_LINE_GRADIENT]: `"${encodeURIComponent(JSON.stringify(gradient))}"` };
}

/** The gradient an element's own style states ({@link officeTextLineGradientMark}), or null. */
export function officeTextLineGradientOf(value: string): OfficeShapeGradient | null {
  const text = value.trim().replace(/^["']|["']$/g, "");
  if (!text) return null;
  try {
    const gradient = JSON.parse(decodeURIComponent(text)) as OfficeShapeGradient;
    return Array.isArray(gradient?.stops) && gradient.stops.length > 1 ? gradient : null;
  } catch {
    return null;
  }
}

/** A line's gradient box, in the px of the element that draws it. */
export interface OfficeTextGradientLine {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

/** One stretch of characters as the browser laid it. */
export interface OfficeTextStretch {
  readonly left: number;
  readonly right: number;
  readonly baseline: number;
  readonly size: number;
  /** The share of its face's line above the baseline. */
  readonly ascentShare: number;
  readonly ink: boolean;
  /** The paragraph's bullet: the line starts there and is no taller for it. */
  readonly bullet?: boolean;
}

/** Office's single line, ems. */
const LINE_EM = 1.2;

/** The lines `stretches` stand on, top to bottom, each with the box its gradient runs over. */
export function officeTextGradientLines(stretches: readonly OfficeTextStretch[]): OfficeTextGradientLine[] {
  const lines: OfficeTextStretch[][] = [];
  for (const stretch of stretches) {
    // Raised and lowered characters stand on their line: its neighbours are a line away.
    const line = lines.find((held) => Math.abs(held[0].baseline - stretch.baseline) < Math.max(held[0].size, stretch.size) * 0.5);
    if (line) line.push(stretch);
    else lines.push([stretch]);
  }
  const boxes: OfficeTextGradientLine[] = [];
  for (const line of lines) {
    const words = line.filter((stretch) => !stretch.bullet);
    const ink = words.filter((stretch) => stretch.ink);
    if (!ink.length) continue;
    const largest = words.reduce((a, b) => (b.size > a.size ? b : a));
    const left = Math.min(...line.map((stretch) => stretch.left));
    const height = LINE_EM * largest.size;
    boxes.push({ left, top: largest.baseline - height * largest.ascentShare, width: Math.max(...ink.map((stretch) => stretch.right)) - left, height });
  }
  return boxes.filter((box) => box.width > 0 && box.height > 0).sort((a, b) => a.top - b.top);
}

export interface OfficeTextGradientLayers {
  readonly image: string;
  readonly size: string;
  readonly position: string;
}

const num = (value: number): number => Math.round(value * 100) / 100;

/** The part of a line one background layer paints, and where the element's background lays it. */
interface LayerTile extends OfficeTextGradientLine {
  readonly x: number;
  readonly y: number;
}

/** `gradient` run over `line`, as the background image of the part of it `tile` covers. */
function lineGradientImage(gradient: OfficeShapeGradient, line: OfficeTextGradientLine, tile: OfficeTextGradientLine): string {
  const stops = officeGradientDrawnStops(gradient.stops);
  if (gradient.path) {
    const focus = officePathGradientFocus(gradient.path.fillToRect);
    const dx = Math.max(focus.x, 1 - focus.x) * line.width, dy = Math.max(focus.y, 1 - focus.y) * line.height;
    const at = `at ${num(line.left - tile.left + focus.x * line.width)}px ${num(line.top - tile.top + focus.y * line.height)}px`;
    const reach = gradient.path.kind === "circle" ? `circle ${num(Math.hypot(dx, dy))}px` : `ellipse ${num(dx * Math.SQRT2)}px ${num(dy * Math.SQRT2)}px`;
    return `radial-gradient(${reach} ${at},${stops.map((stop) => officeGradientStopCss(stop)).join(",")})`;
  }
  const angle = officeGradientAngleForBox(gradient, line.width, line.height);
  const sin = Math.sin((angle * Math.PI) / 180), cos = -Math.cos((angle * Math.PI) / 180);
  // Along the gradient: its length over the line's box, over the tile, and how far the one's centre is from the other's.
  const run = Math.abs(line.width * sin) + Math.abs(line.height * cos);
  const length = Math.abs(tile.width * sin) + Math.abs(tile.height * cos);
  const start = (line.left + line.width / 2 - tile.left - tile.width / 2) * sin
    + (line.top + line.height / 2 - tile.top - tile.height / 2) * cos + (length - run) / 2;
  return `linear-gradient(${num(angle)}deg,${stops.map((stop) => officeGradientStopCss(stop, `${num(start + stop.position * run)}px`)).join(",")})`;
}

function layersOf(gradient: OfficeShapeGradient, parts: readonly { readonly line: OfficeTextGradientLine; readonly tile: LayerTile }[]): OfficeTextGradientLayers | null {
  if (!parts.length) return null;
  const images: string[] = [], sizes: string[] = [], positions: string[] = [];
  const push = (image: string, box: { width: number; height: number; x: number; y: number }) => {
    images.push(image);
    sizes.push(`${num(box.width)}px ${num(box.height)}px`);
    positions.push(`${num(box.x)}px ${num(box.y)}px`);
  };
  for (const { line, tile } of parts) {
    if (gradient.path?.kind !== "rect") {
      push(lineGradientImage(gradient, line, tile), tile);
      continue;
    }
    // A rectangle's contours are a picture stretched over the line's box, its last colour past it.
    const stops = officeGradientDrawnStops(gradient.stops);
    const picture = officeRectPathGradientBackground(stops, gradient.path.fillToRect, gradient.tileRect);
    push(picture.slice(0, picture.indexOf('")') + 2), { ...line, x: tile.x + line.left - tile.left, y: tile.y + line.top - tile.top });
    const last = officeGradientStopCss(stops[stops.length - 1], "");
    push(`linear-gradient(${last},${last})`, tile);
  }
  return { image: images.join(","), size: sizes.join(","), position: positions.join(",") };
}

/**
 * One background layer a line, its gradient running over the line's box and
 * on past it in its end colours: a letter reaches out of that box (a
 * descender under 70 % spacing, an italic's lean). Each layer ends half way to
 * its neighbour.
 */
export function officeTextGradientLayers(gradient: OfficeShapeGradient, lines: readonly OfficeTextGradientLine[]): OfficeTextGradientLayers | null {
  return layersOf(gradient, lines.map((line, index) => {
    const before = lines[index - 1], after = lines[index + 1];
    const top = before ? (before.top + before.height + line.top) / 2 : line.top - line.height;
    const bottom = after ? (line.top + line.height + after.top) / 2 : line.top + 2 * line.height;
    const left = line.left - line.height;
    return { line, tile: { left, top, width: line.width + 2 * line.height, height: bottom - top, x: left, y: top } };
  }));
}

/**
 * The same for a run broken across lines, of which `pieces` are the boxes the
 * browser gave it, in order: CSS lays a broken run's background as if its
 * pieces stood end to end, so each piece's layer is its own stretch of that
 * strip, showing its part of the line it stands on.
 */
export function officeTextGradientPieceLayers(
  gradient: OfficeShapeGradient, lines: readonly OfficeTextGradientLine[], pieces: readonly OfficeTextGradientLine[],
): OfficeTextGradientLayers | null {
  let x = 0;
  const parts: { line: OfficeTextGradientLine; tile: LayerTile }[] = [];
  for (const piece of pieces) {
    const middle = piece.top + piece.height / 2;
    const line = [...lines].sort((a, b) => Math.abs(a.top + a.height / 2 - middle) - Math.abs(b.top + b.height / 2 - middle))[0];
    if (!line) return null;
    parts.push({ line, tile: { ...piece, x, y: 0 } });
    x += piece.width;
  }
  return layersOf(gradient, parts);
}

/** The picture that fills an element's words, a quoted percent-encoded JSON of {@link OfficeTextPictureFill}. */
export const OFFICE_TEXT_LINE_PICTURE = "--office-text-line-picture";







export interface OfficeTextPictureFill {
  readonly width: number;
  readonly height: number;
  readonly tile?: OfficePictureFillOptions["tile"];
  readonly fillRect?: OfficePictureFillOptions["fillRect"];
  /** Laid as tiles of its own size (`a:tile`), else stretched. */
  readonly tiled?: boolean;
}

/** The mark that has an element's picture lie on each of its lines. */
export function officeTextLinePictureMark(picture: OfficeTextPictureFill): Record<string, string> {
  installOfficeTextOutline();
  return { [OFFICE_TEXT_LINE_PICTURE]: `"${encodeURIComponent(JSON.stringify(picture))}"` };
}

/** The picture an element's own style states ({@link officeTextLinePictureMark}), or null. */
export function officeTextLinePictureOf(value: string): OfficeTextPictureFill | null {
  const text = value.trim().replace(/^["']|["']$/g, "");
  if (!text) return null;
  try {
    const picture = JSON.parse(decodeURIComponent(text)) as OfficeTextPictureFill;
    return picture && picture.width > 0 && picture.height > 0 ? picture : null;
  } catch {
    return null;
  }
}

/** Where a picture's layers lie: how many of the one picture, each one's size and place, and whether it repeats. */
export interface OfficeTextPictureLayers {
  readonly count: number;
  readonly size: string;
  readonly position: string;
  readonly repeat: "repeat" | "no-repeat";
}

/**
 * The background layers that lay `picture` on `lines`. A stretched one is one a
 * line. A tiled one is one layer for all of them, its tiles counted from the
 * first line's box: CSS repeats a layer over the whole element, and what a
 * later line shows is the same texture begun elsewhere. A mirrored tile is laid
 * unmirrored.
 */
export function officeTextPictureLayers(picture: OfficeTextPictureFill, lines: readonly OfficeTextGradientLine[]): OfficeTextPictureLayers | null {
  if (!lines.length) return null;
  if (!picture.tiled) {
    const rect = picture.fillRect ?? {};
    const share = (value: number | undefined) => (value ?? 0) / 100_000;
    const boxes = lines.map((line) => ({
      x: line.left + share(rect.l) * line.width, y: line.top + share(rect.t) * line.height,
      width: line.width * (1 - share(rect.l) - share(rect.r)), height: line.height * (1 - share(rect.t) - share(rect.b)),
    }));
    if (boxes.some((box) => !(box.width > 0 && box.height > 0))) return null;
    return {
      count: boxes.length, repeat: "no-repeat",
      size: boxes.map((box) => `${num(box.width)}px ${num(box.height)}px`).join(","),
      position: boxes.map((box) => `${num(box.x)}px ${num(box.y)}px`).join(","),
    };
  }
  const [line] = lines;
  const pattern = officePictureFillPattern({
    width: line.width, height: line.height, natural: { width: picture.width, height: picture.height },
    options: { tile: { ...picture.tile, flip: "none" } },
  });
  if (!pattern) return null;
  return {
    count: 1, repeat: "repeat",
    size: `${num(pattern.width * line.width)}px ${num(pattern.height * line.height)}px`,
    position: `${num(line.left + pattern.x * line.width)}px ${num(line.top + pattern.y * line.height)}px`,
  };
}
