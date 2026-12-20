/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The ONE painter for warped text (WordArt Transform) in the three editors.
 *
 * The browser lays the words out exactly as it lays out any shape's words —
 * same fonts, wrapping, alignment and runs — inside a SOURCE element the host
 * already renders. This module reads that layout back glyph by glyph
 * (`collectTextWarpGlyphs`) and paints it onto a canvas through the shared
 * geometry in `office-text-warp.ts`, whose rules were measured against Word
 * (docs/office-graphics/TEXT-WARP.md):
 *
 * - envelope / fit: the lines are grouped over the preset's bands (earlier
 *   bands first); each group's TIGHT INK rectangle is cut into thin vertical
 *   strips and every strip is mapped onto the band by arc length, two affine
 *   triangles per strip — the standard's point mapping, sampled;
 * - follow: every glyph is drawn rigidly, rotated onto the path and scaled
 *   by `R / (R + h)` (`textWarpFollowGlyphs`).
 *
 * The source stays in the DOM (selection, caret, find, accessibility); the
 * host only makes its glyphs transparent while the canvas shows them.
 */

import {
  OFFICE_TEXT_OUTLINE_COLOR,
  OFFICE_TEXT_OUTLINE_DASH,
  OFFICE_TEXT_OUTLINE_JOIN,
  OFFICE_TEXT_OUTLINE_WIDTH,
  officeTextOutlineCanvas,
  officeTextOutlineCanvasFill,
  officeTextOutlineStrokeOfMarks,
  type OfficeTextOutlineStroke,
} from "./office-text-outline/office-text-outline-css";
import {
  type OfficeTextWarp,
  type TextWarpPath,
  textWarpBands,
  textWarpDrawing,
  textWarpEnvelopePoint,
  textWarpFollowGlyphs,
  textWarpGroupSizes,
} from "./office-text-warp";
import { drawnCharacters } from "./office-text-outline/drawn-characters";
import { officeGradientAngleForBox, type OfficeShapeGradient } from "./office-shape-paint";

export type { OfficeTextWarp };

/** One glyph as the browser laid it out, in the text box's CSS pixels. */
export interface TextWarpGlyph {
  readonly text: string;
  /** Left edge of the glyph's advance. */
  readonly x: number;
  /** Baseline. */
  readonly baseline: number;
  readonly advance: number;
  readonly font: string;
  readonly fill: string;
  readonly stroke: string | null;
  readonly strokeWidth: number;
  /** The outline is Office's: centred on the glyph, over its fill. */
  readonly strokeOver?: boolean;
  /** Its join, cap and dash (round and solid where none is stated). */
  readonly strokeLine?: OfficeTextOutlineStroke;
  readonly line: number;
  /** Ascent / descent of the glyph's font at its size (line metrics). */
  readonly ascent: number;
  readonly descent: number;
  readonly fontSize: number;
}

export interface TextWarpPaintInput {
  readonly warp: OfficeTextWarp;
  /** The geometry box (the text box inside the insets), CSS px. */
  readonly width: number;
  readonly height: number;
  readonly glyphs: readonly TextWarpGlyph[];
  /** Device pixels per CSS pixel of the target canvas. */
  readonly scale: number;
  /** Where the geometry box's origin sits on the canvas, CSS px. */
  readonly originX: number;
  readonly originY: number;
  readonly align?: "left" | "center" | "right" | "justify";
  /** The words' outer shadow (the shared text paint's), CSS px. */
  readonly shadow?: TextWarpShadow | null;
  /**
   * The words' gradient fill (the shared text paint's `fillGradient`): one
   * ramp over the geometry box, as Word paints a WordArt's -- not one per
   * glyph. The glyphs' own fill colour then only says where the words are.
   */
  readonly fillGradient?: OfficeShapeGradient | null;
  /**
   * PowerPoint's and Excel's fit (`TextWarpSurfaceOptions.frameRect`): the fill's ink edge to edge, the spaces that end
   * a line left free, the outline past it at its own width.
   */
  readonly fillsBox?: boolean;
}

/**
 * The shared text shadow (`OfficeTextShadow`), as the painter draws it: a
 * copy of the warped words, transformed about one of the geometry box's nine
 * anchors and then moved by its offset. The transform is DrawingML's
 * (`a:outerShdw` / `w14:shadow`), as Word was measured drawing it
 * (`office_text_paint.SHADOW_TRANSFORM_KEYS`): with `(x, y)` from the anchor
 * and y down, `x' = sx*x + tan(kx)*y`, `y' = tan(ky)*x + sy*y`.
 */
export interface TextWarpShadow {
  readonly color: string;
  readonly blur: number;
  readonly offsetX: number;
  readonly offsetY: number;
  readonly opacity: number;
  /** `@sx`, percent; absent = 100. */
  readonly scale?: number;
  /** `@sy`, percent, when it differs from `scale`; negative = flipped. */
  readonly scaleY?: number;
  /** `@kx` / `@ky`, degrees. */
  readonly skewX?: number;
  readonly skewY?: number;
  /** `@algn`; absent = the centre. */
  readonly align?: "tl" | "t" | "tr" | "l" | "ctr" | "r" | "bl" | "b" | "br";
}

/** The shadow's 2x2 transform `[sx, tan(ky), tan(kx), sy]` (canvas a, b, c, d). */
export function textWarpShadowMatrix(shadow: TextWarpShadow): [number, number, number, number] {
  const sx = (shadow.scale ?? 100) / 100;
  const sy = (shadow.scaleY ?? shadow.scale ?? 100) / 100;
  const radians = (degrees: number | undefined) => ((degrees ?? 0) * Math.PI) / 180;
  return [sx, Math.tan(radians(shadow.skewY)), Math.tan(radians(shadow.skewX)), sy];
}

/** Where on a `width` x `height` box the shadow's anchor sits. */
export function textWarpShadowAnchor(shadow: TextWarpShadow, width: number, height: number): [number, number] {
  const align = shadow.align ?? "ctr";
  const x = align.endsWith("l") ? 0 : align.endsWith("r") && align !== "ctr" ? width : width / 2;
  const y = align.startsWith("t") ? 0 : align.startsWith("b") ? height : height / 2;
  return [x, y];
}

/** How far past the geometry box the shadow can reach, CSS px. */
export function textWarpShadowBleed(shadow: TextWarpShadow, width: number, height: number): number {
  const [a, b, c, d] = textWarpShadowMatrix(shadow);
  const [ax, ay] = textWarpShadowAnchor(shadow, width, height);
  let reach = 0;
  for (const [x, y] of [[0, 0], [width, 0], [0, height], [width, height]]) {
    const dx = x - ax;
    const dy = y - ay;
    const tx = ax + a * dx + c * dy + shadow.offsetX;
    const ty = ay + b * dx + d * dy + shadow.offsetY;
    reach = Math.max(reach, -tx, tx - width, -ty, ty - height);
  }
  return Math.ceil(Math.max(0, reach) + shadow.blur * 2);
}

/** The browser's canvas, narrowed to what the painter needs (testable). */
type Canvas2D = CanvasRenderingContext2D;

const MAX_STRIPS = 720;

/** Lines in order, each the glyphs it holds. */
export function textWarpLines(glyphs: readonly TextWarpGlyph[]): TextWarpGlyph[][] {
  const lines = new Map<number, TextWarpGlyph[]>();
  for (const glyph of glyphs) {
    const line = lines.get(glyph.line) ?? [];
    line.push(glyph);
    lines.set(glyph.line, line);
  }
  return [...lines.entries()].sort((a, b) => a[0] - b[0]).map(([, line]) => line);
}







export function textWarpFollowBleed(preset: unknown, glyphs: readonly TextWarpGlyph[]): number {
  if (textWarpDrawing(preset) !== "follow") return 0;
  const lines = textWarpLines(glyphs).map((line) => Math.max(...line.map((glyph) => glyph.ascent + glyph.descent + glyph.strokeWidth)));
  return Math.ceil(lines.reduce((sum, height) => sum + height, 0));
}

/**
 * Which part of a glyph a pass draws: all of it, its outline, its fill, or
 * its whole `silhouette` (outline and an opaque fill: where the glyph IS,
 * whatever it is painted with -- a gradient-filled glyph's own fill colour is
 * transparent, and a see-through one is faint); or, where the outline is drawn
 * after the words are bent (`fillsBox`), its fill in its own colour alone
 * (`paint`) and where that fill is (`ink`).
 */
type GlyphPart = "all" | "stroke" | "fill" | "silhouette" | "paint" | "ink";

function drawGlyph(context: Canvas2D, glyph: TextWarpGlyph, x: number, y: number, part: GlyphPart = "all"): void {
  context.font = glyph.font;
  const stroke = () => {
    if (part === "fill" || part === "paint" || part === "ink" || !glyph.stroke || !(glyph.strokeWidth > 0)) return;
    const line = glyph.strokeLine;
    context.lineJoin = line?.join ?? "round";
    context.miterLimit = line?.miterLimit ?? 10;
    context.lineCap = line?.dash ? line.cap : "round";
    context.setLineDash(line?.dash ? line.dash.map((length) => length * glyph.strokeWidth) : []);
    context.lineWidth = glyph.strokeWidth;
    context.strokeStyle = glyph.stroke;
    // Office's outline follows each glyph's merged outline (no line inside
    // where its contours overlap) once the glyphs' outlines are kept.
    if (!(glyph.strokeOver && officeTextOutlineCanvas(context as CanvasRenderingContext2D, glyph.text, x, y, glyph.strokeWidth))) {
      context.strokeText(glyph.text, x, y);
    }
    context.setLineDash([]);
  };
  if (!glyph.strokeOver) stroke();
  if (part !== "stroke") {
    // A fill-only pass draws where the words ARE (it is painted afterwards).
    context.fillStyle = part === "all" || part === "paint" ? glyph.fill : "#000000";
    // An outlined glyph is filled from its band's own outline where an
    // installed font would draw another one under it.
    const outlined = glyph.strokeOver && Boolean(glyph.stroke) && glyph.strokeWidth > 0;
    if (!(outlined && officeTextOutlineCanvasFill(context as CanvasRenderingContext2D, glyph.text, x, y))) context.fillText(glyph.text, x, y);
  }
  if (glyph.strokeOver) stroke();
}

function inkBounds(context: Canvas2D, width: number, height: number): [number, number, number, number] | null {
  if (width <= 0 || height <= 0) return null;
  const data = context.getImageData(0, 0, width, height).data;
  let left = width;
  let right = -1;
  let top = height;
  let bottom = -1;
  for (let y = 0; y < height; y += 1) {
    const row = y * width * 4;
    for (let x = 0; x < width; x += 1) {
      if (data[row + x * 4 + 3] > 8) {
        if (x < left) left = x;
        if (x > right) right = x;
        if (y < top) top = y;
        if (y > bottom) bottom = y;
      }
    }
  }
  return right < 0 ? null : [left, top, right + 1, bottom + 1];
}

/** The 2×3 affine transform taking triangle `s` onto triangle `d`. */
export function triangleTransform(
  s: readonly [number, number][],
  d: readonly [number, number][],
): [number, number, number, number, number, number] | null {
  const [[x0, y0], [x1, y1], [x2, y2]] = s;
  const det = (x1 - x0) * (y2 - y0) - (x2 - x0) * (y1 - y0);
  if (Math.abs(det) < 1e-9) return null;
  const [[u0, v0], [u1, v1], [u2, v2]] = d;
  const a = ((u1 - u0) * (y2 - y0) - (u2 - u0) * (y1 - y0)) / det;
  const c = ((u2 - u0) * (x1 - x0) - (u1 - u0) * (x2 - x0)) / det;
  const b = ((v1 - v0) * (y2 - y0) - (v2 - v0) * (y1 - y0)) / det;
  const dd = ((v2 - v0) * (x1 - x0) - (v1 - v0) * (x2 - x0)) / det;
  return [a, b, c, dd, u0 - a * x0 - c * y0, v0 - b * x0 - dd * y0];
}

function grow(points: [number, number][], by: number): [number, number][] {
  const cx = (points[0][0] + points[1][0] + points[2][0]) / 3;
  const cy = (points[0][1] + points[1][1] + points[2][1]) / 3;
  return points.map(([x, y]) => {
    const dx = x - cx;
    const dy = y - cy;
    const length = Math.hypot(dx, dy) || 1;
    return [x + (dx / length) * by, y + (dy / length) * by];
  });
}

/** Where the furthest line that ends in spaces ends, left to right; -Infinity where none does. */
function trailingSpaceEnd(glyphs: readonly TextWarpGlyph[]): number {
  return Math.max(-Infinity, ...textWarpLines(glyphs).map((line) => {
    const last = line.reduce((far, glyph) => (glyph.x > far.x ? glyph : far));
    return last.text.trim() ? -Infinity : last.x + last.advance;
  }));
}

/**
 * The outline of words already bent, `width` device pixels wide whatever the words were stretched
 * by, as PowerPoint draws it: what the words' own shape covers moved round a circle of half the
 * width, less what it covers at every place on it (the half inside the letters), in one colour.
 */
function outlineOfBentWords(shape: HTMLCanvasElement, width: number, color: string, inside: boolean): HTMLCanvasElement | null {
  const copy = () => {
    const canvas = shape.ownerDocument.createElement("canvas");
    canvas.width = shape.width;
    canvas.height = shape.height;
    return canvas;
  };
  const ring = copy();
  const context = ring.getContext("2d");
  if (!context) return null;
  const radius = width / 2;
  const steps = Math.min(48, Math.max(12, Math.ceil(radius * 8)));
  const round = Array.from({ length: steps }, (_, at) => [Math.cos((at / steps) * 2 * Math.PI) * radius, Math.sin((at / steps) * 2 * Math.PI) * radius] as const);
  for (const [x, y] of round) context.drawImage(shape, x, y);
  context.globalCompositeOperation = "source-in";
  context.fillStyle = color;
  context.fillRect(0, 0, ring.width, ring.height);
  if (!inside) return ring;
  const core = copy();
  const inner = core.getContext("2d");
  if (!inner) return ring;
  // (Laid on itself: the bent words are put together from strips whose seams are not quite opaque,
  // and the steps below would multiply that into the letters' middle.)
  for (let time = 0; time < 5; time += 1) inner.drawImage(shape, 0, 0);
  const solid = copy();
  solid.getContext("2d")?.drawImage(core, 0, 0);
  inner.globalCompositeOperation = "destination-in";
  for (const [x, y] of round) inner.drawImage(solid, x, y);
  context.globalCompositeOperation = "destination-out";
  context.drawImage(core, 0, 0);
  return ring;
}

function paintEnvelope(
  context: Canvas2D,
  input: TextWarpPaintInput,
  document: Document,
  part: GlyphPart = "all",
): void {
  const bands = textWarpBands(input.warp.preset, input.width, input.height, input.warp.adjustments, 48);
  if (!bands?.length) return;
  const lines = textWarpLines(input.glyphs);
  const sizes = textWarpGroupSizes(lines.length, bands.length);
  const scale = input.scale;
  let cursor = 0;
  bands.forEach(([top, bottom], bandIndex) => {
    const group = lines.slice(cursor, cursor + sizes[bandIndex]).flat();
    cursor += sizes[bandIndex];
    if (!group.length) return;
    // The group's own layout, unwarped, on a scratch canvas big enough for
    // every glyph's line box. The words are usually STRETCHED onto the band,
    // so they are drawn at the resolution they end up at, not at their size.
    const minX = Math.min(...group.map((g) => g.x)) - 4;
    const maxX = Math.max(...group.map((g) => g.x + g.advance)) + 4;
    const minY = Math.min(...group.map((g) => g.baseline - g.ascent * 1.4)) - 4;
    const maxY = Math.max(...group.map((g) => g.baseline + g.descent * 1.4)) + 4;
    const render = (resolution: number, squash: readonly [number, number] = [1, 1]) => {
      const resolutionX = resolution * squash[0];
      const resolutionY = resolution * squash[1];
      const sourceWidth = Math.max(1, Math.ceil((maxX - minX) * resolutionX));
      const sourceHeight = Math.max(1, Math.ceil((maxY - minY) * resolutionY));
      if (sourceWidth * sourceHeight > 16_000_000) return null;
      const canvas = document.createElement("canvas");
      canvas.width = sourceWidth;
      canvas.height = sourceHeight;
      const sourceContext = canvas.getContext("2d", { willReadFrequently: true });
      if (!sourceContext) return null;
      sourceContext.setTransform(resolutionX, 0, 0, resolutionY, -minX * resolutionX, -minY * resolutionY);
      sourceContext.textBaseline = "alphabetic";
      // The band is fitted to the ink of the WHOLE glyphs -- their
      // silhouette -- whichever part this pass draws and whatever paints
      // them: an outline pass and a fill pass must land on the same strips
      // (or the outline would sit beside its own fill), and words whose own
      // fill colour is transparent still have a place.
      for (const glyph of group) drawGlyph(sourceContext, glyph, glyph.x, glyph.baseline, input.fillsBox ? "ink" : "silhouette");
      const bounds = inkBounds(sourceContext, sourceWidth, sourceHeight);
      if (!bounds) return null;
      
      // "O saco de carvão " leaves its last space free at the box's right edge.
      if (input.fillsBox) bounds[2] = Math.min(sourceWidth, Math.max(bounds[2], (trailingSpaceEnd(group) - minX) * resolutionX));
      sourceContext.save();
      sourceContext.setTransform(1, 0, 0, 1, 0, 0);
      sourceContext.clearRect(0, 0, sourceWidth, sourceHeight);
      sourceContext.restore();
      for (const glyph of group) drawGlyph(sourceContext, glyph, glyph.x, glyph.baseline, part);
      return { canvas, bounds, resolution };
    };
    let drawn = render(scale);
    if (!drawn) return;
    const bandHeight = Math.max(
      ...[0, 0.25, 0.5, 0.75, 1].map((u) => {
        const [tx, ty] = textWarpEnvelopePoint(top as TextWarpPath, bottom as TextWarpPath, u, 0);
        const [bx, by] = textWarpEnvelopePoint(top as TextWarpPath, bottom as TextWarpPath, u, 1);
        return Math.hypot(bx - tx, by - ty);
      }),
    );
    const stretch = Math.max(
      (bandHeight * scale) / Math.max(1, drawn.bounds[3] - drawn.bounds[1]),
      (input.width * scale) / Math.max(1, drawn.bounds[2] - drawn.bounds[0]),
    );
    if (stretch > 1.25) drawn = render(scale * Math.min(8, stretch)) ?? drawn;
    // Words SQUEEZED onto the band (more than two source pixels to one
    // device pixel along an axis) are drawn again already squeezed along
    // that axis: the canvas samples a few source rows per device row, so a
    // thin stroke between them never lands -- R234-D21's 1 pt "DRAFT" strip
    // lost the T's bar, ending about 37 pt short of Word's, which fills the
    // glyph outlines at that size (a bar becomes a faint hairline). The fit
    // stays on the ink measured unsqueezed.
    if (!textWarpSquashOff(document)) {
      const [inkLeft, inkTopEdge, inkRight, inkBottomEdge] = drawn.bounds;
      const squash: [number, number] = [
        Math.min(1, (2 * input.width * scale) / Math.max(1, inkRight - inkLeft)),
        Math.min(1, (2 * bandHeight * scale) / Math.max(1, inkBottomEdge - inkTopEdge)),
      ];
      if (squash[0] < 1 || squash[1] < 1) {
        const squeezed = render(drawn.resolution, squash);
        if (squeezed) {
          drawn = {
            ...squeezed,
            bounds: [inkLeft * squash[0], inkTopEdge * squash[1], inkRight * squash[0], inkBottomEdge * squash[1]],
          };
        }
      }
    }
    const source = drawn.canvas;
    const [left, inkTop, right, inkBottom] = drawn.bounds;
    const inkWidth = right - left;
    // About one strip per two device pixels of the band, never more strips
    // than the source has columns.
    const strips = Math.max(1, Math.min(MAX_STRIPS, Math.floor(inkWidth), Math.ceil((input.width * scale) / 2)));
    const toCanvas = ([x, y]: readonly [number, number]): [number, number] => [
      (input.originX + x) * scale,
      (input.originY + y) * scale,
    ];
    const pointAt = (u: number, v: number) =>
      toCanvas(textWarpEnvelopePoint(top as TextWarpPath, bottom as TextWarpPath, u, v));
    if (input.fillsBox) {
      // Two straight edges one over the other (WordArt's Square): one stretch, no strips to join.
      const corner = pointAt(0, 0);
      const across = pointAt(1, 0);
      const down = pointAt(0, 1);
      const flat = [[0.25, 0], [0.5, 1], [0.75, 0], [0.8, 1], [1, 1]].every(([u, v]) => {
        const [x, y] = pointAt(u, v);
        return (
          Math.abs(corner[0] + u * (across[0] - corner[0]) + v * (down[0] - corner[0]) - x) < 0.05 &&
          Math.abs(corner[1] + u * (across[1] - corner[1]) + v * (down[1] - corner[1]) - y) < 0.05
        );
      });
      const transform = flat ? triangleTransform([[left, inkTop], [right, inkTop], [left, inkBottom]], [corner, across, down]) : null;
      if (transform) {
        context.save();
        context.setTransform(...transform);
        context.drawImage(source, 0, 0);
        context.restore();
        return;
      }
    }
    for (let index = 0; index < strips; index += 1) {
      const u0 = index / strips;
      const u1 = (index + 1) / strips;
      const sx0 = left + u0 * inkWidth;
      const sx1 = left + u1 * inkWidth;
      const tl = pointAt(u0, 0);
      const tr = pointAt(u1, 0);
      const br = pointAt(u1, 1);
      const bl = pointAt(u0, 1);
      for (const [src, dst] of [
        [[[sx0, inkTop], [sx1, inkTop], [sx0, inkBottom]], [tl, tr, bl]],
        [[[sx1, inkTop], [sx1, inkBottom], [sx0, inkBottom]], [tr, br, bl]],
      ] as [[number, number][], [number, number][]][]) {
        const transform = triangleTransform(src, dst);
        if (!transform) continue;
        const clip = grow(dst, 0.6);
        context.save();
        context.beginPath();
        context.moveTo(clip[0][0], clip[0][1]);
        context.lineTo(clip[1][0], clip[1][1]);
        context.lineTo(clip[2][0], clip[2][1]);
        context.closePath();
        context.clip();
        context.setTransform(...transform);
        context.drawImage(source, 0, 0);
        context.restore();
      }
    }
  });
}

function paintFollow(
  context: Canvas2D,
  input: TextWarpPaintInput,
  document: Document,
  part: GlyphPart = "all",
): void {
  const lines = textWarpLines(input.glyphs);
  const measure = document.createElement("canvas").getContext("2d");
  const placements = textWarpFollowGlyphs(
    input.warp.preset,
    input.width,
    input.height,
    lines.map((line) => {
      let inkHeight = 0;
      if (measure) {
        for (const glyph of line) {
          measure.font = glyph.font;
          const metrics = measure.measureText(glyph.text);
          inkHeight = Math.max(inkHeight, metrics.actualBoundingBoxAscent + metrics.actualBoundingBoxDescent);
        }
      }
      const size = Math.max(...line.map((glyph) => glyph.fontSize));
      return {
        advances: line.map((glyph) => glyph.advance),
        size,
        inkHeight: inkHeight || size,
        lineHeight: Math.max(...line.map((glyph) => glyph.ascent + glyph.descent)),
        align: input.align ?? "center",
      };
    }),
    input.warp.adjustments,
  );
  if (!placements) return;
  context.textBaseline = "alphabetic";
  lines.forEach((line, lineIndex) => {
    const placed = placements[lineIndex];
    if (!placed) return;
    line.forEach((glyph, glyphIndex) => {
      const place = placed[glyphIndex];
      if (!place) return;
      context.save();
      context.setTransform(input.scale, 0, 0, input.scale, input.originX * input.scale, input.originY * input.scale);
      context.translate(place.x, place.y);
      context.rotate(place.angle);
      context.scale(place.scale, place.scale);
      drawGlyph(context, glyph, 0, 0, part);
      context.restore();
    });
  });
}

/**
 * Paint warped words onto `canvas` (already sized to the host, device pixels).
 * Returns false when this warp draws nothing different from plain text.
 */
export function paintOfficeTextWarp(canvas: HTMLCanvasElement, input: TextWarpPaintInput): boolean {
  const drawing = textWarpDrawing(input.warp.preset);
  const context = canvas.getContext("2d");
  if (!context || !drawing || drawing === "none") return false;
  context.setTransform(1, 0, 0, 1, 0, 0);
  context.clearRect(0, 0, canvas.width, canvas.height);
  if (!input.glyphs.length || input.width <= 0 || input.height <= 0) return true;
  const shadow = input.shadow;
  // With a shadow the words are drawn once on a layer: the layer tinted and
  // moved is the shadow, the layer itself the words (Office draws a WordArt's
  // shadow as a copy of its warped glyphs).
  const layer = shadow ? canvas.ownerDocument.createElement("canvas") : canvas;
  if (shadow) {
    layer.width = canvas.width;
    layer.height = canvas.height;
  }
  const target = layer.getContext("2d");
  if (!target) return false;
  const paintWords = (onto: Canvas2D, part: GlyphPart) => {
    if (drawing === "follow") paintFollow(onto, input, canvas.ownerDocument, part);
    else paintEnvelope(onto, input, canvas.ownerDocument, part);
  };
  const gradient = input.fillGradient ?? null;
  const filled = gradient ? canvas.ownerDocument.createElement("canvas") : null;
  if (filled) {
    filled.width = layer.width;
    filled.height = layer.height;
  }
  const filledContext = filled ? filled.getContext("2d") : null;
  if (gradient && filled && filledContext) {
    // A gradient fill is ONE ramp over the geometry box. The outlines are
    // drawn as they are; the fills are drawn as a silhouette, the ramp is
    // painted into it, and it goes over the outlines as a glyph's fill does.
    paintWords(target, "stroke");
    paintWords(filledContext, "fill");
    const s = input.scale;
    const left = input.originX * s;
    const top = input.originY * s;
    const width = input.width * s;
    const height = input.height * s;
    // CSS's gradient line: through the centre, long enough to reach the
    // corners (0deg runs to the top, clockwise positive).
    const angle = (officeGradientAngleForBox(gradient, input.width, input.height) * Math.PI) / 180;
    const dx = Math.sin(angle);
    const dy = -Math.cos(angle);
    const half = (Math.abs(width * dx) + Math.abs(height * dy)) / 2;
    const cx = left + width / 2;
    const cy = top + height / 2;
    const ramp = filledContext.createLinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half);
    for (const stop of gradient.stops) ramp.addColorStop(Math.min(1, Math.max(0, stop.position)), stop.color);
    filledContext.save();
    filledContext.setTransform(1, 0, 0, 1, 0, 0);
    filledContext.globalCompositeOperation = "source-in";
    filledContext.fillStyle = ramp;
    filledContext.fillRect(0, 0, filled.width, filled.height);
    filledContext.restore();
    target.save();
    target.setTransform(1, 0, 0, 1, 0, 0);
    target.drawImage(filled, 0, 0);
    target.restore();
  } else if (input.fillsBox && drawing !== "follow" && input.glyphs.some((glyph) => glyph.stroke && glyph.strokeWidth > 0)) {
    // The words first, then their outline at its own width: drawn before they are bent it was
    
    const { stroke, strokeWidth, strokeOver } = input.glyphs.find((glyph) => glyph.stroke && glyph.strokeWidth > 0)!;
    const shape = canvas.ownerDocument.createElement("canvas");
    shape.width = layer.width;
    shape.height = layer.height;
    const shapeContext = shape.getContext("2d");
    if (shapeContext) paintWords(shapeContext, "ink");
    const outline = shapeContext ? outlineOfBentWords(shape, strokeWidth * input.scale, stroke!, strokeOver === true) : null;
    const lay = () => {
      if (!outline) return;
      target.save();
      target.setTransform(1, 0, 0, 1, 0, 0);
      target.drawImage(outline, 0, 0);
      target.restore();
    };
    if (!strokeOver) lay();
    paintWords(target, "paint");
    if (strokeOver) lay();
  } else {
    paintWords(target, "all");
  }
  if (shadow && layer !== canvas) {
    const tint = canvas.ownerDocument.createElement("canvas");
    tint.width = layer.width;
    tint.height = layer.height;
    const tintContext = tint.getContext("2d");
    if (tintContext) {
      tintContext.drawImage(layer, 0, 0);
      tintContext.globalCompositeOperation = "source-in";
      tintContext.fillStyle = shadow.color;
      tintContext.fillRect(0, 0, tint.width, tint.height);
      const s = input.scale;
      const [a, b, c, d] = textWarpShadowMatrix(shadow);
      const [boxX, boxY] = textWarpShadowAnchor(shadow, input.width, input.height);
      const anchorX = (input.originX + boxX) * s;
      const anchorY = (input.originY + boxY) * s;
      context.save();
      context.globalAlpha = shadow.opacity;
      if (shadow.blur > 0) context.filter = `blur(${shadow.blur * s}px)`;
      // About the anchor: p' = anchor + M (p - anchor) + offset.
      context.setTransform(
        a,
        b,
        c,
        d,
        anchorX - a * anchorX - c * anchorY + shadow.offsetX * s,
        anchorY - b * anchorX - d * anchorY + shadow.offsetY * s,
      );
      context.drawImage(tint, 0, 0);
      context.restore();
    }
    context.drawImage(layer, 0, 0);
  }
  return true;
}

 
const JOINED_LETTERS = /[\u0600-\u08ff\u0900-\u0dff\ufb50-\ufdff\ufe70-\ufefc]/;

function segments(text: string): string[] {
  if (JOINED_LETTERS.test(text)) return text.match(/\s+|\S+/g) ?? [];
  const Segmenter = (Intl as unknown as { Segmenter?: new (locale?: string, options?: object) => { segment(input: string): Iterable<{ segment: string }> } }).Segmenter;
  if (Segmenter) return [...new Segmenter(undefined, { granularity: "grapheme" }).segment(text)].map((part) => part.segment);
  return Array.from(text);
}

/** The text fill a run states between `element` and `root` (its own inline
 * `-webkit-text-fill-color`, the nearest one), or "". */
function statedTextFill(element: HTMLElement, root: HTMLElement): string {
  for (let current: HTMLElement | null = element; current && current !== root; current = current.parentElement) {
    const stated = current.style.getPropertyValue("-webkit-text-fill-color").trim();
    if (stated) return stated;
  }
  return "";
}

/**
 * Every visible glyph under `root`, as laid out, in `root`'s own CSS pixels
 * (a host scaled by a CSS transform is measured in its untransformed space).
 */
export function collectTextWarpGlyphs<Note extends object = object>(
  root: HTMLElement,
  /** What else to keep of the words' own element (null leaves its words out). */
  note?: (style: CSSStyleDeclaration, parent: HTMLElement) => Note | null,
): (TextWarpGlyph & Note)[] {
  const document = root.ownerDocument;
  const view = document.defaultView;
  const bounds = root.getBoundingClientRect();
  const zoom = root.offsetWidth > 0 ? bounds.width / root.offsetWidth : 1;
  if (!view || !(zoom > 0)) return [];
  const measure = document.createElement("canvas").getContext("2d");
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const glyphs: (TextWarpGlyph & Note)[] = [];
  const lineTops: number[] = [];
  const range = document.createRange();
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const parent = node.parentElement;
    if (!parent) continue;
    const style = view.getComputedStyle(parent);
    if (style.display === "none") continue;
    const noted = note ? note(style, parent) : ({} as Note);
    if (!noted) continue;
    const fontSize = Number.parseFloat(style.fontSize) || 16;
    const font = `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
    let ascent = fontSize * 0.9;
    let descent = fontSize * 0.25;
    if (measure) {
      measure.font = font;
      const metrics = measure.measureText("Hg");
      ascent = metrics.fontBoundingBoxAscent || ascent;
      descent = metrics.fontBoundingBoxDescent || descent;
    }
    // An outline stated as Office draws it (office-text-outline-css.ts): a
    // centred, round stroke of its width over the fill. Otherwise whatever
    // the words' CSS stroke is, under it.
    const officeWidthPt = Number.parseFloat(style.getPropertyValue(OFFICE_TEXT_OUTLINE_WIDTH));
    const officeColor = style.getPropertyValue(OFFICE_TEXT_OUTLINE_COLOR).trim();
    const office = officeWidthPt > 0 && /^#[0-9a-f]{6}$/i.test(officeColor);
    const strokeLine = office
      ? officeTextOutlineStrokeOfMarks(style.getPropertyValue(OFFICE_TEXT_OUTLINE_JOIN), style.getPropertyValue(OFFICE_TEXT_OUTLINE_DASH))
      : undefined;
    const strokeWidth = office ? (officeWidthPt * 96) / 72 : Number.parseFloat(style.getPropertyValue("-webkit-text-stroke-width")) || 0;
    const stroke = strokeWidth > 0 ? (office ? officeColor : style.getPropertyValue("-webkit-text-stroke-color") || null) : null;
    // A Word text fill (`w14:textFill`, the mark's `-webkit-text-fill-color`)
    // over the run's colour: R471-D27's white words with a navy outline were
    // painted navy. Only a fill a run STATES (inline, between the glyph and
    // the source) counts: the computed one is also what hides the source's
    // own glyphs (`hide: "fill"`, transparent), and read from there every
    // body WordArt was painted without a fill. A gradient fill (clipped
    // background) keeps the colour.
    const textFill = statedTextFill(parent, root);
    const clippedFill = (style.backgroundImage || "none") !== "none";
    const fill = style.getPropertyValue("--office-text-warp-fill") || (textFill && !clippedFill ? textFill : style.color);
    let offset = 0;
    for (const text of segments(node.data)) {
      const start = offset;
      offset += text.length;
      // A space still advances the line (it is measured) and draws nothing.
      range.setStart(node, start);
      range.setEnd(node, offset);
      const rect = range.getClientRects()[0];
      if (!rect || rect.width <= 0) continue;
      const x = (rect.left - bounds.left) / zoom;
      const top = (rect.top - bounds.top) / zoom;
      const height = rect.height / zoom;
      // The line box: glyphs whose boxes overlap one already seen share it.
      let line = lineTops.findIndex((seen) => Math.abs(seen - top) < height * 0.5);
      if (line < 0) {
        line = lineTops.length;
        lineTops.push(top);
      }
      const baseline = top + (height - (ascent + descent)) / 2 + ascent;
      // All Caps and Small Caps are the run's style; the text keeps the letters typed.
      const drawn = drawnCharacters(text, style);
      const size = drawn[0]?.size ?? 1;
      glyphs.push({
        ...noted,
        text: drawn.map((part) => part.text).join(""),
        x,
        baseline,
        advance: rect.width / zoom,
        font: size === 1 ? font : `${style.fontStyle} ${style.fontWeight} ${fontSize * size}px ${style.fontFamily}`,
        fill,
        stroke,
        strokeWidth,
        ...(office ? { strokeOver: true, strokeLine } : {}),
        line,
        ascent,
        descent,
        fontSize,
      });
    }
  }
  range.detach?.();
  // Lines in reading order: renumber by their top.
  const order = lineTops.map((top, index) => [top, index] as const).sort((a, b) => a[0] - b[0]);
  const renumber = new Map(order.map(([, index], rank) => [index, rank]));
  return glyphs.map((glyph) => ({ ...glyph, line: renumber.get(glyph.line) ?? glyph.line }));
}

export interface TextWarpSurfaceOptions {
  /** The element whose words are warped (it keeps its layout). */
  readonly source: HTMLElement;
  /**
   * The element the canvas is appended to. By default the canvas covers it
   * and it IS the geometry box; with `overSource` the canvas is laid over the
   * source's own box instead (a ProseMirror frame whose content element
   * cannot hold a foreign child).
   */
  readonly host: HTMLElement;
  readonly overSource?: boolean;
  







  readonly frameRect?: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
  /**
   * How the source's own glyphs give way: `opacity` (the whole element; for a
   * label that is not edited in place) or `fill` (only the glyph fill, so a
   * frame's border, background and caret stay).
   */
  readonly hide?: "opacity" | "fill";
  /** Read the insets from the source's computed padding. */
  readonly insetsFromPadding?: boolean;
  readonly warp: OfficeTextWarp;
  /** Text-box insets, CSS px: the geometry box is the host minus these. */
  readonly insets?: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
  /** `wps:bodyPr@wrap="none"`: the box is as wide as the longest line. */
  readonly noWrap?: boolean;
  readonly align?: "left" | "center" | "right" | "justify";
  /** The words' outer shadow; the canvas grows to hold it. */
  readonly shadow?: TextWarpShadow | null;
  /** The words' gradient fill: one ramp over the geometry box. */
  readonly fillGradient?: OfficeShapeGradient | null;
}

/**
 * Paint `options.source`'s words warped onto `canvas` once, as laid out now
 * (the one drawing `attachOfficeTextWarp` repeats on every change). The canvas
 * is placed over the geometry box; the caller owns it and the source's paint.
 * False when nothing was painted (no box yet, or a warp that bends nothing).
 */
export function paintTextWarpSurface(canvas: HTMLCanvasElement, options: TextWarpSurfaceOptions): boolean {
  // The words are read in the box's own frame: a TURNED box (`rotate(...)` in
  // its own or an ancestor's inline transform) is measured unturned, or every
  // glyph's client rectangle is the turned one's bounding box -- each on a
  // "line" of its own and the zoom read off the turned bounds (R234-D21's
  // 315 degree "DRAFT" band was painted as a short scrawl). The canvas is the
  // box's child: it turns with it again once the turn is put back.
  const turned: [HTMLElement, string][] = [];
  if (!textWarpTurnedMeasureOff(options.host.ownerDocument)) {
    for (
      let element: HTMLElement | null = options.overSource || options.frameRect ? options.source : options.host;
      element && element !== element.ownerDocument.body;
      element = element.parentElement
    ) {
      const transform = element.style.transform;
      if (transform && /rotate\(/.test(transform)) {
        turned.push([element, transform]);
        element.style.transform = transform.replace(/rotate\([^)]*\)/g, "").trim();
      }
    }
  }
  // The canvas's own turn from the last paint comes off too: it is placed
  // and measured level, then turned again below.
  if (canvas.hasAttribute(TEXT_WARP_TURNED_ATTRIBUTE)) {
    canvas.style.transform = "";
    canvas.style.transformOrigin = "";
    canvas.removeAttribute(TEXT_WARP_TURNED_ATTRIBUTE);
  }
  try {
    const painted = paintTextWarpSurfaceUnturned(canvas, options);
    // A canvas outside the turned element (a body frame's, laid over its
    // source from the frame's wrapper) is turned itself, about the turned
    // element's centre as CSS turns that element: drawn unturned, the
    // 315 degree "SAMPLE" of corpus 7d3bc247 lay level across the table.
    const outside = turned.filter(([element]) => !element.contains(canvas));
    if (outside.length) {
      const [element] = outside[0];
      const at = element.getBoundingClientRect();
      const origin = canvas.getBoundingClientRect();
      const zoom = element.offsetWidth > 0 ? at.width / element.offsetWidth || 1 : 1;
      const turns = outside
        .flatMap(([, transform]) => transform.match(/rotate\([^)]*\)/g) ?? [])
        .join(" ");
      canvas.style.transformOrigin = `${(at.left + at.width / 2 - origin.left) / zoom}px ${(at.top + at.height / 2 - origin.top) / zoom}px`;
      canvas.style.transform = turns;
      canvas.setAttribute(TEXT_WARP_TURNED_ATTRIBUTE, "");
    }
    return painted;
  } finally {
    for (const [element, transform] of turned) element.style.transform = transform;
  }
}

const TEXT_WARP_TURNED_ATTRIBUTE = "data-office-text-warp-turned";

const TEXT_WARP_SOURCE_STYLE_ID = "mrnote-office-text-warp-source";

/**
 * A source hidden by its fill hides the runs inside it too: a run stating its
 * own Word text fill (`w14:textFill`, an inline `-webkit-text-fill-color`)
 * overrode the source's transparent one and drew its glyphs under the warped
 * canvas (corpus 7d3bc247's "SAMPLE"). The painter still reads the run's own
 * fill from its inline style (`statedTextFill`), which this rule does not
 * change.
 */
function ensureTextWarpSourceStyle(doc: Document): void {
  if (doc.getElementById(TEXT_WARP_SOURCE_STYLE_ID)) return;
  const style = doc.createElement("style");
  style.id = TEXT_WARP_SOURCE_STYLE_ID;
  style.textContent = `[${TEXT_WARP_SOURCE_ATTRIBUTE}="fill"] *{-webkit-text-fill-color:transparent!important}`;
  (doc.head ?? doc.documentElement).append(style);
}



function textWarpSourceRunFillsOff(doc: Document): boolean {
  return (doc.defaultView as (Window & { __docsTextWarpSourceRunFillsOff?: boolean }) | null)?.__docsTextWarpSourceRunFillsOff === true;
}



function textWarpSquashOff(doc: Document): boolean {
  return (doc.defaultView as (Window & { __docsTextWarpSquashOff?: boolean }) | null)?.__docsTextWarpSquashOff === true;
}



function textWarpTurnedMeasureOff(doc: Document): boolean {
  return (doc.defaultView as (Window & { __docsTextWarpTurnedMeasureOff?: boolean }) | null)?.__docsTextWarpTurnedMeasureOff === true;
}

/** The box a shape's words are placed in: what `source` is positioned against. */
const shapeBoxOf = (source: HTMLElement, host: HTMLElement): HTMLElement =>
  (source.offsetParent as HTMLElement | null) ?? host;

function paintTextWarpSurfaceUnturned(canvas: HTMLCanvasElement, options: TextWarpSurfaceOptions): boolean {
  const { source, host, warp } = options;
  const view = host.ownerDocument.defaultView;
  if (!view) return false;
  const box = options.frameRect ? shapeBoxOf(source, host) : options.overSource ? source : host;
  const width = box.offsetWidth;
  const height = box.offsetHeight;
  if (!(width > 0 && height > 0)) return false;
  const bounds = box.getBoundingClientRect();
  const zoom = bounds.width / width || 1;
  const shadow = options.shadow ?? null;
  const laid = collectTextWarpGlyphs(source);
  // Room past the box for letters standing on its edge, and for a shadow that
  // is offset or larger than the words.
  const bent = textWarpDrawing(warp.preset) !== "follow";
  const bleed =
    textWarpFollowBleed(warp.preset, laid) +
    (shadow ? textWarpShadowBleed(shadow, width, height) : 0) +
    (options.frameRect && bent ? Math.ceil(Math.max(0, ...laid.map((glyph) => (glyph.stroke ? glyph.strokeWidth : 0))) / 2) + 1 : 0);
  if (options.overSource || options.frameRect) {
    // Wherever the canvas's containing block is: measure where (0, 0)
    // lands and move by the difference.
    Object.assign(canvas.style, { left: "0px", top: "0px" });
    const origin = canvas.getBoundingClientRect();
    canvas.style.left = `${(bounds.left - origin.left) / zoom - bleed}px`;
    canvas.style.top = `${(bounds.top - origin.top) / zoom - bleed}px`;
  } else {
    canvas.style.left = `${-bleed}px`;
    canvas.style.top = `${-bleed}px`;
  }
  canvas.style.width = `${width + bleed * 2}px`;
  canvas.style.height = `${height + bleed * 2}px`;
  const scale = Math.min(4, Math.max(1, (view.devicePixelRatio || 1) * zoom));
  const pixelWidth = Math.ceil((width + bleed * 2) * scale);
  const pixelHeight = Math.ceil((height + bleed * 2) * scale);
  if (canvas.width !== pixelWidth) canvas.width = pixelWidth;
  if (canvas.height !== pixelHeight) canvas.height = pixelHeight;
  let insets = options.insets ?? { left: 0, top: 0, right: 0, bottom: 0 };
  if (options.frameRect) {
    const { left, top, right, bottom } = options.frameRect;
    insets = { left: left * width, top: top * height, right: (1 - right) * width, bottom: (1 - bottom) * height };
  } else if (options.insetsFromPadding) {
    // The geometry box's own padding: the source's when the words are
    // drawn over it, the host's when the host is the frame.
    const style = view.getComputedStyle(box);
    const border = (side: string) => Number.parseFloat(style.getPropertyValue(`border-${side}-width`)) || 0;
    const padding = (side: string) => Number.parseFloat(style.getPropertyValue(`padding-${side}`)) || 0;
    insets = {
      left: padding("left") + border("left"),
      top: padding("top") + border("top"),
      right: padding("right") + border("right"),
      bottom: padding("bottom") + border("bottom"),
    };
  }
  const sourceBounds = source.getBoundingClientRect();
  let glyphs = laid.map((glyph) => ({
    ...glyph,
    // Into the geometry box's coordinates.
    x: glyph.x + (sourceBounds.left - bounds.left) / zoom - insets.left,
    baseline: glyph.baseline + (sourceBounds.top - bounds.top) / zoom - insets.top,
  }));
  // A line wider than the words' element overflows it at its end, whatever its alignment, where the narrower ones keep
  
  const lines = options.frameRect && (options.align === "center" || options.align === "right") ? textWarpLines(glyphs) : [];
  if (lines.length > 1) {
    const ends = lines.map((line) => [Math.min(...line.map((glyph) => glyph.x)), Math.max(...line.map((glyph) => glyph.x + glyph.advance))]);
    const [from, to] = ends.reduce((widest, end) => (end[1] - end[0] > widest[1] - widest[0] ? end : widest));
    if (to - from > source.clientWidth + 1) {
      const rank = [...new Set(glyphs.map((glyph) => glyph.line))].sort((a, b) => a - b);
      const moves = ends.map(([start, end]) => (options.align === "right" ? to - end : (from + to - start - end) / 2));
      glyphs = glyphs.map((glyph) => ({ ...glyph, x: glyph.x + moves[rank.indexOf(glyph.line)] }));
    }
  }
  let boxWidth = width - insets.left - insets.right;
  if (options.noWrap && glyphs.length) {
    const lines = textWarpLines(glyphs);
    boxWidth = Math.max(
      ...lines.map((line) => line.reduce((sum, glyph) => sum + glyph.advance, 0)),
    );
  }
  return paintOfficeTextWarp(canvas, {
    warp,
    width: boxWidth,
    height: height - insets.top - insets.bottom,
    glyphs,
    scale,
    originX: insets.left + bleed,
    originY: insets.top + bleed,
    align: options.align,
    shadow,
    fillGradient: options.fillGradient ?? null,
    fillsBox: options.frameRect !== undefined,
  });
}

export const TEXT_WARP_SOURCE_ATTRIBUTE = "data-office-text-warp-source";
export const TEXT_WARP_CANVAS_ATTRIBUTE = "data-office-text-warp";

/**
 * Keep a canvas over `host` painted with `source`'s words warped. Repaints on
 * resize, on font load and when the words change. Returns the disposer.
 */
export function attachOfficeTextWarp(options: TextWarpSurfaceOptions): () => void {
  const { source, host, warp } = options;
  const document = host.ownerDocument;
  const view = document.defaultView;
  if (!view || textWarpDrawing(warp.preset) === null || textWarpDrawing(warp.preset) === "none") {
    return () => {};
  }
  const canvas = document.createElement("canvas");
  canvas.setAttribute(TEXT_WARP_CANVAS_ATTRIBUTE, warp.preset);
  canvas.setAttribute("aria-hidden", "true");
  Object.assign(canvas.style, {
    position: "absolute",
    pointerEvents: "none",
  });
  // The source keeps its layout (it is what is measured, selected and read
  // aloud); only its own paint gives way to the canvas.
  const hide = options.hide ?? "opacity";
  const previousOpacity = source.style.opacity;
  const previousFill = source.style.getPropertyValue("-webkit-text-fill-color");
  const runFills = hide === "fill" && !textWarpSourceRunFillsOff(document);
  source.setAttribute(TEXT_WARP_SOURCE_ATTRIBUTE, runFills ? "fill" : "");
  if (runFills) ensureTextWarpSourceStyle(document);
  if (hide === "opacity") source.style.opacity = "0";
  else source.style.setProperty("-webkit-text-fill-color", "transparent");
  host.append(canvas);
  let frame = 0;
  const paint = () => {
    frame = 0;
    paintTextWarpSurface(canvas, options);
  };
  const schedule = () => {
    if (!frame) frame = view.requestAnimationFrame(paint);
  };
  const resize = typeof view.ResizeObserver === "function" ? new view.ResizeObserver(schedule) : null;
  resize?.observe(host);
  resize?.observe(source);
  if (options.frameRect) resize?.observe(shapeBoxOf(source, host));
  const mutation = typeof view.MutationObserver === "function" ? new view.MutationObserver(schedule) : null;
  // Text and child changes only: the source's own `style` is ours to write.
  mutation?.observe(source, { subtree: true, childList: true, characterData: true });
  const fonts = (document as Document & { fonts?: FontFaceSet }).fonts;
  fonts?.addEventListener?.("loadingdone", schedule);
  void fonts?.ready?.then(schedule);
  schedule();
  return () => {
    if (frame) view.cancelAnimationFrame(frame);
    resize?.disconnect();
    mutation?.disconnect();
    fonts?.removeEventListener?.("loadingdone", schedule);
    canvas.remove();
    source.removeAttribute(TEXT_WARP_SOURCE_ATTRIBUTE);
    if (hide === "opacity") source.style.opacity = previousOpacity;
    else source.style.setProperty("-webkit-text-fill-color", previousFill);
  };
}
