/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { POWERPOINT_SHADOW_BLUR_DEVIATION } from "./office-shadow-effects";
import { officeTextShadowTransformed } from "./office-text-paint";
import { powerPointTextShadowScale } from "./presentation/powerpoint-text-shadow-scale";
import {
  collectTextWarpGlyphs,
  textWarpShadowAnchor,
  textWarpShadowMatrix,
  type TextWarpGlyph,
  type TextWarpShadow,
} from "./office-text-warp-render";

export { officeTextShadowTransformed };

export interface TextShadowCopyInput {
  /** The text box (inside its insets), CSS px: the anchor's box. */
  readonly width: number;
  readonly height: number;
  readonly glyphs: readonly TextWarpGlyph[];
  /** Device pixels per CSS pixel of the target canvas. */
  readonly scale: number;
  /** Where the text box's origin sits on the canvas, CSS px. */
  readonly originX: number;
  readonly originY: number;
  readonly shadow: TextWarpShadow;
  /** PowerPoint's rule: a copy a line. */
  readonly eachLine?: boolean;
}

/** What one copy is cast from: the words of it, the shadow as far as their size takes it, its Gaussian's deviation, px. */
export interface TextShadowCast {
  readonly glyphs: readonly TextWarpGlyph[];
  readonly shadow: TextWarpShadow;
  readonly deviation: number;
}

/** The copies a box of words casts: one of them all, or one a line at the size of the line's largest words. */
export function officeTextShadowCasts(glyphs: readonly TextWarpGlyph[], shadow: TextWarpShadow, eachLine: boolean): TextShadowCast[] {
  if (!eachLine) return [{ glyphs, shadow, deviation: shadow.blur }];
  const lines = new Map<number, TextWarpGlyph[]>();
  for (const glyph of glyphs) {
    const line = lines.get(glyph.line);
    if (line) line.push(glyph);
    else lines.set(glyph.line, [glyph]);
  }
  return [...lines.values()].map((line) => {
    const scale = powerPointTextShadowScale(Math.max(...line.map((glyph) => glyph.fontSize)) * 0.75);
    return {
      glyphs: line,
      shadow: { ...shadow, offsetX: shadow.offsetX * scale, offsetY: shadow.offsetY * scale },
      deviation: shadow.blur * scale * POWERPOINT_SHADOW_BLUR_DEVIATION,
    };
  });
}

/**
 * Paint the shadow alone: the glyphs' silhouettes in the shadow's colour,
 * transformed about the anchor (`p' = anchor + M (p - anchor) + offset`),
 * blurred, at the shadow's opacity. Returns false without a 2-D context.
 */
export function paintOfficeTextShadowCopy(canvas: HTMLCanvasElement, input: TextShadowCopyInput): boolean {
  const context = canvas.getContext("2d");
  if (!context) return false;
  context.setTransform(1, 0, 0, 1, 0, 0);
  context.clearRect(0, 0, canvas.width, canvas.height);
  if (!input.glyphs.length || input.width <= 0 || input.height <= 0) return true;
  return officeTextShadowCasts(input.glyphs, input.shadow, input.eachLine === true)
    .map((cast) => paintShadowCast(canvas, context, input, cast)).every(Boolean);
}

function paintShadowCast(canvas: HTMLCanvasElement, context: CanvasRenderingContext2D, input: TextShadowCopyInput, cast: TextShadowCast): boolean {
  const s = input.scale;
  const layer = canvas.ownerDocument.createElement("canvas");
  layer.width = canvas.width;
  layer.height = canvas.height;
  const layerContext = layer.getContext("2d");
  if (!layerContext) return false;
  layerContext.setTransform(s, 0, 0, s, input.originX * s, input.originY * s);
  layerContext.fillStyle = input.shadow.color;
  for (const glyph of cast.glyphs) {
    layerContext.font = glyph.font;
    // The silhouette: where the glyph IS, whatever it is painted with.
    layerContext.fillText(glyph.text, glyph.x, glyph.baseline);
    if (glyph.stroke && glyph.strokeWidth > 0) {
      layerContext.lineWidth = glyph.strokeWidth;
      layerContext.lineJoin = "round";
      layerContext.strokeStyle = input.shadow.color;
      layerContext.strokeText(glyph.text, glyph.x, glyph.baseline);
    }
  }
  // The anchor is on the words' own bounds, not the text box: Windows
  // PowerPoint casts a placeholder's (342 pt tall) and an auto-fit text box's
  // (61 pt) perspective shadow alike, against the words' bottom-left
  
  // Upper Right / Lower Left at 192 dpi).
  const [a, b, c, d, e, f] = officeTextShadowCopyTransform(cast.shadow, officeTextShadowWordBounds(cast.glyphs));
  context.save();
  context.globalAlpha = input.shadow.opacity;
  if (cast.deviation > 0) context.filter = `blur(${cast.deviation * s}px)`;
  // The box-space transform, on the canvas: device px from the box's origin.
  const ox = input.originX * s;
  const oy = input.originY * s;
  context.setTransform(a, b, c, d, ox + e * s - a * ox - c * oy, oy + f * s - b * ox - d * oy);
  context.drawImage(layer, 0, 0);
  context.restore();
  return true;
}

/** The words' bounds in the text box: their advances across, their lines' ascent to descent down. */
export function officeTextShadowWordBounds(glyphs: readonly TextWarpGlyph[]): [number, number, number, number] {
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const glyph of glyphs) {
    left = Math.min(left, glyph.x);
    right = Math.max(right, glyph.x + glyph.advance);
    top = Math.min(top, glyph.baseline - glyph.ascent);
    bottom = Math.max(bottom, glyph.baseline + glyph.descent);
  }
  return Number.isFinite(left) ? [left, top, right, bottom] : [0, 0, 0, 0];
}

/**
 * The shadow copy's affine transform in the text box's own space (CSS px, y
 * down), as canvas `[a, b, c, d, e, f]`: `p' = A + M (p - A) + offset`, `M`
 * the shadow's scale and skew (`textWarpShadowMatrix`) and `A` its anchor
 * (`textWarpShadowAnchor`) on the words' `bounds`. The print draws the same
 * copy through its twin, `office_text_paint.text_shadow_copy_transform`
 * (cases shared: tests/fixtures/office-text-shadow-copy-cases.json).
 */
export function officeTextShadowCopyTransform(
  shadow: TextWarpShadow,
  bounds: readonly [number, number, number, number],
): [number, number, number, number, number, number] {
  const [left, top, right, bottom] = bounds;
  const [a, b, c, d] = textWarpShadowMatrix(shadow);
  const [boxX, boxY] = textWarpShadowAnchor(shadow, right - left, bottom - top);
  const ax = left + boxX;
  const ay = top + boxY;
  return [a, b, c, d, ax - a * ax - c * ay + shadow.offsetX, ay - b * ax - d * ay + shadow.offsetY];
}

/** How far past the text box the shadow of these words can reach, CSS px. */
export function officeTextShadowCopyBleed(
  shadow: TextWarpShadow,
  glyphs: readonly TextWarpGlyph[],
  width: number,
  height: number,
  eachLine = false,
): number {
  let reach = 0;
  for (const cast of officeTextShadowCasts(glyphs, shadow, eachLine)) {
    const [left, top, right, bottom] = officeTextShadowWordBounds(cast.glyphs);
    const [a, b, c, d, e, f] = officeTextShadowCopyTransform(cast.shadow, [left, top, right, bottom]);
    for (const [x, y] of [[left, top], [right, top], [left, bottom], [right, bottom]]) {
      const tx = a * x + c * y + e;
      const ty = b * x + d * y + f;
      reach = Math.max(reach, -tx, tx - width, -ty, ty - height);
    }
  }
  return Math.ceil(Math.max(0, reach) + shadow.blur * 2);
}

export const TEXT_SHADOW_COPY_ATTRIBUTE = "data-office-text-shadow-copy";

/** What a copy of the words behind them is painted from: the text box, inside its insets, on the canvas. */
export interface TextCopyBox {
  readonly width: number;
  readonly height: number;
  readonly scale: number;
  readonly originX: number;
  readonly originY: number;
}

interface TextCopyHost {
  /** The element whose words are copied (untouched). */
  readonly source: HTMLElement;
  






  readonly host: HTMLElement;
  /**
   * The text box the anchor is on: the source by default, or the frame the
   * source sits in when the source is shrink-wrapped to its lines (a deck's
   * show and thumbnails draw a padded frame round a one-line body).
   */
  readonly frame?: HTMLElement;
  /** Read the text box's insets from the frame's computed padding. */
  readonly insetsFromPadding?: boolean;
}

export interface TextShadowCopyOptions extends TextCopyHost {
  readonly shadow: TextWarpShadow;
  readonly eachLine?: boolean;
}

/**
 * Keep a canvas behind `source`'s words painted with their perspective
 * shadow. Returns the disposer.
 */
export function attachOfficeTextShadowCopy({ shadow, eachLine, ...host }: TextShadowCopyOptions): () => void {
  return attachOfficeTextCopy({
    ...host,
    attribute: TEXT_SHADOW_COPY_ATTRIBUTE,
    collect: (source) => collectTextWarpGlyphs(source),
    bleed: (glyphs, width, height) => officeTextShadowCopyBleed(shadow, glyphs, width, height, eachLine),
    paint: (canvas, glyphs, box) => {
      paintOfficeTextShadowCopy(canvas, { ...box, glyphs, shadow, eachLine });
    },
  });
}

/**
 * Keep a canvas behind `source`'s words painted with a copy of them (their
 * perspective shadow, their reflection). Repaints on resize, on font load and
 * when the words change. Returns the disposer.
 */
export function attachOfficeTextCopy<Glyph extends TextWarpGlyph>(options: TextCopyHost & {
  readonly attribute: string;
  readonly collect: (source: HTMLElement) => Glyph[];
  /** How far past the text box the copy reaches, CSS px. */
  readonly bleed: (glyphs: readonly Glyph[], width: number, height: number) => number;
  readonly paint: (canvas: HTMLCanvasElement, glyphs: readonly Glyph[], box: TextCopyBox) => void;
}): () => void {
  const { source, host } = options;
  const document = host.ownerDocument;
  const view = document.defaultView;
  if (!view) return () => {};
  const canvas = document.createElement("canvas");
  canvas.setAttribute(options.attribute, "");
  canvas.setAttribute("aria-hidden", "true");
  const placed = source.parentElement === host ? view.getComputedStyle(source) : null;
  const under = placed !== null && /relative|absolute|fixed|sticky/.test(placed.position);
  Object.assign(canvas.style, { position: "absolute", pointerEvents: "none", zIndex: under ? placed.zIndex : "-1" });
  const previousIsolation = host.style.isolation;
  if (under) host.insertBefore(canvas, source);
  else {
    host.style.isolation = "isolate";
    host.prepend(canvas);
  }
  let frame = 0;
  const paint = () => {
    frame = 0;
    const box = options.frame ?? source;
    const width = box.offsetWidth;
    const height = box.offsetHeight;
    if (!(width > 0 && height > 0)) return;
    const bounds = box.getBoundingClientRect();
    const zoom = bounds.width / width || 1;
    let insets = { left: 0, top: 0, right: 0, bottom: 0 };
    if (options.insetsFromPadding) {
      const style = view.getComputedStyle(box);
      const side = (name: string) =>
        (Number.parseFloat(style.getPropertyValue(`padding-${name}`)) || 0) +
        (Number.parseFloat(style.getPropertyValue(`border-${name}-width`)) || 0);
      insets = { left: side("left"), top: side("top"), right: side("right"), bottom: side("bottom") };
    }
    const boxWidth = width - insets.left - insets.right;
    const boxHeight = height - insets.top - insets.bottom;
    const sourceBounds = source.getBoundingClientRect();
    const glyphs = options.collect(source).map((glyph) => ({
      ...glyph,
      // Into the text box's coordinates.
      x: glyph.x + (sourceBounds.left - bounds.left) / zoom - insets.left,
      baseline: glyph.baseline + (sourceBounds.top - bounds.top) / zoom - insets.top,
    }));
    const bleed = options.bleed(glyphs, boxWidth, boxHeight);
    // Wherever the canvas's containing block is: measure where (0, 0) lands
    // and move by the difference.
    Object.assign(canvas.style, { left: "0px", top: "0px" });
    const origin = canvas.getBoundingClientRect();
    canvas.style.left = `${(bounds.left - origin.left) / zoom - bleed}px`;
    canvas.style.top = `${(bounds.top - origin.top) / zoom - bleed}px`;
    canvas.style.width = `${width + bleed * 2}px`;
    canvas.style.height = `${height + bleed * 2}px`;
    const scale = Math.min(4, Math.max(1, (view.devicePixelRatio || 1) * zoom));
    const pixelWidth = Math.ceil((width + bleed * 2) * scale);
    const pixelHeight = Math.ceil((height + bleed * 2) * scale);
    if (canvas.width !== pixelWidth) canvas.width = pixelWidth;
    if (canvas.height !== pixelHeight) canvas.height = pixelHeight;
    options.paint(canvas, glyphs, {
      width: boxWidth,
      height: boxHeight,
      scale,
      originX: insets.left + bleed,
      originY: insets.top + bleed,
    });
  };
  const schedule = () => {
    if (!frame) frame = view.requestAnimationFrame(paint);
  };
  const resize = typeof view.ResizeObserver === "function" ? new view.ResizeObserver(schedule) : null;
  resize?.observe(source);
  if (options.frame && options.frame !== source) resize?.observe(options.frame);
  const mutation = typeof view.MutationObserver === "function" ? new view.MutationObserver(schedule) : null;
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
    host.style.isolation = previousIsolation;
  };
}
