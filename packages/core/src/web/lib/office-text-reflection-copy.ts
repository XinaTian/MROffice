/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { officeGradientAngleForBox, officeGradientDrawnStops, type OfficeShapeGradient } from "./office-shape-paint";
import { OFFICE_TEXT_PAINT_INK } from "./office-text-paint";
import {
  OFFICE_TEXT_LINE_GRADIENT,
  officeTextGradientLines,
  officeTextLineGradientOf,
  type OfficeTextGradientLine,
} from "./office-text-outline/office-text-line-gradient";
import { OFFICE_TEXT_REFLECTION, officeTextReflectionOf, type OfficeTextReflection } from "./office-text-reflection";
import { attachOfficeTextCopy, type TextCopyBox } from "./office-text-shadow-copy";
import { collectTextWarpGlyphs, type TextWarpGlyph } from "./office-text-warp-render";

export const TEXT_REFLECTION_COPY_ATTRIBUTE = "data-office-text-reflection-copy";
/** Set on the element the canvas stands in: the words' own box reflection gives way to it. */
const REFLECTED_HOST = "data-office-text-reflections";
const STYLE_ID = "mrnote-office-text-reflection-copy";

/** What each glyph says beside where it stands: its reflection, and the fill a clipped gradient draws it with. */
export interface ReflectedGlyphNote {
  readonly reflection: OfficeTextReflection;
  readonly gradient: OfficeShapeGradient | null;
  readonly ink: string;
}
export type ReflectedGlyph = TextWarpGlyph & ReflectedGlyphNote;

/** The words of `source` that state a reflection; a list's marker states none. */
export function reflectedGlyphs(source: HTMLElement): ReflectedGlyph[] {
  return collectTextWarpGlyphs<ReflectedGlyphNote>(source, (style, parent) => {
    const reflection = officeTextReflectionOf(style.getPropertyValue(OFFICE_TEXT_REFLECTION));
    if (!reflection || parent.closest("[data-testid='presentation-paragraph-marker']")) return null;
    return {
      reflection,
      gradient: officeTextLineGradientOf(style.getPropertyValue(OFFICE_TEXT_LINE_GRADIENT)),
      ink: style.getPropertyValue(OFFICE_TEXT_PAINT_INK).trim(),
    };
  });
}

export interface ReflectedLine {
  readonly glyphs: readonly ReflectedGlyph[];
  readonly reflection: OfficeTextReflection;
  /** Where the line is turned over, CSS px down the text box. */
  readonly baseline: number;
  /** How far the reflection shows, CSS px from there. */
  readonly reach: number;
  readonly gradientBox: OfficeTextGradientLine | null;
}

/** The lines `glyphs` stand on, each turned over about its largest words' baseline: raised ones stand on their line. */
export function reflectedLines(glyphs: readonly ReflectedGlyph[]): ReflectedLine[] {
  const lines = new Map<string, ReflectedGlyph[]>();
  for (const glyph of glyphs) {
    // Words of one line with two reflections fade each by its own.
    const key = `${glyph.line}|${JSON.stringify(glyph.reflection)}`;
    const line = lines.get(key);
    if (line) line.push(glyph);
    else lines.set(key, [glyph]);
  }
  return [...lines.values()].map((line) => {
    const largest = line.reduce((a, b) => (b.fontSize > a.fontSize ? b : a));
    const { reflection } = largest;
    const gradientBox = line.some((glyph) => glyph.gradient)
      ? officeTextGradientLines(line.map((glyph) => ({
          left: glyph.x, right: glyph.x + glyph.advance, baseline: largest.baseline, size: glyph.fontSize,
          ascentShare: glyph.ascent / (glyph.ascent + glyph.descent), ink: glyph.text.trim() !== "",
        })))[0] ?? null
      : null;
    return {
      glyphs: line, reflection, baseline: largest.baseline, gradientBox,
      reach: reflection.distance + reflection.scale * (reflection.size / 100) * Math.max(...line.map((glyph) => glyph.ascent)),
    };
  });
}

/** How far past the text box these reflections reach, CSS px. */
export function officeTextReflectionBleed(glyphs: readonly ReflectedGlyph[], width: number, height: number): number {
  let reach = 0;
  for (const line of reflectedLines(glyphs)) {
    const blur = line.reflection.blur * 2;
    reach = Math.max(reach, line.baseline + line.reach + blur - height);
    for (const glyph of line.glyphs) reach = Math.max(reach, -glyph.x + blur, glyph.x + glyph.advance + blur - width);
  }
  return Math.ceil(Math.max(0, reach));
}

function ramp(context: CanvasRenderingContext2D, gradient: OfficeShapeGradient, box: OfficeTextGradientLine): CanvasGradient {
  const cx = box.left + box.width / 2, cy = box.top + box.height / 2;
  let drawn: CanvasGradient;
  if (gradient.path) drawn = context.createRadialGradient(cx, cy, 0, cx, cy, Math.hypot(box.width, box.height) / 2);
  else {
    const angle = (officeGradientAngleForBox(gradient, box.width, box.height) * Math.PI) / 180;
    const dx = Math.sin(angle), dy = -Math.cos(angle);
    const half = (Math.abs(box.width * dx) + Math.abs(box.height * dy)) / 2;
    drawn = context.createLinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half);
  }
  for (const stop of officeGradientDrawnStops(gradient.stops)) drawn.addColorStop(Math.min(1, Math.max(0, stop.position)), stop.color);
  return drawn;
}

/** Paint every line's reflection: the words turned over about the baseline, faded, then blurred. */
export function paintOfficeTextReflections(canvas: HTMLCanvasElement, glyphs: readonly ReflectedGlyph[], box: TextCopyBox): boolean {
  const context = canvas.getContext("2d");
  const layer = canvas.ownerDocument.createElement("canvas");
  layer.width = canvas.width;
  layer.height = canvas.height;
  const words = layer.getContext("2d");
  if (!context || !words) return false;
  context.setTransform(1, 0, 0, 1, 0, 0);
  context.clearRect(0, 0, canvas.width, canvas.height);
  const s = box.scale;
  for (const line of reflectedLines(glyphs)) {
    const { reflection, baseline } = line;
    const axis = baseline + reflection.distance;
    words.globalCompositeOperation = "source-over";
    words.setTransform(1, 0, 0, 1, 0, 0);
    words.clearRect(0, 0, layer.width, layer.height);
    // y' = axis + scale (baseline - y): the words' own space, so their gradient turns over with them.
    words.setTransform(s, 0, 0, -reflection.scale * s, box.originX * s, (box.originY + axis + reflection.scale * baseline) * s);
    for (const glyph of line.glyphs) {
      if (!glyph.text.trim()) continue;
      words.font = glyph.font;
      const fill = () => {
        words.fillStyle = glyph.gradient && line.gradientBox ? ramp(words, glyph.gradient, line.gradientBox) : glyph.ink || glyph.fill;
        words.fillText(glyph.text, glyph.x, glyph.baseline);
      };
      const stroke = () => {
        if (!glyph.stroke || !(glyph.strokeWidth > 0)) return;
        words.lineWidth = glyph.strokeWidth;
        words.lineJoin = "round";
        words.strokeStyle = glyph.stroke;
        words.strokeText(glyph.text, glyph.x, glyph.baseline);
      };
      if (!glyph.strokeOver) stroke();
      fill();
      if (glyph.strokeOver) stroke();
    }
    words.setTransform(1, 0, 0, 1, 0, 0);
    const from = (box.originY + axis) * s;
    const to = (box.originY + baseline + line.reach) * s;
    // A descender's reflection is over the baseline, behind its own words: PowerPoint shows none of it.
    words.clearRect(0, 0, layer.width, Math.max(0, from));
    words.clearRect(0, to, layer.width, Math.max(0, layer.height - to));
    const fade = words.createLinearGradient(0, from, 0, to > from ? to : from + 1);
    fade.addColorStop(0, `rgba(0,0,0,${reflection.opacity})`);
    fade.addColorStop(1, `rgba(0,0,0,${reflection.endOpacity})`);
    words.globalCompositeOperation = "destination-in";
    words.fillStyle = fade;
    words.fillRect(0, 0, layer.width, layer.height);
    context.save();
    // Office states the reach of its blur, CSS its deviation.
    if (reflection.blur > 0) context.filter = `blur(${(reflection.blur / 2) * s}px)`;
    context.drawImage(layer, 0, 0);
    context.restore();
  }
  return true;
}

function installStylesheet(document: Document): void {
  if (document.getElementById(STYLE_ID)) return;
  const style = document.createElement("style");
  style.id = STYLE_ID;
  style.textContent = `[${REFLECTED_HOST}] *{-webkit-box-reflect:unset!important}`;
  document.head.append(style);
}

export interface TextReflectionCopyOptions {
  readonly source: HTMLElement;
  readonly host: HTMLElement;
  readonly frame?: HTMLElement;
  readonly insetsFromPadding?: boolean;
}

/** Keep a canvas behind `source`'s words painted with their reflections. Returns the disposer. */
export function attachOfficeTextReflectionCopy(options: TextReflectionCopyOptions): () => void {
  const { host } = options;
  installStylesheet(host.ownerDocument);
  host.setAttribute(REFLECTED_HOST, "");
  const detach = attachOfficeTextCopy<ReflectedGlyph>({
    ...options,
    attribute: TEXT_REFLECTION_COPY_ATTRIBUTE,
    collect: reflectedGlyphs,
    bleed: officeTextReflectionBleed,
    paint: (canvas, glyphs, box) => {
      paintOfficeTextReflections(canvas, glyphs, box);
    },
  });
  return () => {
    detach();
    host.removeAttribute(REFLECTED_HOST);
  };
}
