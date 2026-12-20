/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { CSSProperties } from "react";

import { resolveOfficeStopColor } from "./office-shape-paint";
import { POWERPOINT_SHADOW_BLUR_DEVIATION } from "./office-shadow-effects";
import { officeShapeEffectsPaint, type OfficeShapeEffectPrimitive, type OfficeShapeEffectsPaint } from "./office-shape-effects-paint";
import { OFFICE_TEXT_OUTLINE_RINGS } from "./office-text-outline/office-text-outline-css";
import { normalizeOfficeTextPaint, type OfficeTextPaint, type OfficeTextShadow } from "./office-text-paint";
import { powerPointTextShadowScale } from "./presentation/powerpoint-text-shadow-scale";

/** The rims `officeTextPaintCss` stands in for a bevel with. */
const RIM = /(?:^|, )(?:-0\.6px -0\.6px 0 #ffffff80|0\.6px 0\.6px 0 #00000050)/g;
const CLIPPED_RIM = /drop-shadow\((?:-0\.6px -0\.6px 0 #ffffff80|0\.6px 0\.6px 0 #00000050)\) ?/g;
const OUTLINE_RINGS = `var(${OFFICE_TEXT_OUTLINE_RINGS})`;
/** Words whose size the caller does not know: a title's. */
const DEFAULT_SIZE_PT = 44;
const NO_EFFECTS: Omit<OfficeShapeEffectsPaint, "primitives"> = { cssFilters: [], silhouette: null, reflect: "", transform: "" };
type Shape3d = NonNullable<NonNullable<OfficeTextPaint["stated"]>["shape3d"]>;
/** Large enough for no bevel to be held to a share of the words' own box. */
const ANY_SIZE = { width: 1e5, height: 1e5 } as const;

export interface OfficeTextBevel {
  readonly id: string;
  readonly paint: OfficeShapeEffectsPaint;
}















function innerShadowPrimitives(shadow: OfficeTextShadow, sizePt: number, words: string): OfficeShapeEffectPrimitive[] {
  const round = (value: number) => Math.round(value * 1000) / 1000 + 0;
  const reach = 0.62 * powerPointTextShadowScale(sizePt);
  const deviation = shadow.blur * Math.min(sizePt / 345, POWERPOINT_SHADOW_BLUR_DEVIATION);
  return [
    { tag: "feComponentTransfer", attrs: { in: "SourceAlpha", result: "textInnerOutside" }, children: [{ tag: "feFuncA", attrs: { type: "table", tableValues: "1 0" } }] },
    { tag: "feOffset", attrs: { in: "textInnerOutside", dx: round(-shadow.offsetX * reach), dy: round(-shadow.offsetY * reach), result: "textInnerFallen" } },
    { tag: "feGaussianBlur", attrs: { in: "textInnerFallen", stdDeviation: round(deviation), result: "textInnerSpread" } },
    { tag: "feFlood", attrs: { "flood-color": shadow.color, "flood-opacity": shadow.opacity, result: "textInnerInk" } },
    { tag: "feComposite", attrs: { in: "textInnerInk", in2: "textInnerSpread", operator: "in", result: "textInnerShade" } },
    { tag: "feComposite", attrs: { in: "textInnerShade", in2: "SourceAlpha", operator: "in", result: "textInner" } },
    { tag: "feMerge", attrs: { result: "textInnerShadowed" }, children: [{ tag: "feMergeNode", attrs: { in: words } }, { tag: "feMergeNode", attrs: { in: "textInner" } }] },
  ];
}









function contourPrimitives(contour: { width: number; color: string }, words: string): OfficeShapeEffectPrimitive[] {
  const reach = contour.width / 2 / 9525;
  const sharp = reach >= 0.9;
  // At `reach` from an edge, blurred by as much, a letter covers 0.1587; a pixel either way is 0.242 / reach of it.
  const ramp = 0.242 / Math.max(reach, 0.9);
  const cover = Array.from({ length: 65 }, (_, index) => {
    const blurred = index / 64;
    const drawn = sharp ? (blurred - 0.1587) / ramp + 0.5 : 2 * blurred;
    return Math.round(Math.min(1, Math.max(0, drawn)) * 1000) / 1000;
  });
  // Under a pixel: twice the blurred cover is 0.798 deviations wide past the edge.
  const deviation = Math.round((sharp ? reach : reach / 0.798) * 1000) / 1000;
  return [
    { tag: "feGaussianBlur", attrs: { in: "SourceAlpha", stdDeviation: deviation, result: "textContourSpread" } },
    { tag: "feComponentTransfer", attrs: { in: "textContourSpread", result: "textContourCover" }, children: [{ tag: "feFuncA", attrs: { type: "table", tableValues: cover.join(" ") } }] },
    { tag: "feFlood", attrs: { "flood-color": contour.color, result: "textContourInk" } },
    { tag: "feComposite", attrs: { in: "textContourInk", in2: "textContourCover", operator: "in", result: "textContour" } },
    { tag: "feMerge", attrs: { result: "textContoured" }, children: [{ tag: "feMergeNode", attrs: { in: "textContour" } }, { tag: "feMergeNode", attrs: { in: words } }] },
  ];
}

/** The filters made, by what they draw and by their names; the one used longest ago goes first. */
const known = new Map<string, OfficeTextBevel>();
const named = new Map<string, OfficeTextBevel>();
const KEPT = 2_000;

function kept(from: Map<string, OfficeTextBevel>, key: string): OfficeTextBevel | undefined {
  const found = from.get(key);
  if (found) {
    from.delete(key);
    from.set(key, found);
  }
  return found;
}

/**
 * The filter of a paint's own surface: its bevel where the file states one of
 * some width, its inner shadow on words `sizePt` large. Null for neither.
 */
export function officeTextBevel(value: unknown, sizePt = DEFAULT_SIZE_PT): OfficeTextBevel | null {
  let paint: OfficeTextPaint | undefined;
  try {
    paint = normalizeOfficeTextPaint(value);
  } catch {
    return null;
  }
  if (!paint) return null;
  const inner = paint.innerShadow && paint.innerShadow.opacity > 0 ? paint.innerShadow : null;
  const shape = paint.stated?.shape3d;
  const bevelled = shape?.bevelTop ? bevelOf(paint, shape, shape.bevelTop) : null;
  if (!bevelled && !inner) return null;
  // Half a point of size moves a shadow by less than a hundredth of it.
  const size = inner ? Math.round(sizePt * 2) / 2 : null;
  const key = JSON.stringify([bevelled, inner, size]);
  const found = kept(known, key);
  if (found) return found;
  const lit = bevelled ? litPrimitives(bevelled) : [];
  const words = lit.length ? String(lit.at(-1)!.attrs.result) : "SourceGraphic";
  const shaded = inner ? innerShadowPrimitives(inner, size!, words) : [];
  const primitives = [...lit, ...shaded, ...(bevelled?.contour && lit.length ? contourPrimitives(bevelled.contour, shaded.length ? "textInnerShadowed" : words) : [])];
  if (!primitives.length) return null;
  let hash = 5381;
  for (let at = 0; at < key.length; at += 1) hash = ((hash * 33) ^ key.charCodeAt(at)) >>> 0;
  const made: OfficeTextBevel = { id: `office-text-bevel-${hash.toString(36)}`, paint: { ...NO_EFFECTS, primitives } };
  for (const [map, name] of [[known, key], [named, made.id]] as const) {
    map.set(name, made);
    if (map.size > KEPT) map.delete(map.keys().next().value!);
  }
  return made;
}

interface Bevelled {
  readonly effects: {
    readonly bevel: { preset: string; width: number; height: number };
    readonly format3d: { readonly material?: string; readonly lighting?: { rig: string; direction?: string; angle?: number } };
  };
  readonly contour: { width: number; color: string } | null;
  readonly gradientFill: boolean;
}

function bevelOf(paint: OfficeTextPaint, shape: Shape3d, top: NonNullable<Shape3d["bevelTop"]>): Bevelled | null {
  const rig = paint.stated?.scene3d?.lightRig;
  const contour = shape.contourWidthEmu ? { width: shape.contourWidthEmu, color: (shape.contourColor && resolveOfficeStopColor(shape.contourColor)) || "#000000" } : null;
  const effects = {
    bevel: { preset: top.preset ?? "circle", width: top.widthEmu ?? 76_200, height: top.heightEmu ?? 76_200 },
    format3d: {
      ...(shape.material ? { material: shape.material } : {}),
      
      
      ...(rig ? { lighting: { rig: rig.rig, ...(rig.revolution === undefined ? { direction: rig.direction } : { angle: rig.revolution }) } } : {}),
    },
  };
  if (!(effects.bevel.width > 0) || !(effects.bevel.height > 0)) return null;
  return { effects, contour, gradientFill: Boolean(paint.fillGradient) };
}

function litPrimitives({ effects, gradientFill }: Bevelled): OfficeShapeEffectPrimitive[] {
  return [...(officeShapeEffectsPaint(effects, ANY_SIZE, { gradientFill, letters: true })?.primitives ?? [])];
}

/** A box's own filter: the light's name and the box's, whose words say how far it reaches. */
export function officeTextBevelFilterId(bevel: OfficeTextBevel, box: unknown): string {
  return `${bevel.id}-${String(box ?? "").replace(/[^\w-]/g, "_")}`;
}

/** The filter a box's CSS names (`officeTextBevelledCss`), by the name it has there; null where it names none. */
export function officeTextBevelNamed(css: { readonly filter?: unknown } | null | undefined): (OfficeTextBevel & { readonly filterId: string }) | null {
  const name = typeof css?.filter === "string" ? /url\(#((office-text-bevel-[0-9a-z]+)-[\w-]*)\)/.exec(css.filter) : null;
  const bevel = name ? kept(named, name[2]!) : undefined;
  return bevel ? { ...bevel, filterId: name![1]! } : null;
}

/**
 * A paint's CSS (`officeTextPaintCss`) with its bevel lit in place of the two
 * rims and its inner shadow in place of the halo, on words `sizePt` large.
 */
export function officeTextBevelledCss(css: CSSProperties, value: OfficeTextPaint, box: unknown, sizePt?: number): CSSProperties {
  const bevel = officeTextBevel(value, sizePt);
  if (!bevel) return css;
  const lit = Boolean(value.stated?.shape3d?.bevelTop);
  // The halo stands last (`officeTextPaintCss`).
  const own = typeof css.textShadow === "string" && css.textShadow !== "none" ? css.textShadow.split(", ").slice(0, value.innerShadow ? -1 : undefined).join(", ") : "";
  const surface = lit ? own.replace(RIM, "").replace(/^, /, "") : own;
  const filter = typeof css.filter === "string" ? css.filter : "";
  const rest = (lit ? filter.replace(CLIPPED_RIM, "") : filter).trim();
  
  const outlined = rest.startsWith(OUTLINE_RINGS);
  const effects = [outlined ? OUTLINE_RINGS : "", `url(#${officeTextBevelFilterId(bevel, box)})`, outlined ? rest.slice(OUTLINE_RINGS.length).trim() : rest];
  return { ...css, textShadow: surface || "none", filter: effects.filter(Boolean).join(" "), willChange: "filter" };
}
