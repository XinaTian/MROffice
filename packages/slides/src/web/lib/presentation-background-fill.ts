/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { officeGroupPictureFillRect, officeLinearGradientSlice } from "@mrnote/core/web/lib/office-shape-group-fill.ts";
import { officePictureNaturalSize } from "@mrnote/core/web/lib/office-picture-fill-options.ts";
import { officePathGradientFocus, type OfficeShapeGradient } from "@mrnote/core/web/lib/office-shape-paint.ts";
import { normalizeBgGradient, normalizeBgPatternFill, type BgGradient } from "@mrnote/core/web/lib/presentation-slide-bg.ts";

type Fields = Readonly<Record<string, unknown>>;
type Box = readonly [left: number, top: number, width: number, height: number];

/** What the backgrounds of a slide's three parts are read from. */
export interface PresentationGround {
  readonly slide: object;
  readonly masters?: readonly object[];
}

const BACKGROUND_FIELDS = ["backgroundGradient", "backgroundImage", "backgroundPattern", "backgroundColor"] as const;

const fieldsOf = (value: unknown): Fields | null =>
  value && typeof value === "object" && !Array.isArray(value) && BACKGROUND_FIELDS.some((key) => (value as Fields)[key] != null)
    ? (value as Fields)
    : null;

const finite = (value: unknown): number | null => (typeof value === "number" && Number.isFinite(value) ? value : null);

/** The background `part` of this slide shows, as the page holds it: the part's own, else the next one's behind it; null where none does. */
function backgroundSeenFrom(part: unknown, { slide, masters }: PresentationGround): Fields | null {
  const own = slide as Fields;
  const master = (masters as readonly Fields[] | undefined)?.find((candidate) => candidate.id === own.masterId);
  const layout = (master?.layouts as readonly Fields[] | undefined)?.find((candidate) => candidate.id === own.layoutId);
  const behind = [
    fieldsOf(own),
    fieldsOf(layout?.slideBackground) ?? fieldsOf(layout?.background) ?? fieldsOf(layout?.masterBackground),
    fieldsOf(master?.background),
  ];
  return behind.slice(part === "master" ? 2 : part === "layout" ? 1 : 0).find((fields) => fields !== null) ?? null;
}

/**
 * The part of a slide's round gradient a box shows, as the box's own: the
 * colours run from the same point to the same distance, stated in the box's
 * shares. Under a turned box the point is turned back with it; the rings about
 * it are round, so nothing else turns. Null for a gradient that is not round.
 */
function roundGradientWindow(gradient: BgGradient, frame: Box, box: Box, rotation: number): OfficeShapeGradient | null {
  if (gradient.path?.kind !== "circle") return null;
  const focus = officePathGradientFocus(gradient.path.fillToRect);
  const [x, y] = [focus.x * frame[2], focus.y * frame[3]];
  // To the slide's farthest corner, as its own background is drawn (`bgGradientCss`).
  const reach = [Math.max(Math.abs(x), Math.abs(frame[2] - x)), Math.max(Math.abs(y), Math.abs(frame[3] - y))];
  const centre = [box[0] + box[2] / 2, box[1] + box[3] / 2];
  const back = (-rotation * Math.PI) / 180;
  const [dx, dy] = [x - centre[0], y - centre[1]];
  const at = [centre[0] + dx * Math.cos(back) - dy * Math.sin(back), centre[1] + dx * Math.sin(back) + dy * Math.cos(back)];
  const share = (value: number) => Math.round(value * 100_000);
  const [l, t] = [share((at[0] - box[0]) / box[2]), share((at[1] - box[1]) / box[3])];
  return {
    angle: gradient.angle,
    stops: gradient.stops ?? [{ color: gradient.from, position: 0 }, { color: gradient.to, position: 1 }],
    path: { kind: "circle", fillToRect: { l, t, r: 100_000 - l, b: 100_000 - t } },
    tileRect: {
      l: share((at[0] - reach[0] - box[0]) / box[2]),
      t: share((at[1] - reach[1] - box[1]) / box[3]),
      r: share((box[0] + box[2] - at[0] - reach[0]) / box[2]),
      b: share((box[1] + box[3] - at[1] - reach[1]) / box[3]),
    },
  } as OfficeShapeGradient;
}

/**
 * The fill keys a shape marked as wearing the background draws, or null when
 * it wears none now (a fill of its own since, a background the page does not
 * hold, one that has no window -- a rectangular path gradient): the block's
 * own `fill` colour stands for it then.
 */
export function presentationBlockBackgroundPaint(
  block: Fields,
  ground: PresentationGround,
): Record<string, unknown> | null {
  const worn = block.groupFill as Fields | null | undefined;
  if (block.fillFromGroup !== true || block.groupFillDepth !== 0 || !worn || typeof worn !== "object") return null;
  if (block.fill !== worn.color || block.fillImage != null || block.fillGradient != null || block.fillPattern != null) return null;
  const fields = backgroundSeenFrom(worn.background, ground);
  if (!fields) return null;
  const slide = ground.slide as Fields;
  const frame: Box = [0, 0, finite(slide.widthEmu) ?? 12_192_000, finite(slide.heightEmu) ?? 6_858_000];
  const own = [block.left, block.top, block.width, block.height].map(finite);
  if (own.some((value) => value === null) || !(own[2]! > 0) || !(own[3]! > 0)) return null;
  const box = own as unknown as Box;
  const rotation = finite(block.rotation) ?? 0;

  const gradient = normalizeBgGradient(fields.backgroundGradient);
  if (gradient) {
    if (gradient.path) {
      const round = roundGradientWindow(gradient, frame, box, rotation);
      return round ? { fillGradient: round } : null;
    }
    const stops = gradient.stops ?? [{ color: gradient.from, position: 0 }, { color: gradient.to, position: 1 }];
    const sliced = officeLinearGradientSlice(
      { angle: gradient.angle, stops } as OfficeShapeGradient, frame, box, rotation,
    );
    return sliced ? { fillGradient: sliced } : null;
  }
  const picture = fields.backgroundImage as Fields | null | undefined;
  if (picture && typeof picture.url === "string" && picture.url) {
    const veil = finite(picture.transparency);
    if (picture.fit === "tile") {
      // The slide's tiles run on under the shape: its first stands as far
      // from the shape's anchor as the slide's anchor is from it.
      const tile = (picture.tile ?? {}) as Fields;
      const algn = typeof tile.algn === "string" ? tile.algn : "tl";
      const column = ["tr", "r", "br"].includes(algn) ? 1 : ["t", "ctr", "b"].includes(algn) ? 0.5 : 0;
      const row = ["bl", "b", "br"].includes(algn) ? 1 : ["l", "ctr", "r"].includes(algn) ? 0.5 : 0;
      return {
        fillImage: {
          url: picture.url, fit: "tile", ...(veil ? { transparency: veil } : {}),
          tile: {
            ...tile,
            tx: Math.round((finite(tile.tx) ?? 0) + column * (frame[2] - box[2]) - box[0]),
            ty: Math.round((finite(tile.ty) ?? 0) + row * (frame[3] - box[3]) - box[1]),
          },
          ...(rotation % 360 ? { rotWithShape: false } : {}),
        },
      };
    }
    const rect = picture.fillRect as Parameters<typeof officeGroupPictureFillRect>[0];
    const natural = rotation % 360 ? officePictureNaturalSize(picture.url) : null;
    if (natural) {
      // A stretched picture turns with its shape, a tiled one need not: one
      // tile as large as the picture over the slide, kept upright.
      const [l, t, r, b] = (["l", "t", "r", "b"] as const).map((side) => (rect?.[side] ?? 0) / 100_000);
      return {
        fillImage: {
          url: picture.url, fit: "tile", rotWithShape: false, ...(veil ? { transparency: veil } : {}),
          tile: {
            sx: Math.round(((1 - l - r) * frame[2] * 100_000) / (natural.width * 9525)),
            sy: Math.round(((1 - t - b) * frame[3] * 100_000) / (natural.height * 9525)),
            tx: Math.round(l * frame[2] - box[0]),
            ty: Math.round(t * frame[3] - box[1]),
            algn: "tl",
          },
        },
      };
    }
    const insets = officeGroupPictureFillRect(rect, frame, box);
    return insets
      ? { fillImage: { url: picture.url, fit: "stretch", ...(Object.keys(insets).length ? { fillRect: insets } : {}), ...(veil ? { transparency: veil } : {}) } }
      : null;
  }
  const pattern = normalizeBgPatternFill(fields.backgroundPattern);
  if (pattern) return { fillPattern: { ...pattern } };
  return typeof fields.backgroundColor === "string" ? { fill: fields.backgroundColor } : null;
}
