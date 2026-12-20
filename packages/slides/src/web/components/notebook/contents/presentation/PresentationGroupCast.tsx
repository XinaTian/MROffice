/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A group's own shadow and glow (`lib/presentation/group-casts`), laid under
 * its lowest member: each member's outline drawn once in the cast's colour,
 * and the whole of them blurred, moved and leant as one, as a shape's
 * Perspective shadow is (`officeShadowSilhouette`).
 *
 * Outlines only. A shape is its drawing without its words; a picture is
 * masked by itself; a table, a video or an embedded object is its frame, a
 * chart too where its area is filled. Nothing of a member is mounted a second
 * time, no word is there to be found, selected or printed twice, and what the
 * drawings mark themselves with (`data-*`, roles) is taken off: to the
 * editor's hit test, its marquee and a screen reader the layer is not there.
 */
import { memo, useLayoutEffect, useRef, type CSSProperties, type ReactElement, type ReactNode } from "react";

import type { PresentationBlock, PresentationShapeBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { officeShapeEffectsPaint, officeShapeGlowFilters } from "@mrnote/core/web/lib/office-shape-effects-paint.ts";
import { officeShadowSilhouette, POWERPOINT_SHADOW_BLUR_DEVIATION } from "@mrnote/core/web/lib/office-shadow-effects.ts";
import { pictureObjectDisplaySrc } from "@mrnote/core/web/lib/page-picture-objects.ts";
import type { BlockPlayState } from "../../../../lib/presentation/block-play";
import { presentationBlockIsSettled, presentationGroupCasts, type PresentationGroupCast as GroupCast } from "../../../../lib/presentation/group-casts";
import { blockGeometryStyle } from "../../../../lib/presentation/selection-geometry";
import { PresentationShapeGraphic, presentationNativeOutlineKeptByPackage } from "./PresentationShapeGraphic";

/** Where a gesture holds a member now, over its stored place. */
export interface PresentationMemberPlace {
  readonly geometry?: { left: number; top: number; width: number; height: number };
  readonly rotation?: number;
  readonly flip?: { flipH: boolean; flipV: boolean };
}

/** Members past this many are not redrawn at every step of a gesture: the cast waits for its end. */
const MOST_MOVED = 60;

/** A shape as its outline is cast: its own paint, effects and solid off it, under a name of its own. */
const outlines = new WeakMap<PresentationBlock, PresentationShapeBlock>();
function outlineOf(block: PresentationBlock): PresentationShapeBlock {
  let held = outlines.get(block);
  if (!held) {
    held = {
      ...(block as PresentationShapeBlock), id: `cast-${block.id}`, text: "",
      shapeEffects: undefined, effect: undefined, shadow: undefined, shapeShadow: undefined, shape3d: undefined, outlineCompound: undefined,
    } as PresentationShapeBlock;
    outlines.set(block, held);
  }
  return held;
}

const fills = (value: unknown) => typeof value === "string" && value !== "none" && value !== "transparent";

/** What a member casts, in `color`; null for one that casts nothing of its own (words with no box). */
function memberOutline(block: PresentationBlock, color: string): ReactNode {
  const record = block as unknown as Record<string, unknown>;
  if (block.type === "shape") {
    const hollow = (record.fill === "none" && !record.fillGradient && !record.fillTo && !record.fillImage && !record.fillPattern) || Number(record.fillTransparency) >= 100;
    
    const lineless = record.stroke === "none" || (!record.stroke && presentationNativeOutlineKeptByPackage(block as PresentationShapeBlock));
    if (hollow && lineless) return null;
    return (
      <PresentationShapeGraphic
        block={outlineOf(block)}
        {...(hollow ? { suppressFill: true } : { fillOverride: color })}
        {...(lineless ? { suppressOutline: true } : { strokeOverride: color })}
        reflectionOutside
      />
    );
  }
  const frame: CSSProperties = { position: "absolute", inset: 0, background: color };
  if (block.type === "image") {
    const src = typeof record.src === "string" ? pictureObjectDisplaySrc(record.src) : "";
    const cropped = Boolean(record.cropRect);
    if (!src || cropped) return <span style={frame} />;
    const mask = { maskImage: `url("${src.replace(/["\\\n]/g, "")}")`, maskSize: "100% 100%", maskRepeat: "no-repeat" };
    return <span style={{ ...frame, ...mask, WebkitMaskImage: mask.maskImage, WebkitMaskSize: mask.maskSize, WebkitMaskRepeat: mask.maskRepeat }} />;
  }
  if (block.type === "text") return fills(record.fill) || record.fillGradient ? <span style={frame} /> : null;
  if (block.type === "chart") {
    const area = (record.chartV2 as { format?: { chartAreaStyle?: { fill?: unknown } } } | undefined)?.format?.chartAreaStyle?.fill;
    return fills(area) ? <span style={frame} /> : null;
  }
  return block.type === "table" || block.type === "embed" ? <span style={frame} /> : null;
}

/** How much of its outline a member casts: as much of it as is seen, a fading gradient's its stops' mean. */
function memberOpacity(block: PresentationBlock): number {
  const record = block as unknown as { opacity?: unknown; fillTransparency?: unknown; fillGradient?: { stops?: readonly { alpha?: unknown }[] } };
  const share = (value: unknown) => (typeof value === "number" && Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : 1);
  const stops = record.fillGradient?.stops;
  const fill = stops?.length
    ? stops.reduce((sum, stop) => sum + share(stop.alpha), 0) / stops.length
    : typeof record.fillTransparency === "number" && record.fillTransparency < 100 ? 1 - share(record.fillTransparency / 100) : 1;
  return Math.round(share(record.opacity) * fill * 1000) / 1000;
}

const percent = (origin: string, at: number) => Number.parseFloat(origin.split(" ")[at] ?? "50") / 100;
const solid = (color: string) => {
  const [, red, green, blue, alpha] = /rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+))?/.exec(color) ?? [];
  return red === undefined ? { hex: "#000000", alpha: 1 } : { hex: `#${[red, green, blue].map((part) => Number(part).toString(16).padStart(2, "0")).join("")}`, alpha: alpha === undefined ? 1 : Number(alpha) };
};

type GroupCastProps = {
  cast: GroupCast;
  bounds: { width: number; height: number };
  /** A gesture's places, while there is one. */
  placeOf?: (block: PresentationBlock) => PresentationMemberPlace | undefined;
};

const PresentationGroupCast = memo(function PresentationGroupCast({
  cast,
  bounds,
  placeOf,
}: GroupCastProps): ReactElement | null {
  const ref = useRef<HTMLDivElement | null>(null);
  useLayoutEffect(() => {
    for (const element of ref.current?.querySelectorAll("*") ?? []) {
      for (const { name } of [...element.attributes]) {
        if (name.startsWith("data-") || name.startsWith("aria-") || name === "role") element.removeAttribute(name);
      }
    }
  });
  const places = placeOf ? cast.members.map(placeOf) : [];
  if (cast.members.length > MOST_MOVED && places.some(Boolean)) return null;
  const frames = cast.members.map((block, index) => {
    const place = places[index];
    const record = block as unknown as Record<string, number | undefined>;
    const at = place?.geometry ?? { left: record.left ?? 0, top: record.top ?? 0, width: record.width ?? 0, height: record.height ?? 0 };
    return { at, style: blockGeometryStyle(block, bounds, place?.geometry, place?.rotation, place?.flip) };
  });
  // The group's own box: what its shadow is scaled and leant about.
  const left = Math.min(...frames.map(({ at }) => at.left));
  const top = Math.min(...frames.map(({ at }) => at.top));
  const width = Math.max(...frames.map(({ at }) => at.left + at.width)) - left;
  const height = Math.max(...frames.map(({ at }) => at.top + at.height)) - top;
  const originOf = (origin: string) =>
    `${((left + percent(origin, 0) * width) / bounds.width) * 100}% ${((top + percent(origin, 1) * height) / bounds.height) * 100}%`;
  const paint = officeShapeEffectsPaint(cast.effects, { width: Math.max(1, width / 9525), height: Math.max(1, height / 9525) }, { shadowBlurDeviation: POWERPOINT_SHADOW_BLUR_DEVIATION });
  const shadow = officeShadowSilhouette(cast.effects.shadow, { blurDeviation: POWERPOINT_SHADOW_BLUR_DEVIATION });
  const glow = cast.effects.glow as { color?: unknown } | undefined;
  const layer = (key: string, color: string, style: CSSProperties) => (
    <div key={key} style={{ position: "absolute", inset: 0, ...style }}>
      {cast.members.map((block, index) => {
        const drawn = memberOutline(block, color);
        const opacity = memberOpacity(block);
        return drawn ? <div key={block.id} style={opacity < 1 ? { ...frames[index]!.style, opacity } : frames[index]!.style}>{drawn}</div> : null;
      })}
    </div>
  );
  const thrown = shadow ? solid(shadow.color) : null;
  return (
    <div ref={ref} aria-hidden="true" data-testid="presentation-group-cast" style={{ position: "absolute", inset: 0, zIndex: 0, pointerEvents: "none", userSelect: "none", contain: "layout style" }}>
      {shadow && thrown
        ? layer("shadow", thrown.hex, {
            opacity: thrown.alpha,
            transform: shadow.transform,
            transformOrigin: originOf(shadow.transformOrigin),
            // The glow casts the shadow with the members.
            filter: [paint ? officeShapeGlowFilters(paint, thrown.hex) : "", shadow.filter].filter(Boolean).join(" ") || undefined,
          })
        : null}
      {paint?.glow && typeof glow?.color === "string" ? layer("glow", glow.color, { filter: officeShapeGlowFilters(paint, glow.color) }) : null}
    </div>
  );
}, sameCast);

/** The same members, where they were: a slide is drawn again at every click of a show and every key of a word. */
function sameCast(before: GroupCastProps, after: GroupCastProps): boolean {
  return (
    before.cast.group === after.cast.group &&
    before.cast.effects === after.cast.effects &&
    before.placeOf === after.placeOf &&
    before.bounds.width === after.bounds.width &&
    before.bounds.height === after.bounds.height &&
    before.cast.members.length === after.cast.members.length &&
    before.cast.members.every((block, index) => block === after.cast.members[index])
  );
}

/**
 * A slide's blocks as `draw` draws them, each group's own shadow and glow laid
 * under its lowest member. A slide whose groups state none is `draw`'s alone,
 * node for node. In a show (`play`) a cast waits until every member stands.
 */
export function drawnWithGroupCasts<T extends { readonly block: PresentationBlock }>(
  entries: readonly T[],
  bounds: { width: number; height: number },
  play: ReadonlyMap<string, BlockPlayState> | null,
  draw: (entry: T, index: number) => ReactNode,
  options: { readonly drawn?: (block: PresentationBlock) => boolean; readonly placeOf?: GroupCastProps["placeOf"] } = {},
): ReactNode[] {
  const casts = presentationGroupCasts(entries.map(({ block }) => block), options.drawn);
  if (!casts.size) return entries.map(draw);
  return entries.flatMap((entry, index) => {
    const own = draw(entry, index);
    const laid = casts.get(entry.block.id)?.filter((cast) => !play || cast.members.every((block) => presentationBlockIsSettled(play.get(block.id))));
    return laid?.length
      ? [...laid.map((cast) => <PresentationGroupCast key={`group-cast:${cast.group}`} cast={cast} bounds={bounds} placeOf={options.placeOf} />), own]
      : [own];
  });
}
