/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { ptToPxRounded } from "@mrnote/core/web/lib/office-units.ts";
import { designPxToPoints } from "@mrnote/core/web/lib/presentation/text-units.ts";
import { officeTransformedHex } from "@mrnote/core/web/lib/office-color-transform.ts";
import { POWERPOINT_DEFAULT_BULLET_GLYPH_BY_LEVEL } from "@mrnote/core/web/lib/office-list-catalog.ts";
import { presentationTextPaintOwnsShadow } from "./presentation/text-layout-css";
import {
  officeBodyLadder,
  officeSlotGeometry,
  officeSlotOwnAttributes,
  type OfficeSlotColor,
  officeTitleLevel,
  type OfficeBodyLevel,
} from "@mrnote/core/web/lib/presentation-office-ladder-catalog.ts";
import { authoredShapeTextRectFractions } from "@mrnote/core/web/lib/presentation-shape-text-rect.ts";
import {
  layoutFrameSourceForTheme,
  officeLayoutSlots,
  normalizeLayoutId,
} from "@mrnote/core/web/lib/presentation-layouts.ts";
import {
  presentationOfficeThemeVariant,
  type PresentationOfficeColorSlot,
} from "@mrnote/core/web/lib/presentation-office-themes.ts";
import {
  clampLevel,
  paragraphsFromText,
  type ParagraphBulletFormat,
} from "@mrnote/core/web/lib/presentation-paragraphs.ts";
import type { TextRun } from "@mrnote/core/web/lib/presentation-point-runs.ts";
import type { DeckTheme } from "@mrnote/core/web/lib/presentation-theme.ts";
import type { OfficeMasterBodyLevel } from "@mrnote/core/web/lib/presentation-office-master-model.ts";
import { readSpacingFromStyle } from "@mrnote/core/web/lib/presentation-line-spacing.ts";
import {
  normalizeParagraphsWithRuns,
  paragraphsWithRunsFromTextBlock,
  withFlatRunsSplitAcrossParagraphs,
  withPersistedParagraphs,
  type SlideParagraphWithRuns,
} from "@mrnote/core/web/lib/presentation-text-buttons.ts";
import type { PresentationTextBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";

export { officeBodyLadder, type OfficeBodyLevel };

/**
 * One level as a placeholder inherits it: the layout's ladder level with the
 * master's text style (Slide Master view, `theme.officeMaster`) laid over
 * the attributes the placeholder's own list style leaves to the master.
 */
export interface InheritedBodyLevel extends OfficeBodyLevel {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly color?: string;
}

/** What a placeholder inherits: its ladder and the colours its markers resolve in. */
export interface PlaceholderListInheritance {
  readonly levels: readonly InheritedBodyLevel[];
  readonly colors: Readonly<Record<string, string>>;
}

type BlockLike = {
  id?: unknown;
  type?: unknown;
  placeholder?: unknown;
  role?: unknown;
  source?: unknown;
  groupId?: unknown;
};

/**
 * A layout placeholder the deck still owns, as the from-scratch download
 * names one (`_pptx_apply_office_layout_placeholders`): a text block with a
 * placeholder prompt and role and no imported identity.
 */
function isOwnedLayoutPlaceholder(block: BlockLike | null | undefined): boolean {
  return Boolean(block && block.type === "text" && occupiesOwnedLayoutSlot(block));
}







function occupiesOwnedLayoutSlot(block: BlockLike | null | undefined): boolean {
  if (!block) return false;
  if (typeof block.placeholder !== "string" || typeof block.role !== "string") return false;
  const origin = block.source as { slideId?: unknown } | null | undefined;
  return !(origin && typeof origin === "object" && origin.slideId);
}

/**
 * The ladder `block` inherits on `slide` under the deck `theme`, or undefined
 * when it inherits none: the deck is not on an Office theme of its own (an
 * imported deck keeps its package's layouts), the block is not one of the
 * slide's owned placeholders, or its slot is a title.
 *
 * The slot is the block's position among the slide's owned placeholders, the
 * order the download pairs them with the layout's frames.
 */
/**
 * The display copy of a title placeholder of an Office theme layout with the line spacing its layout gives a title
 * that states none (an Office theme's 90 %), as PowerPoint draws it and the download leaves it to the layout
 * (consistency recon K9: drawn at single, a centred 44 pt title stood 2.6 pt low and a two-line one's lines 0.12 em
 * too far apart). `block` itself when it inherits nothing: not an owned title placeholder of an Office theme
 * layout, or a box that states its own line spacing. Its space before is a first paragraph's, never drawn (K8).
 */
export function withPlaceholderInheritedTitleSpacing<T extends BlockLike & { style?: unknown }>(
  block: T,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): T {
  const placeholder = block.placeholder ?? block.role;
  if (placeholder !== "title" && placeholder !== "ctrTitle") return block;
  const style = (block.style && typeof block.style === "object" ? block.style : {}) as Record<string, unknown>;
  const statesLine = style.lineSpacing !== undefined || style.lineSpacingPoints !== undefined || style.lineHeight !== undefined;
  // A box's own character spacing wins, a stated 0 too (Wood Type's titles say spc="0" over nothing, K9g).
  const statesLetter = style.letterSpacing !== undefined;
  if (statesLine && statesLetter) return block;
  const located = ownedPlaceholderSlot(block, slide, theme);
  if (!located) return block;
  const target = officeLayoutSlots(located.frames, located.layoutId)?.[located.slot]?.ladder ?? {
    layoutId: located.layoutId,
    slot: located.slot,
  };
  // A title slot has no body ladder; a slot that has one is not a title's.
  if (officeBodyLadder(located.frames.themeId, located.frames.variantId, target.layoutId, target.slot)) return block;
  const level = officeTitleLevel(located.frames.themeId, located.frames.variantId, target.layoutId);
  if (!level) return block;
  const next: Record<string, unknown> = { ...style };
  // Every Office theme title in the catalog states a percentage (80-100 %).
  if (!statesLine && level.lineSpacing !== undefined && level.lineSpacing !== 1) next.lineSpacing = level.lineSpacing;
  // The title's inherited character spacing (K9g): Parcel's titles draw 2 pt apart a letter, as PowerPoint's, so
  // its caption title wraps after "CONTENT-" where PowerPoint does; the download leaves it to the master.
  if (!statesLetter && level.letterSpacingPt !== undefined && level.letterSpacingPt !== 0) next.letterSpacing = level.letterSpacingPt;
  return Object.keys(next).length === Object.keys(style).length ? block : { ...block, style: next };
}

/**
 * The character spacing, in points, an Office theme placeholder's text inherits as a whole where the box states none
 * (K9g): a title's level one (`withPlaceholderInheritedTitleSpacing`), or one every row of a body inherits alike
 * (`placeholderInheritedParagraphs`); undefined otherwise. The canvas's editing field lays its characters out at it,
 * so the caret and the selection stand on the letters the preview draws (Parcel's titles 2 pt, Savon's -1 pt).
 */
export function placeholderInheritedLetterSpacing(
  block: PresentationTextBlock,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): number | undefined {
  const style = (block.style ?? {}) as Record<string, unknown>;
  if (style.letterSpacing !== undefined) return undefined;
  const titled = withPlaceholderInheritedTitleSpacing(block, slide, theme).style as { letterSpacing?: unknown } | undefined;
  if (typeof titled?.letterSpacing === "number") return titled.letterSpacing;
  const rows = placeholderInheritedParagraphs(block, normalizeParagraphsWithRuns(block.paragraphs), undefined, slide, theme, "design-px");
  if (!rows?.length || rows === block.paragraphs) return undefined;
  const values = new Set(rows.flatMap((row) => (row.runs ?? []).map((run) => run.style?.letterSpacing)));
  if (values.size !== 1) return undefined;
  const [only] = values;
  return typeof only === "number" ? only : undefined;
}

/**
 * The size, in points, from which PowerPoint kerns an Office theme placeholder's runs, as its chain states it
 * (GAP K9m; `a:defRPr@kern`, 0: never): the layout placeholder's list style, the master's placeholder, the master's
 * title or body style -- a title its level one, a body the level of its first paragraph. Undefined where the box
 * inherits none of them (not an owned placeholder of an Office theme layout): the presentation's default text style
 * then answers (`POWERPOINT_DEFAULT_KERNING_PT`). Every Office theme states 12 pt at every level today; the value is
 * read, not assumed.
 */
export function placeholderInheritedKerningPt(
  block: PresentationTextBlock,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): number | undefined {
  const placeholder = block.placeholder ?? block.role;
  const located = ownedPlaceholderSlot(block, slide, theme);
  if (!located) return undefined;
  const target = officeLayoutSlots(located.frames, located.layoutId)?.[located.slot]?.ladder ?? {
    layoutId: located.layoutId,
    slot: located.slot,
  };
  const ladder = officeBodyLadder(located.frames.themeId, located.frames.variantId, target.layoutId, target.slot);
  if (ladder) {
    const first = normalizeParagraphsWithRuns(block.paragraphs)?.[0] as { level?: unknown } | undefined;
    const level = typeof first?.level === "number" && Number.isInteger(first.level) ? Math.max(0, Math.min(ladder.length - 1, first.level)) : 0;
    return ladder[level]?.kerningPt;
  }
  if (placeholder !== "title" && placeholder !== "ctrTitle") return undefined;
  return officeTitleLevel(located.frames.themeId, located.frames.variantId, target.layoutId)?.kerningPt;
}

/**
 * The display copy of an Office theme placeholder whose layout (or master) gives it a geometry that is not a rect,
 * with that geometry's text rectangle (GAP K9h): PowerPoint lays the placeholder's words out inside the geometry's
 * `a:rect`, its body insets measured from there -- Ion's Picture with Caption picture is a roundRect (adj 1858), its
 * words 1.37 pt in from every edge of the frame (truth theme-look-gate: Ion's caption text 1.37 pt below Wisp's, a
 * rect, at the same face, size and spacing). Evaluated by the one preset evaluator shapes use
 * (`authoredShapeTextRectFractions`) at the box's own size, and carried as `source.nativeTextRect`, the text
 * rectangle an imported box states, so every surface that pads a text box by it reads it. `block` itself when it
 * inherits a rect (or none), is not an owned placeholder, or states a text rectangle of its own: a slide's own
 * geometry wins over the layout's. Display only: the download leaves the geometry to the layout.
 */
export function withPlaceholderInheritedTextRect<T extends BlockLike & { width?: unknown; height?: unknown }>(
  block: T,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): T {
  const source = block.source && typeof block.source === "object" ? (block.source as Record<string, unknown>) : undefined;
  if (source?.nativeTextRect !== undefined) return block;
  const width = typeof block.width === "number" ? block.width : NaN;
  const height = typeof block.height === "number" ? block.height : NaN;
  if (!(width > 0) || !(height > 0)) return block;
  const located = ownedPlaceholderSlot(block, slide, theme);
  if (!located) return block;
  const target = officeLayoutSlots(located.frames, located.layoutId)?.[located.slot]?.ladder ?? {
    layoutId: located.layoutId,
    slot: located.slot,
  };
  const geometry = officeSlotGeometry(located.frames.themeId, located.frames.variantId, target.layoutId, target.slot);
  if (!geometry) return block;
  const rect = authoredShapeTextRectFractions(geometry.preset, width, height, geometry.adjust);
  if (!rect) return block;
  return {
    ...block,
    source: {
      ...(source ?? {}),
      nativeTextRect: { viewBox: [width, height], rect: [rect.left * width, rect.top * height, rect.right * width, rect.bottom * height] },
    },
  };
}

/**
 * The display copy of a picture put in an imported file's empty picture or content placeholder (GAP K9s): drawn with
 * the look the file's layout gives a picture there (`source.placeholderPictureLook`, read by the import: an oval, a
 * rounded frame, a line, a shadow), each part only where the picture states none of its own -- the save writes none
 * of it, leaving it to the layout as PowerPoint does. Null for any other picture.
 */
function importedPlaceholderPicture(own: Record<string, unknown>): Record<string, unknown> | null {
  const source = own.source as Record<string, unknown> | undefined;
  const look = source && typeof source === "object" ? (source.placeholderPictureLook as Record<string, unknown> | undefined) : undefined;
  if (!look || typeof look !== "object") return null;
  const next: Record<string, unknown> = { ...own };
  // A rect of the picture's own (`ownGeometry`, a picture pasted from the deck: truth k9q-insert) is a shape too.
  if (own.clipShape === undefined && own.clipCustomPath === undefined && own.cornerRadius === undefined && own.ownGeometry !== "rect") {
    for (const key of ["clipShape", "clipShapeAdjustments", "clipCustomPath", "cornerRadius"]) {
      if (look[key] !== undefined) next[key] = look[key];
    }
  }
  if (own.borderWidth === undefined && own.borderStyle === undefined) {
    for (const [key, value] of Object.entries(look)) {
      if (key.startsWith("border")) next[key] = value;
    }
  }
  const lookEffects = look.pictureEffects as Record<string, unknown> | undefined;
  if (lookEffects && typeof lookEffects === "object") {
    const ownEffects = own.pictureEffects && typeof own.pictureEffects === "object" ? (own.pictureEffects as Record<string, unknown>) : {};
    const merged: Record<string, unknown> = { ...ownEffects };
    for (const [key, value] of Object.entries(lookEffects)) {
      if (merged[key] === undefined && !(key === "shadow" && own.shadow === true)) merged[key] = value;
    }
    next.pictureEffects = merged;
  } else if (look.shadow === true && own.shadow === undefined && own.pictureEffects === undefined) {
    next.shadow = true;
  }
  return next;
}

/**
 * The display copy of a picture that fills an Office theme layout's picture placeholder, drawn as PowerPoint draws it
 * (GAP K9p; truth k9p-pic): in the placeholder's geometry, with the placeholder's outer shadow and line -- Ion's
 * picture a roundRect of radius 4.68 pt with a shadow 4 pt below, Circuit's a round2DiagRect with a 1.5 pt line. The
 * picture states none of it: the download writes it as the placeholder's picture with no geometry of its own, and
 * PowerPoint inherits the layout's. What the author gave the picture (Crop to Shape, a Picture Border, a shadow) wins;
 * the crop (`cropRect`, `a:srcRect`) is the picture's own. `block` itself when it is not such a picture or its slot
 * is a plain rect.
 */
export function withPlaceholderInheritedPicture<T extends BlockLike & { width?: unknown; height?: unknown }>(
  block: T,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): T {
  if (block.type !== "image") return block;
  const own = block as unknown as Record<string, unknown>;
  const imported = importedPlaceholderPicture(own);
  if (imported) return imported as unknown as T;
  // A geometry of the picture's own (Crop to Shape, or the rect a picture pasted from the deck brings, its
  // `ownGeometry`: truth k9q-insert) is drawn instead of the layout's; the layout's shadow and line still are, each inherited on its own.
  const ownShape = own.clipShape !== undefined || own.clipCustomPath !== undefined || own.ownGeometry === "rect";
  const located = ownedPlaceholderSlot(block, slide, theme);
  if (!located) return block;
  const target = officeLayoutSlots(located.frames, located.layoutId)?.[located.slot]?.ladder ?? {
    layoutId: located.layoutId,
    slot: located.slot,
  };
  const geometry = officeSlotGeometry(located.frames.themeId, located.frames.variantId, target.layoutId, target.slot);
  if (!geometry) return block;
  const variant = presentationOfficeThemeVariant(located.frames.themeId, located.frames.variantId);
  const colors: Record<string, string> = { ...(variant?.colors ?? {}) };
  for (const [slotName, value] of Object.entries(theme?.colorSlots ?? {})) {
    if (typeof value === "string") colors[slotName] = value;
  }
  const hexOf = (color: OfficeSlotColor): string | null => {
    const base = color.srgb ?? (color.slot ? colors[color.slot] : undefined);
    return base ? officeTransformedHex(base, (color.mods ?? []) as Array<[string, number]>) : null;
  };
  const next: Record<string, unknown> = ownShape ? { ...own } : { ...own, clipShape: geometry.preset };
  if (!ownShape && Object.keys(geometry.adjust).length) next.clipShapeAdjustments = geometry.adjust;
  const effects = own.pictureEffects && typeof own.pictureEffects === "object" ? (own.pictureEffects as Record<string, unknown>) : {};
  const shadowColor = geometry.shadow ? hexOf(geometry.shadow.color) : null;
  if (geometry.shadow && shadowColor && effects.shadow === undefined && own.shadow !== true) {
    next.pictureEffects = {
      ...effects,
      shadow: {
        blurRad: geometry.shadow.blurRad,
        dist: geometry.shadow.dist,
        dir: geometry.shadow.dir,
        algn: geometry.shadow.algn,
        color: shadowColor,
        alpha: geometry.shadow.color.alpha,
      },
    };
  }
  const lineColor = geometry.line ? hexOf(geometry.line.color) : null;
  if (geometry.line && lineColor && own.borderWidth === undefined && own.borderStyle === undefined) {
    next.borderWidth = geometry.line.width / 9525;
    next.borderStyle = "solid";
    next.borderColor = lineColor;
    if (geometry.line.color.alpha < 100_000) next.borderOpacity = geometry.line.color.alpha / 100_000;
  }
  return next as unknown as T;
}

/**
 * The display copy of an Office theme picture placeholder that holds words, not a picture, with its layout's outer
 * shadow on them (GAP K9p; truth k9p-pic slide 6, k9h-geom slide 2): the placeholder has no fill, so PowerPoint draws
 * its shape's shadow from the words -- Ion's caption text with a shadow 4 pt below. A box's own text shadow, or none
 * stated off, wins. `block` itself where the slot's picture style has no shadow.
 */
export function withPlaceholderInheritedTextShadow<T extends BlockLike & { style?: unknown }>(
  block: T,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): T {
  if (block.type !== "text" || block.placeholder !== "picture") return block;
  const style = (block.style && typeof block.style === "object" ? block.style : {}) as Record<string, unknown>;
  if (style.textShadow !== undefined) return block;
  const located = ownedPlaceholderSlot(block, slide, theme);
  if (!located) return block;
  const target = officeLayoutSlots(located.frames, located.layoutId)?.[located.slot]?.ladder ?? {
    layoutId: located.layoutId,
    slot: located.slot,
  };
  const shadow = officeSlotGeometry(located.frames.themeId, located.frames.variantId, target.layoutId, target.slot)?.shadow;
  if (!shadow) return block;
  const variant = presentationOfficeThemeVariant(located.frames.themeId, located.frames.variantId);
  const colors: Record<string, string> = { ...(variant?.colors ?? {}), ...(theme?.colorSlots ?? {}) } as Record<string, string>;
  const base = shadow.color.srgb ?? (shadow.color.slot ? colors[shadow.color.slot] : undefined);
  const color = base ? officeTransformedHex(base, (shadow.color.mods ?? []) as Array<[string, number]>) : null;
  if (!color) return block;
  return {
    ...block,
    style: {
      ...style,
      textShadow: true,
      textShadowFromShape: true,
      textShadowEffect: {
        color,
        blur: shadow.blurRad / 9525,
        distance: shadow.dist / 9525,
        opacity: shadow.color.alpha / 100_000,
        direction: shadow.dir / 60_000,
        ...(["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"].includes(shadow.algn) ? { align: shadow.algn } : {}),
      },
    },
  };
}









export function withUnfilledBoxTextShadow<T extends BlockLike & { style?: unknown }>(block: T): T {
  const own = block as unknown as Record<string, unknown>;
  if (block.type !== "text" && block.type !== "shape") return block;
  if (own.fill !== "none" && (block.type === "shape" || own.fill !== undefined)) return block;
  if (own.fillTo !== undefined || own.fillGradient || own.fillImage || own.fillPattern) return block;
  const style = (block.style && typeof block.style === "object" ? block.style : {}) as Record<string, unknown>;
  if ((style.textShadow !== undefined && style.textShadow !== true) || presentationTextPaintOwnsShadow(own.textPaint)) return block;
  const effects = own.shapeEffects as { shadow?: Record<string, unknown> } | undefined;
  const shadow = effects && typeof effects === "object" ? effects.shadow : undefined;
  if (!shadow || typeof shadow !== "object" || shadow.inner === true) return block;
  
  
  if (shadow.kx || shadow.ky || [shadow.sx, shadow.sy].some((scale) => typeof scale === "number" && scale !== 100_000)) return block;
  const number = (value: unknown) => (typeof value === "number" && Number.isFinite(value) ? value : null);
  const [blur, distance, direction, alpha] = [number(shadow.blurRad), number(shadow.dist), number(shadow.dir), number(shadow.alpha)];
  if (typeof shadow.color !== "string" || !/^#[0-9a-f]{6}$/i.test(shadow.color) || blur === null || distance === null) return block;
  const effect = {
    color: shadow.color,
    blur: blur / 9525,
    distance: distance / 9525,
    opacity: alpha === null ? 1 : alpha / 100_000,
    direction: (direction ?? 0) / 60_000,
    ...(typeof shadow.algn === "string" ? { align: shadow.algn } : {}),
  };
  return {
    ...block,
    style: {
      ...style,
      ...(style.textShadow === true
        ? { shapeShadowUnderText: effect }
        : { textShadow: true, textShadowFromShape: true, textShadowEffect: effect }),
    },
  };
}

/** An owned placeholder's slot on its Office theme layout (`placeholderListInheritance`'s reading). */
function ownedPlaceholderSlot(
  block: BlockLike | null | undefined,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): { frames: Extract<ReturnType<typeof layoutFrameSourceForTheme>, { kind: "office" }>; layoutId: string; slot: number } | undefined {
  if (!block || !(isOwnedLayoutPlaceholder(block) || (block.type === "image" && occupiesOwnedLayoutSlot(block))) || block.groupId) return undefined;
  if (theme?.identity?.source) return undefined;
  const frames = layoutFrameSourceForTheme(theme);
  if (frames.kind !== "office") return undefined;
  const rawLayout = slide?.layout;
  const layoutId =
    rawLayout === "title" || rawLayout === "titleSlide"
      ? "title"
      : typeof rawLayout === "string"
        ? normalizeLayoutId(rawLayout)
        : undefined;
  if (!layoutId || layoutId === "blank") return undefined;
  let slot = -1;
  let owned = 0;
  for (const candidate of slide?.blocks ?? []) {
    if (!occupiesOwnedLayoutSlot(candidate as BlockLike)) continue;
    if (candidate === block || (candidate as BlockLike).id === block.id) {
      slot = owned;
      break;
    }
    owned += 1;
  }
  if (slot < 0) return undefined;
  return { frames, layoutId, slot };
}

export function placeholderListInheritance(
  block: BlockLike | null | undefined,
  slide: { layout?: unknown; blocks?: readonly unknown[] } | null | undefined,
  theme: DeckTheme | null | undefined,
): PlaceholderListInheritance | undefined {
  if (!block || !isOwnedLayoutPlaceholder(block) || block.groupId) return undefined;
  if (theme?.identity?.source) return undefined;
  const frames = layoutFrameSourceForTheme(theme);
  if (frames.kind !== "office") return undefined;
  const rawLayout = slide?.layout;
  const layoutId =
    rawLayout === "title" || rawLayout === "titleSlide"
      ? "title"
      : typeof rawLayout === "string"
        ? normalizeLayoutId(rawLayout)
        : undefined;
  if (!layoutId || layoutId === "blank") return undefined;
  let slot = -1;
  let owned = 0;
  for (const candidate of slide?.blocks ?? []) {
    if (!occupiesOwnedLayoutSlot(candidate as BlockLike)) continue;
    if (candidate === block || (candidate as BlockLike).id === block.id) {
      slot = owned;
      break;
    }
    owned += 1;
  }
  if (slot < 0) return undefined;
  // Slide Master view may have inserted or deleted the layout's placeholders
  // (PPT-B030): the owned position names a slot of the edited layout, whose
  // list is its catalog slot's or, for an inserted one, the master body's.
  const target = officeLayoutSlots(frames, layoutId)?.[slot]?.ladder ?? { layoutId, slot };
  const ladder = officeBodyLadder(frames.themeId, frames.variantId, target.layoutId, target.slot);
  if (!ladder) return undefined;
  const masterBody = frames.masterText?.body;
  const own = masterBody
    ? officeSlotOwnAttributes(frames.themeId, frames.variantId, target.layoutId, target.slot)
    : [];
  const levels: InheritedBodyLevel[] = ladder.map((level, index) => {
    const values = masterBody?.[String(index + 1) as OfficeMasterBodyLevel];
    if (!values) return level;
    const stated = own[index];
    const next: { -readonly [K in keyof InheritedBodyLevel]: InheritedBodyLevel[K] } = { ...level };
    if (values.fontSize !== undefined && !stated?.has("s")) next.sizePt = values.fontSize;
    if (values.bold !== undefined && !stated?.has("b")) next.bold = values.bold;
    if (values.italic !== undefined && !stated?.has("i")) next.italic = values.italic;
    if (values.color !== undefined && !stated?.has("c")) next.color = values.color;
    return next;
  });
  const variant = presentationOfficeThemeVariant(frames.themeId, frames.variantId);
  // A Design > Variants > Colors pick re-colours the slots; the markers follow.
  const colors: Record<string, string> = { ...(variant?.colors ?? {}) };
  for (const [slotName, value] of Object.entries(theme?.colorSlots ?? {})) {
    if (typeof value === "string") colors[slotName as PresentationOfficeColorSlot] = value;
  }
  return { levels, colors };
}

/**
 * The type size a row's line is set at, in points, for a percentage spacing: its first run's own size, else its
 * level's while the box keeps its layout size, else the box's.
 */
function rowSizePt(
  row: SlideParagraphWithRuns,
  level: OfficeBodyLevel,
  input: { boxSizeInherited: boolean; boxSizePt?: number; fontSizeUnit: "design-px" | "point" },
): number | undefined {
  const own = row.runs?.find((run) => run.text.length > 0)?.style?.fontSize;
  if (typeof own === "number" && own > 0) return input.fontSizeUnit === "point" ? own : designPxToPoints(own);
  if (input.boxSizeInherited && level.sizePt !== undefined) return level.sizePt;
  return input.boxSizePt ?? level.sizePt;
}

/** Design px (96 dpi, the slide's 960-px-per-10-in) of a size in points. */
function pointsToDesignPx(points: number): number {
  return ptToPxRounded(points);
}

const DEFAULT_GLYPHS: ReadonlySet<string> = new Set(POWERPOINT_DEFAULT_BULLET_GLYPH_BY_LEVEL);

/**
 * The rows the canvas draws for an inheriting placeholder: the block's own
 * rows (or, for a flat body, one row per line) with every value the row does
 * not state filled in from its level -- exactly what the download leaves to
 * the layout:
 *
 * - a plain line of a flat body, and a bulleted row whose glyph is the
 *   editor's default ladder (which the download strips), draw the LEVEL's
 *   marker, in its face, colour and size -- or none, where the level has none
 *   (a Comparison heading);
 * - a row without its own Before text / Special takes the level's hanging
 *   indent, marker or not (a `buNone` row still hangs: its first line at
 *   marL + indent, its others at marL);
 * - spacing a row does not state is the level's, unless the box states it;
 * - a run without its own size takes the level's when the box's size is the
 *   one the layout gave it (`boxSizeInherited`).
 *
 * Returns undefined when there is nothing to draw (an empty body).
 */
export function inheritedPlaceholderRows(
  inheritance: PlaceholderListInheritance,
  input: {
    rows: readonly SlideParagraphWithRuns[] | undefined;
    text: string;
    flatRuns?: readonly TextRun[];
    splitFlatRuns: (rows: SlideParagraphWithRuns[], runs: readonly TextRun[] | undefined, text: string) => SlideParagraphWithRuns[];
    blockBulletChar?: string;
    boxSizeInherited: boolean;
    /** The box's own type size in points, where it states one (a percentage spacing's line is the row's size). */
    boxSizePt?: number;
    boxStatesSpacing: { lineSpacing: boolean; spaceBefore: boolean; spaceAfter: boolean };
    /** The box states its own character spacing (`style.letterSpacing`, a 0 included): its runs inherit none. */
    boxStatesLetterSpacing?: boolean;
    fontSizeUnit: "design-px" | "point";
    /** The box's `spaceFirstLastPara` (`a:bodyPr@spcFirstLastPara`) is true -- stated, or written by the download
     * for a first row's own Space Before or a last row's own Space After (`placeholderEdgeSpacing`) -- or the rows
     * are read for what a Paragraph dialog reports (which names the level's Space Before on the first row too): the
     * first row takes its level's Space Before and the last its Space After. */
    edgeSpacing?: boolean;
  },
): SlideParagraphWithRuns[] | undefined {
  const flat = !input.rows;
  const base: SlideParagraphWithRuns[] = input.rows
    ? input.rows.map((row) => ({ ...row }))
    : input.text
      ? input.splitFlatRuns(
          paragraphsFromText(input.text).map((row) => ({ ...row, bullet: "bullet" }) as SlideParagraphWithRuns),
          input.flatRuns,
          input.text,
        )
      : [];
  if (base.length === 0) return undefined;
  const { levels, colors } = inheritance;
  return base.map((row, index) => {
    const level = levels[Math.min(levels.length - 1, clampLevel(row.level))];
    const next: SlideParagraphWithRuns = { ...row };
    const ownGlyph = row.bulletChar ?? input.blockBulletChar;
    const inheritsMarker =
      flat ||
      (row.bullet === "bullet" &&
        !row.bulletFormat?.char &&
        (ownGlyph === undefined || DEFAULT_GLYPHS.has(ownGlyph)));
    if (inheritsMarker) {
      delete next.bulletChar;
      const marker = level.marker;
      if (!marker) {
        next.bullet = "none";
        delete next.bulletFormat;
      } else {
        const format: ParagraphBulletFormat = {};
        if ("char" in marker) {
          next.bullet = "bullet";
          format.char = marker.char;
          if (marker.typeface) format.typeface = marker.typeface;
        } else {
          next.bullet = "number";
          format.autoNum = marker.autoNum;
        }
        if (level.markerColor) {
          const base = level.markerColor.startsWith("#")
            ? level.markerColor
            : colors[level.markerColor];
          const hex = base ? officeTransformedHex(base, level.markerColorMods ?? []) : null;
          if (hex) format.color = hex;
        }
        if (level.markerSizePct !== undefined) format.sizePct = level.markerSizePct;
        // The row's own marker colour / size (Bullets and Numbering) still win.
        next.bulletFormat = { ...format, ...(row.bulletFormat ?? {}) };
      }
    }
    if (row.marL === undefined && row.indent === undefined) {
      next.marL = level.marL;
      next.indent = level.indent;
    }
    const statesLine = row.lineSpacing !== undefined || row.lineSpacingPoints !== undefined;
    if (!statesLine && !input.boxStatesSpacing.lineSpacing) {
      if (level.lineSpacing !== undefined) next.lineSpacing = level.lineSpacing;
      else if (level.lineSpacingPt !== undefined) next.lineSpacingPoints = level.lineSpacingPt;
    }
    // The first row takes no Space Before from its level: PowerPoint leaves a body's first paragraph's space
    // before out -- not drawn above it, not counted in the block a middle or bottom anchor places -- unless the body
    // says `spcFirstLastPara="1"` (truth k8-first-space-before, consistency recon K8). An inherited value is not
    // written into the row, so the download says no 1 either. A row's own Space Before is still drawn: the download
    // states it, and with it the 1 (`write_edge_spacing`).
    const firstRowLeftOut = index === 0 && input.edgeSpacing !== true;
    // A level's spacing stated as a percentage (`a:spcPct`: Quotable's and Organic's 20 % before) is that share of
    // the row's single line, 1.2 x its size, in points: it was read as none, so their rows stood 5.8 / 7.7 px closer
    // than PowerPoint's (truth theme-look-gate, K9c).
    const levelSpacing = (points: number | undefined, percent: number | undefined): number | undefined => {
      if (points !== undefined) return points;
      if (percent === undefined) return undefined;
      const size = rowSizePt(row, level, input);
      return size === undefined ? undefined : Math.round(percent * 1.2 * size * 100) / 100;
    };
    const levelBefore = levelSpacing(level.spaceBeforePt, level.spaceBeforePct);
    if (
      row.spaceBefore === undefined &&
      !input.boxStatesSpacing.spaceBefore &&
      levelBefore !== undefined &&
      !firstRowLeftOut
    ) {
      next.spaceBefore = levelBefore;
    }
    // And the last row takes no Space After from its level, by the same rule: PowerPoint leaves a body's last
    // paragraph's space after out of the block a middle or bottom anchor places (truth theme-look-gate, Madison
    // v1: a bottom-anchored 22 pt heading's baseline at the frame's foot less its inset and descent, the level's
    // 6 pt after not under it; K9c). A row's own Space After is still drawn, and the download says 1 for it.
    const lastRowLeftOut = index === base.length - 1 && input.edgeSpacing !== true;
    if (
      row.spaceAfter === undefined &&
      !input.boxStatesSpacing.spaceAfter &&
      levelSpacing(level.spaceAfterPt, level.spaceAfterPct) !== undefined &&
      !lastRowLeftOut
    ) {
      next.spaceAfter = levelSpacing(level.spaceAfterPt, level.spaceAfterPct);
    }
    // The level's own type: its size while the box keeps its layout size,
    // and below level one the master's bold / italic / colour for the level
    // (level one is the box's own style, which the master edit restyles).
    const inherited: Record<string, unknown> = {};
    if (input.boxSizeInherited && level.sizePt !== undefined) {
      inherited.fontSize =
        input.fontSizeUnit === "point" ? level.sizePt : pointsToDesignPx(level.sizePt);
    }
    // The level's character spacing (`a:defRPr@spc`, K9g: Parcel's Comparison bodies 1 pt, Savon's subtitle 0.8),
    // on runs that state none, unless the box states its own (a stated 0 too).
    if (!input.boxStatesLetterSpacing && level.letterSpacingPt !== undefined) inherited.letterSpacing = level.letterSpacingPt;
    if (clampLevel(row.level) > 0) {
      if (level.bold !== undefined) inherited.bold = level.bold;
      if (level.italic !== undefined) inherited.italic = level.italic;
      if (level.color !== undefined) inherited.color = level.color;
    }
    if (row.text && Object.keys(inherited).length > 0) {
      const runs: TextRun[] = row.runs?.length ? row.runs : [{ text: row.text }];
      next.runs = runs.map((run) => {
        const missing = Object.entries(inherited).filter(
          ([key]) => (run.style as Record<string, unknown> | undefined)?.[key] === undefined,
        );
        return missing.length === 0
          ? run
          : { ...run, style: { ...(run.style ?? {}), ...Object.fromEntries(missing) } };
      });
    }
    return next;
  });
}

/**
 * Whether a box's own size is the one its layout gave it (the level-one size
 * of its ladder), so its levels may draw their own sizes. A box the author
 * resized keeps that size on every level, as it always has.
 */
export function placeholderBoxSizeInherited(
  inheritance: PlaceholderListInheritance,
  boxFontSizePx: unknown,
): boolean {
  if (boxFontSizePx === undefined) return true;
  const first = inheritance.levels[0]?.sizePt;
  return (
    typeof boxFontSizePx === "number" &&
    first !== undefined &&
    Math.abs(boxFontSizePx - pointsToDesignPx(first)) < 0.02
  );
}

/**
 * The rows a text block draws once its placeholder inheritance is applied:
 * `ownRows` unchanged for any block that inherits nothing, else
 * {@link inheritedPlaceholderRows} over them (or over its flat lines).
 */
export function placeholderInheritedParagraphs(
  block: PresentationTextBlock,
  ownRows: SlideParagraphWithRuns[] | undefined,
  flatRuns: TextRun[] | undefined,
  slide: unknown,
  theme: DeckTheme | null | undefined,
  fontSizeUnit: "design-px" | "point",
  /** "report": the rows the ribbon and the Paragraph dialog read, whose first row names its level's Space Before as
   * PowerPoint's dialog does, though it is not drawn. */
  purpose: "draw" | "report" = "draw",
): SlideParagraphWithRuns[] | undefined {
  const inheritance = placeholderListInheritance(
    block as BlockLike,
    slide as { layout?: unknown; blocks?: readonly unknown[] } | undefined,
    theme,
  );
  if (!inheritance) return ownRows;
  const style = (block.style ?? {}) as Record<string, unknown>;
  const boxSpacing = readSpacingFromStyle(style);
  return (
    inheritedPlaceholderRows(inheritance, {
      rows: ownRows,
      text: block.text,
      flatRuns,
      splitFlatRuns: (rows, runs, text) =>
        withFlatRunsSplitAcrossParagraphs(rows, runs, text),
      blockBulletChar: block.bulletChar,
      boxSizeInherited: placeholderBoxSizeInherited(inheritance, style.fontSize),
      ...(typeof style.fontSize === "number" && style.fontSize > 0
        ? { boxSizePt: fontSizeUnit === "point" ? style.fontSize : designPxToPoints(style.fontSize) }
        : {}),
      boxStatesSpacing: {
        lineSpacing: boxSpacing?.lineSpacing !== undefined || style.lineHeight !== undefined,
        spaceBefore: boxSpacing?.spaceBefore !== undefined,
        spaceAfter: boxSpacing?.spaceAfter !== undefined,
      },
      boxStatesLetterSpacing: style.letterSpacing !== undefined,
      fontSizeUnit,
      edgeSpacing: purpose === "report" || placeholderEdgeSpacing(style, boxSpacing, ownRows),
    }) ?? ownRows
  );
}

/**
 * Whether a placeholder's body says `spcFirstLastPara="1"` as the download writes it (`write_edge_spacing`): stated
 * true, or -- unless stated false -- its first row states a Space Before (its own, else the box's) or its last row a
 * Space After, which the download writes on those rows and PowerPoint draws only under the 1. Under it PowerPoint
 * draws the level's spacing at both edges too, so the editor does.
 */
function placeholderEdgeSpacing(
  style: Record<string, unknown>,
  boxSpacing: { spaceBefore?: number; spaceAfter?: number } | null | undefined,
  ownRows: readonly SlideParagraphWithRuns[] | undefined,
): boolean {
  if (style.spaceFirstLastPara === true) return true;
  if (style.spaceFirstLastPara === false) return false;
  const spaced = (value: unknown) => typeof value === "number" && Number.isFinite(value) && value > 0;
  const first = ownRows?.[0];
  const last = ownRows?.[ownRows.length - 1];
  return spaced(first?.spaceBefore ?? boxSpacing?.spaceBefore) || spaced(last?.spaceAfter ?? boxSpacing?.spaceAfter);
}

/** The margin a row keeps when its inherited marker is turned off. */
function markerOffMargin(level: OfficeBodyLevel): number {
  return Math.max(0, level.marL + level.indent);
}

/**
 * The block a list COMMAND acts on in an inheriting placeholder: a flat body's
 * lines become rows that say what they draw -- the level's marker, as
 * PowerPoint's Bullets button reports it lit on a fresh content placeholder --
 * so turning bullets off is a real change. A block that already has rows, or
 * inherits nothing, is returned as it is.
 */
export function materializePlaceholderListRows(
  block: PresentationTextBlock,
  inheritance: PlaceholderListInheritance | undefined,
): PresentationTextBlock {
  if (!inheritance || block.paragraphs || !block.text) return block;
  const marker = inheritance.levels[0]?.marker;
  const bullet: SlideParagraphWithRuns["bullet"] = !marker
    ? "none"
    : "char" in marker
      ? "bullet"
      : "number";
  if (bullet === "none") return block;
  const rows = withFlatRunsSplitAcrossParagraphs(
    paragraphsFromText(block.text).map((row) => ({ ...row, bullet })),
    block.runs,
    block.text,
  );
  return withPersistedParagraphs(block, rows);
}









export function withInheritedListRows(
  block: PresentationTextBlock,
  inheritance: PlaceholderListInheritance | undefined,
  selection: unknown,
): PresentationTextBlock {
  return selection === null || selection === undefined
    ? block
    : materializePlaceholderListRows(block, inheritance);
}

/**
 * Settle the rows a list command produced in an inheriting placeholder, the
 * way PowerPoint writes them:
 *
 * - a row whose marker the command turned OFF keeps its text where the text
 *   was -- PowerPoint writes `marL` = the level's marL + indent and
 *   `indent="0"` with the `a:buNone` -- and, stating its indentation, it is a
 *   real row the flat-text collapse keeps;
 * - a row the command turned back ON drops exactly that margin again, so it
 *   inherits the level's hanging indent.
 */
export function settlePlaceholderListRows(
  before: PresentationTextBlock,
  after: PresentationTextBlock | null,
  inheritance: PlaceholderListInheritance | undefined,
): PresentationTextBlock | null {
  if (!after || !inheritance) return after;
  const previous = normalizeParagraphsWithRuns(before.paragraphs);
  // Rows that all lost their marker collapse to flat text, which in a
  // placeholder means the layout's markers again: read them back as rows.
  const rows =
    normalizeParagraphsWithRuns(after.paragraphs) ??
    (previous && after.text ? paragraphsWithRunsFromTextBlock(after) : undefined);
  if (!rows) return after;
  let changed = false;
  const settled = rows.map((row, index) => {
    const level = inheritance.levels[Math.min(inheritance.levels.length - 1, clampLevel(row.level))];
    const prior = previous?.[index];
    if (
      row.bullet === "none" &&
      prior?.bullet !== "none" &&
      level.marker &&
      row.marL === undefined &&
      row.indent === undefined
    ) {
      changed = true;
      return { ...row, marL: markerOffMargin(level), indent: 0 };
    }
    if (
      row.bullet !== "none" &&
      prior?.bullet === "none" &&
      row.marL === markerOffMargin(level) &&
      row.indent === 0
    ) {
      changed = true;
      const next = { ...row };
      delete next.marL;
      delete next.indent;
      return next;
    }
    return row;
  });
  return changed ? withPersistedParagraphs(after, settled) : after;
}

/** Run a list command on an inheriting placeholder: materialize, act, settle. */
export function placeholderListCommand(
  block: PresentationTextBlock,
  inheritance: PlaceholderListInheritance | undefined,
  command: (block: PresentationTextBlock) => PresentationTextBlock | null,
): PresentationTextBlock | null {
  if (!inheritance) return command(block);
  const materialized = materializePlaceholderListRows(block, inheritance);
  return settlePlaceholderListRows(materialized, command(materialized), inheritance);
}
