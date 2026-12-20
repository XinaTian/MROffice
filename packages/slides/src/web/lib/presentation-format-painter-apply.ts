/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Format Painter, painting a WHOLE target block: the plan of
 * `planFormatPaint` applied onto one slide object, style only. The window's
 * click-to-paint uses it for every target but a text-selection paint (which
 * reads the live caret), and so does the AI's presentation.object.format_painter
 * command: one function, so both paint the same.
 *
 * STYLE-ONLY: the target is spread first and only style props are layered on;
 * geometry / id / type / text / grouping / anchors / media / href pass through.
 */

import { withCommandStatedKeys } from "@mrnote/core/web/lib/presentation-command-stated-keys.ts";
import type {
  PresentationBlock,
  PresentationShapeBlock,
  PresentationTextBlock,
  PresentationTextStyle,
} from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import {
  FORMAT_PAINTER_BODY_BLOCK_KEYS,
  FORMAT_PAINTER_BODY_STYLE_KEYS,
  FORMAT_PAINTER_SPACING_KEYS,
  SHAPE_FILL_LOOK_KEYS,
  selectedRunStyles,
  tableWithPaintedLook,
  type FormatPainterBodySnapshot,
  type FormatPainterRunRange,
  type FormatPainterSpacing,
  type FormatPainterTextEffects,
  type FormatPaintPlan,
} from "@mrnote/core/web/lib/presentation-format-painter.ts";
import type { MasterTextStyleLevelKey, SlideMaster } from "@mrnote/core/web/lib/presentation-master.ts";
import { applyRunFormat, normalizeRuns, runsFromText, textFromRuns, type RunStyle, type TextRun } from "@mrnote/core/web/lib/presentation-point-runs.ts";
import { isPresentationOleObjectPreview, pictureBorderIsOpaque, presentationPictureEffectsBlocker } from "@mrnote/core/web/lib/presentation-picture-effects.ts";
import { PICTURE_STYLE_EXCLUSIVE_FIELDS } from "@mrnote/core/web/lib/presentation-picture-style-native.ts";
import {
  presentationBlockWithFontColor,
  presentationBlockWithoutFlatTextFills,
  presentationBlockWithText3d,
  presentationBlockWithTextPaintIn,
  presentationTextPaintAt,
} from "@mrnote/core/web/lib/presentation-run-text-paint.ts";
import type { OfficeShapeShadow } from "@mrnote/core/web/lib/office-shape-paint.ts";
import { officeTextPaintFlatFill } from "@mrnote/core/web/lib/office-text-paint.ts";
import { shapeBlockWithPatch } from "@mrnote/core/web/lib/presentation-shape-buttons.ts";
import { presentationBlockWithTextPaint } from "@mrnote/core/web/lib/presentation-wordart-buttons.ts";
import { isPresentationConnectorShapeKind } from "@mrnote/core/web/lib/presentation-shapes.ts";
import { DEFAULT_PRESENTATION_TEXT_INSETS } from "./presentation-text-insets";
import { presentationBlockWithPaintedBindings } from "@mrnote/core/web/lib/presentation-theme-color-binding.ts";
import {
  flatRunsFromParagraphs,
  normalizeParagraphsWithRuns,
  ownsParagraphRichLayout,
  type LiveTextSelection,
  type SlideParagraphWithRuns,
} from "@mrnote/core/web/lib/presentation-text-buttons.ts";

/** The run patch of a plan with its cleared fields (null) as undefined. */
export function formatPaintRunStylePatch(plan: FormatPaintPlan): Partial<RunStyle> | undefined {
  return plan.runStylePatch
    ? (Object.fromEntries(
        Object.entries(plan.runStylePatch).map(([key, value]) => [key, value === null ? undefined : value]),
      ) as Partial<RunStyle>)
    : undefined;
}

/**
 * `block` with its first list level's entry (`source.nativeLevelStyles[0]`)
 * as a text box painted whole leaves it (`FormatPaintPlan.levelOnePatch`):
 * what its words, which now leave the painted keys to their level, draw.
 */
function withPaintedLevelOne(block: PresentationTextBlock, plan: FormatPaintPlan): PresentationTextBlock {
  const patch = plan.levelOnePatch;
  const rows = (block as { paragraphs?: readonly { level?: number }[] }).paragraphs;
  // No row stands on the first level: none leaves its format to it, and the save writes none there.
  if (!patch || (rows?.length && rows.every((row) => (row.level ?? 0) > 0))) return block;
  const source = (block as { source?: unknown }).source;
  const record = source && typeof source === "object" ? (source as Record<string, unknown>) : {};
  const ladder = Array.isArray(record.nativeLevelStyles) ? [...(record.nativeLevelStyles as unknown[])] : [];
  // A ladder says equal trailing levels once: the first painted apart, the rest stay what they were.
  if (ladder.length === 1) ladder.push(ladder[0]);
  const first: Record<string, unknown> = { ...((ladder[0] && typeof ladder[0] === "object" ? ladder[0] : {}) as object) };
  for (const [key, value] of Object.entries(patch)) {
    if (value === null || value === undefined || value === false) delete first[key];
    else first[key] = value;
  }
  if (typeof first.color === "string") first.colorFromList = true;
  else delete first.colorFromList;
  if (typeof first.fontFamily !== "string") delete first.themeFontRole;
  ladder[0] = first;
  return { ...block, source: { ...record, nativeLevelStyles: ladder } } as PresentationTextBlock;
}

/** Bold and Italic as a master says them of its titles and its body's first level: its file's styles, and the Slide
 * Master pane's boxes and command over them (`theme`). */
const MASTER_LEVEL_FLAGS = [["bold", "titleBold", "bodyBold"], ["italic", "titleItalic", "bodyItalic"]] as const;

/**
 * `block`, a title or body, with each run that leaves Bold or Italic to its
 * level and states neither saying what its master's level gives it: the page
 * says nothing on the run and draws the master's. The painter copies what the
 * words wear and takes off what the target's wear, so both ends are read this
 * way. The block itself when its level gives neither.
 */
export function blockWordsUnderMaster<B>(block: B, master: SlideMaster | undefined): B {
  const record = block as { placeholderType?: unknown; runs?: unknown; paragraphs?: unknown } | null | undefined;
  const type = record?.placeholderType;
  const kind = type === "title" || type === "ctrTitle" ? "title" : type === "body" || type === "obj" || type === "subTitle" ? "body" : null;
  if (!record || !kind || !master) return block;
  let changed = false;
  const runsAt = (runs: unknown, level: number): unknown => {
    const given = master.textStyleLevels?.[kind]?.[String(level + 1) as MasterTextStyleLevelKey];
    const on = MASTER_LEVEL_FLAGS.filter(([flag, title, body]) =>
      given?.[flag] === true || (level === 0 && (master.theme as Record<string, unknown> | undefined)?.[kind === "title" ? title : body] === true),
    ).map(([flag]) => flag);
    if (on.length === 0 || !Array.isArray(runs)) return runs;
    return runs.map((run: { style?: RunStyle }) => {
      const inherited = run?.style?.inheritedKeys as readonly string[] | undefined;
      const flags = on.filter((flag) => inherited?.includes(flag) && run.style?.[flag] === undefined);
      if (flags.length === 0) return run;
      changed = true;
      return { ...run, style: { ...run.style, ...Object.fromEntries(flags.map((flag) => [flag, true])) } };
    });
  };
  const paragraphs = Array.isArray(record.paragraphs)
    ? record.paragraphs.map((row: { level?: unknown; runs?: unknown }) => ({ ...row, ...(row.runs ? { runs: runsAt(row.runs, typeof row.level === "number" ? row.level : 0) } : {}) }))
    : record.paragraphs;
  const runs = runsAt(record.runs, 0);
  return changed ? ({ ...record, ...(paragraphs ? { paragraphs } : {}), ...(runs ? { runs } : {}) } as B) : block;
}









function runsInPaint(runs: readonly TextRun[], length: number, patch: Partial<RunStyle>): TextRun[] | undefined {
  const painted = normalizeRuns(applyRunFormat(runs, 0, length, patch));
  const off = (["bold", "italic"] as const).filter(
    (flag) =>
      flag in patch && patch[flag] === undefined && !patch.inheritedKeys &&
      runs.some((run) => run.style?.[flag] === true && run.style.inheritedKeys?.includes(flag)),
  );
  return off.length === 0
    ? painted
    : painted?.map((run) => ({ ...run, style: { ...run.style, ...Object.fromEntries(off.map((flag) => [flag, false])) } }));
}

/** What a run's WordArt and text shadow are said in. */
const TEXT_EFFECT_KEYS = [
  "textPaint", "textShadow", "textShadowEffect", "textOutline", "textOutlineWidthPt", "textOutlineJoin", "textOutlineMiterLimit",
  "textOutlineCap", "textOutlineDash",
];

/**
 * `block` without the WordArt, the outline and the text shadow its words wear,
 * on the box and on every run: what a painted format replaces whole
 * (`plan.textEffects`; an outline the source has comes with its run's format).
 */
function withoutTextEffects(block: PresentationTextBlock, effects: NonNullable<FormatPaintPlan["textEffects"]>): PresentationTextBlock {
  const shadowKeys = ["textShadow", "textShadowEffect"];
  // What the source's selected words differ in (`undefined`) the target keeps.
  const keys = TEXT_EFFECT_KEYS.filter((key) => (shadowKeys.includes(key) ? effects.shadow : effects.paint) !== undefined);
  const bare = Object.fromEntries(
    Object.entries(block).filter(([key]) => !((key === "textPaint" || shadowKeys.includes(key)) && keys.includes(key))),
  );
  return withoutTextShadow(bare as unknown as PresentationTextBlock, keys);
}

/** `block` in the WordArt and the text shadow of the source's words. */
function withTextEffects(block: PresentationBlock, effects: NonNullable<FormatPaintPlan["textEffects"]>): PresentationBlock {
  const worn = effects.paint ? presentationBlockWithTextPaint(block, effects.paint) : block;
  if (!effects.shadow || Object.keys(effects.shadow).length === 0) return worn;
  return { ...worn, style: { ...((worn as { style?: object }).style ?? {}), ...effects.shadow } } as PresentationBlock;
}

/**
 * The WordArt and the text shadow the selected words of `block` wear, what
 * they differ in left `undefined`: what a Format Painter armed on words
 * carries with their font (PowerPoint copies the run's whole `a:rPr`, its
 * gradient, outline and effects with it, truth c74paintfx2). A flat colour
 * seen through is the colour's own and goes with it.
 */
export function selectedWordsTextEffects(
  block: PresentationTextBlock, selection: LiveTextSelection, ranges: readonly FormatPainterRunRange[],
): FormatPainterTextEffects {
  const paint = presentationTextPaintAt(block as unknown as PresentationBlock, selection);
  const box = (block as { style?: Record<string, unknown> }).style;
  const shadows = ranges.flatMap(selectedRunStyles).map((style) => {
    const worn = [style as Record<string, unknown> | undefined, box].find((from) => from?.textShadow === true || from?.textShadowEffect);
    return {
      ...(worn?.textShadow === true ? { textShadow: true as const } : {}),
      ...(worn?.textShadowEffect ? { textShadowEffect: worn.textShadowEffect as OfficeShapeShadow } : {}),
    };
  });
  const alike = shadows.length > 0 && shadows.every((shadow) => JSON.stringify(shadow) === JSON.stringify(shadows[0]));
  return structuredClone({
    paint: paint && officeTextPaintFlatFill(paint) ? null : paint,
    shadow: alike ? shadows[0] : undefined,
  });
}

/**
 * `block` with the words a Format Painter lands on (`selection`, null: all of
 * them) in the source words' WordArt and text shadow, taken off where the
 * source wears none. `format` paints the rest of the character format: before
 * a paint that then owns the glyphs' fill and line, after one taken away,
 * whose words are left the painted colour.
 */
export function withSelectedWordsTextEffects(
  block: PresentationTextBlock,
  selection: LiveTextSelection,
  effects: FormatPaintPlan["textEffects"],
  format: (block: PresentationTextBlock) => PresentationTextBlock,
): PresentationTextBlock {
  if (!effects) return format(block);
  const runPatch: Partial<RunStyle> = effects.shadow
    ? { textShadow: effects.shadow.textShadow, textShadowEffect: effects.shadow.textShadowEffect }
    : {};
  const wear = (onto: PresentationTextBlock) =>
    (presentationBlockWithTextPaintIn(
      onto as unknown as PresentationBlock, selection,
      (worn) => (effects.paint === undefined ? worn : effects.paint), runPatch,
    ) ?? onto) as unknown as PresentationTextBlock;
  return effects.paint ? wear(format(block)) : format(wear(block));
}







function withoutTextShadow(
  block: PresentationTextBlock,
  keys: readonly string[] = ["textShadow", "textShadowEffect"],
): PresentationTextBlock {
  const plain = <T,>(holder: T): T => {
    const style = (holder as { style?: Record<string, unknown> }).style;
    if (!style || !keys.some((key) => key in style)) return holder;
    return { ...holder, style: Object.fromEntries(Object.entries(style).filter(([key]) => !keys.includes(key))) };
  };
  const next = plain(block) as PresentationTextBlock & { runs?: unknown[]; paragraphs?: unknown[] };
  const runs = Array.isArray(next.runs) ? next.runs.map(plain) : undefined;
  const rows = Array.isArray(next.paragraphs)
    ? next.paragraphs.map((row) => {
        const own = (row as { runs?: unknown[] }).runs;
        return Array.isArray(own) ? { ...(row as object), runs: own.map(plain) } : row;
      })
    : undefined;
  return { ...next, ...(runs ? { runs } : {}), ...(rows ? { paragraphs: rows } : {}) } as PresentationTextBlock;
}

/** The block text style and a uniform run style over the whole text. */
function paintWholeText(block: PresentationTextBlock, plan: FormatPaintPlan): PresentationTextBlock {
  const textBlock = plan.textEffects ? withoutTextEffects(block, plan.textEffects) : plan.levelOnePatch ? withoutTextShadow(block) : block;
  let merged: PresentationTextBlock = withPaintedLevelOne(textBlock, plan);
  if (plan.textPatch) {
    // A painted box's format is its first level's (P2), never a whole-object
    // command's: the keys it paints are no longer named as one's.
    const nextStyle = {
      ...withCommandStatedKeys((textBlock.style || {}) as Record<string, unknown>, { remove: Object.keys(plan.textPatch) }),
      ...plan.textPatch,
    } as PresentationTextStyle;
    // Only what the paint states: a setting of the target's own that is
    // false (`spaceFirstLastPara`) is no format the painter carries, and taken
    
    for (const [k, v] of Object.entries(plan.textPatch)) {
      if (v === false || v === undefined || v === null || v === "") {
        delete nextStyle[k as keyof PresentationTextStyle];
      }
    }
    merged = { ...merged, style: nextStyle };
  }
  const patch = formatPaintRunStylePatch(plan);
  if (!patch) return merged;
  // The box's first level states the format (`levelOnePatch`) for the rows on it alone. One on a deeper level left to
  
  // then Format Painter): its runs say the format themselves.
  const { inheritedKeys: _left, colorFromList: _fromList, ...patchOnItsOwn } = patch;
  void _left;
  void _fromList;
  // Apply as a uniform whole-block run style, mirroring the editor's
  // no-sub-selection run-format path (covers flat + list paragraphs).
  const paragraphs = normalizeParagraphsWithRuns(merged.paragraphs);
  if (paragraphs && ownsParagraphRichLayout(paragraphs)) {
    const nextParagraphs = paragraphs.map((paragraph) => {
      const baseRuns = paragraph.runs?.length ? [...paragraph.runs] : runsFromText(paragraph.text);
      const normalized = runsInPaint(baseRuns, paragraph.text.length, (paragraph.level ?? 0) > 0 ? patchOnItsOwn : patch);
      const nextParagraph: SlideParagraphWithRuns = { ...paragraph };
      if (normalized) nextParagraph.runs = normalized;
      return nextParagraph;
    });
    // The box's flat runs say the same words in one list (an imported
    // shape states both): they take the paint too, or they keep the old
    
    // 10.5 pt green after its paragraphs took 20 pt bold).
    if (!Array.isArray((merged as { runs?: unknown }).runs)) return { ...merged, paragraphs: nextParagraphs };
    const flat = flatRunsFromParagraphs(nextParagraphs);
    const painted: PresentationTextBlock = { ...merged, paragraphs: nextParagraphs };
    if (flat) painted.runs = flat;
    else delete (painted as { runs?: unknown }).runs;
    return painted;
  }
  const baseRuns = normalizeRuns(merged.runs) ?? runsFromText(merged.text);
  const deeper = (merged.paragraphs ?? []).some((paragraph) => (paragraph.level ?? 0) > 0);
  const normalized = runsInPaint(baseRuns, merged.text.length, deeper ? patchOnItsOwn : patch);
  const withRuns: PresentationTextBlock = {
    ...merged,
    text: normalized ? textFromRuns(normalized) : merged.text,
  };
  if (normalized) withRuns.runs = normalized;
  else delete (withRuns as { runs?: unknown }).runs;
  return withRuns;
}

/**
 * `block` with `plan` painted onto the whole of it. Families the block's kind
 * cannot take are skipped (the plan already holds only applicable ones). The
 * block itself when nothing changes. ``master``: the target's slide's, whose
 * levels its words follow (`blockWordsUnderMaster`).
 */
export function paintPresentationBlockFormat(block: PresentationBlock, plan: FormatPaintPlan, master?: SlideMaster): PresentationBlock {
  let next: PresentationBlock = plan.runStylePatch ? blockWordsUnderMaster(block, master) : block;
  // Shape visual style (fill / gradient / outline / shadow).
  if (plan.shapePatch && next.type === "shape") {
    const shapePatch = { ...plan.shapePatch } as Record<string, unknown>;
    const target = block as unknown as Record<string, unknown>;
    if (shapePatch.shadow === false && target.shadow !== true && !target.shapeShadow) {
      // A source with no shadow paints the target's shadow away (PPT-B200);
      // a target with none has nothing to take away. Stated anyway, "no
      // shadow" was a key the file has no way to say beside nothing, and the
      
      
      // rebuilt from the page).
      delete shapePatch.shadow;
    }
    if (typeof target.shape === "string" && isPresentationConnectorShapeKind(target.shape)) {
      // A line has no inside: a filled shape painted onto a connector gives it
      // its outline and effects only. A fill left on it was drawn by nothing
      
      // shp35: a gradient rectangle painted onto a straight connector).
      for (const key of ["fill", ...SHAPE_FILL_LOOK_KEYS]) delete shapePatch[key];
    }
    next = shapeBlockWithPatch(
      next as PresentationShapeBlock,
      shapePatch as Partial<PresentationShapeBlock>,
    ) as unknown as PresentationBlock;
    // A theme colour the target was bound to no longer names a fill or line
    // the source painted over it: a fill painted away to none kept its
    // Accent 5 binding, which the file then had no way to state beside no
    
    // themeColors.fill, the shape rebuilt from the page). A colour that is
    // still the one it was bound to keeps the binding. What the source had
    // from the theme the target has from it too, as PowerPoint's painter
    // copies the source's `a:schemeClr`.
    next = presentationBlockWithPaintedBindings(block, next, plan.shapeThemeColors);
  }
  // Image visual style (shadow / border / corner radius).
  // An OLE object's cached preview takes no picture format: the page writes
  // only its frame, and a painted shadow or border addresses `p:pic` children
  
  // painted shadow: image_effect_not_patchable, the save recovered and the
  // download was rebuilt from the page). Picture Styles, Effects and Crop
  // already stand on this (`isPresentationOleObjectPreview`).
  if (plan.imagePatch && block.type === "image" && !isPresentationOleObjectPreview(block)) {
    const patch: Record<string, unknown> = { ...plan.imagePatch };
    // A line the file states in a form the page cannot stays the file's.
    if (pictureBorderIsOpaque(block)) for (const key of ["borderColor", "borderWidth", "borderStyle", "borderCompound", "borderJoin"]) delete patch[key];
    // A picture whose effects stay the file's takes none.
    if (presentationPictureEffectsBlocker(block)) delete patch.pictureEffects;
    // The older shadow switch and corner radius do not stand beside a Picture Style, whose recipe draws its own, nor
    
    if (block.pictureStylePreset !== undefined) for (const key of PICTURE_STYLE_EXCLUSIVE_FIELDS) delete patch[key];
    if (patch.pictureEffects !== undefined) delete patch.shadow;
    next = { ...next, ...patch } as PresentationBlock;
    if (patch.pictureEffects !== undefined) Reflect.deleteProperty(next, "shadow");
    // A painted frame is the source's whole line: one line with round
    // corners where the source states no compound or join.
    if (patch.borderStyle !== undefined) {
      for (const key of ["borderCompound", "borderJoin"] as const) {
        if (!(key in patch) && key in next) {
          const rest = { ...(next as unknown as Record<string, unknown>) };
          delete rest[key];
          next = rest as unknown as PresentationBlock;
        }
      }
    }
  }
  // Table look: style and every Table Style Option (PPT-B154).
  if (plan.tablePatch && block.type === "table") {
    next = tableWithPaintedLook(next as unknown as Record<string, unknown>, plan.tablePatch) as unknown as PresentationBlock;
  }
  // Block-level text style and the uniform run style; a shape's own words
  // take the same whole-text formatting.
  if (
    (plan.textPatch || plan.runStylePatch) &&
    (block.type === "text" || (block.type === "shape" && typeof block.text === "string"))
  ) {
    next = paintWholeText(next as unknown as PresentationTextBlock, plan) as unknown as PresentationBlock;
    // The painted colour on WordArt words is their fill: the paint the
    // target wears drew them in its old colour beside the painted one.
    const runPatch = formatPaintRunStylePatch(plan);
    if (runPatch && Object.hasOwn(runPatch, "color")) {
      next = presentationBlockWithFontColor(next, runPatch.color || undefined);
      // A source colour not seen through paints the target's opaque: its
      // Transparency (readings row 1052) is the colour's, copied with it.
      if (!runPatch.textPaint) next = presentationBlockWithoutFlatTextFills(next);
    }
    if (plan.textEffects) next = withTextEffects(next, plan.textEffects);
  }
  if (plan.spacingPatch && (block.type === "text" || (block.type === "shape" && typeof block.text === "string"))) {
    next = withPaintedSpacing(next, plan.spacingPatch);
  }
  // The source's whole text frame (`a:bodyPr`), the target's own taken off
  // first: what the source does not state the target no longer states either
  // (truth c62bodypr B3: its vertical text and three columns went).
  if (plan.bodyPatch && (block.type === "text" || (block.type === "shape" && typeof block.text === "string"))) {
    next = withPaintedBody(next, plan.bodyPatch);
  }
  return next;
}

/**
 * ``block`` in the source's Line Spacing and Spacing Before / After: the box
 * says them and no paragraph says its own, as PowerPoint's painter writes one
 * spacing on every paragraph (truth c64painter P4).
 */
function withPaintedSpacing(block: PresentationBlock, spacing: FormatPainterSpacing): PresentationBlock {
  const next = { ...(block as unknown as Record<string, unknown>) };
  const keys = FORMAT_PAINTER_SPACING_KEYS.filter((key) => spacing[key] !== undefined);
  next.style = {
    ...((next.style && typeof next.style === "object" && !Array.isArray(next.style) ? next.style : {}) as Record<string, unknown>),
    ...Object.fromEntries(keys.map((key) => [key, spacing[key]])),
  };
  // A read page may state a text box's spacing on the block: the style's now.
  for (const key of keys) delete next[key];
  const exactly = spacing.lineSpacingPoints;
  if (Array.isArray(next.paragraphs)) {
    next.paragraphs = next.paragraphs.map((paragraph: unknown) => {
      if (!paragraph || typeof paragraph !== "object") return paragraph;
      const row = { ...(paragraph as Record<string, unknown>) };
      for (const key of keys) delete row[key];
      // Nor does a row keep the box's painted spacing off it: a row whose level gave none (`spacingFallbackBlocked`,
      // as the import reads it or a List Level move leaves it, PPTX reading row 1444) draws the painted spacing too.
      const kept = Array.isArray(row.spacingFallbackBlocked)
        ? row.spacingFallbackBlocked.filter((key) => !(keys as readonly unknown[]).includes(key))
        : [];
      if (kept.length > 0) row.spacingFallbackBlocked = kept;
      else delete row.spacingFallbackBlocked;
      if (exactly !== undefined) {
        delete row.lineSpacing;
        row.lineSpacingPoints = exactly;
        const blocked = Array.isArray(row.spacingFallbackBlocked) ? row.spacingFallbackBlocked.filter((key) => key !== "lineSpacing") : [];
        row.spacingFallbackBlocked = ["lineSpacing", ...blocked];
      } else if (keys.includes("lineSpacing")) {
        // A row's Line Spacing > Exactly is its line spacing too: kept, the
        // painted words stood 2.67 pt apart under a source at single spacing
        
        delete row.lineSpacingPoints;
        const blocked = Array.isArray(row.spacingFallbackBlocked) ? row.spacingFallbackBlocked.filter((key) => key !== "lineSpacing") : [];
        if (blocked.length > 0) row.spacingFallbackBlocked = blocked;
        else delete row.spacingFallbackBlocked;
      }
      return row;
    });
  }
  return next as unknown as PresentationBlock;
}

/**
 * ``block`` wearing ``body``: its frame fields replaced by the source's, and,
 * for an imported target painted from an imported shape, the receipt the save
 * copies that shape's whole `a:bodyPr` from (`source.paintedBodyFrom`, readings
 * row 829): what the page does not model -- the frame's rotation, column gap
 * and order, overflow -- comes with it, checked against the original. A later
 * change to the target's frame stays its own: the save lays it over the copy.
 */
export function withPaintedBody(block: PresentationBlock, body: FormatPainterBodySnapshot): PresentationBlock {
  const record = (value: unknown) =>
    value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : undefined;
  const hasShapeInFile = (candidate: Record<string, unknown>) => typeof record(candidate.source)?.shapeId === "string";
  const next = { ...(block as unknown as Record<string, unknown>) };
  const style = {
    ...((next.style && typeof next.style === "object" && !Array.isArray(next.style) ? next.style : {}) as Record<string, unknown>),
  };
  const saidEdgeSpacing = next.spaceFirstLastPara !== undefined || style.spaceFirstLastPara !== undefined;
  for (const key of FORMAT_PAINTER_BODY_BLOCK_KEYS) delete next[key];
  for (const key of FORMAT_PAINTER_BODY_STYLE_KEYS) {
    delete style[key];
    // A read page states a text box's anchor, wrap and overflow on the block.
    if (!(FORMAT_PAINTER_BODY_BLOCK_KEYS as readonly string[]).includes(key)) delete next[key];
  }
  for (const [key, value] of Object.entries(body.block)) next[key] = JSON.parse(JSON.stringify(value));
  for (const [key, value] of Object.entries(body.style)) style[key] = JSON.parse(JSON.stringify(value));
  if (body.madeHere === "shape" && style.verticalAlign === undefined && (next.type === "text" || hasShapeInFile(next))) {
    // A shape drawn here centres its words, and its file says so.
    style.verticalAlign = "middle";
  }
  if (typeof next.placeholderType === "string" && next.placeholderType) {
    // What the source does not say a placeholder takes from its layout again,
    // as PowerPoint leaves it: the source's `a:bodyPr` replaces the target's
    // whole, what it does not state gone from it (truth c62bodypr B3), and it
    // carries only what the source or its own chain states (c64painter P4).
    // Left unsaid on the page the title was drawn at the top with the file
    
    // shp2). Without the layout's reading, the target keeps what it had.
    const layout = record(record(next.source)?.layoutStyle);
    const before = record((block as { style?: unknown }).style);
    const anchor = layout ? layout.verticalAlign : (before?.verticalAlign ?? (block as { verticalAlign?: unknown }).verticalAlign);
    const insets = layout ? layout.textInsets : (block as { textInsets?: unknown }).textInsets;
    if (style.verticalAlign === undefined && anchor !== undefined) style.verticalAlign = anchor;
    if (next.textInsets === undefined && insets !== undefined) next.textInsets = JSON.parse(JSON.stringify(insets));
  } else if (next.type === "shape") {
    // A source that states no anchor is anchored at the top (DrawingML's
    // default); a shape whose label states none draws it in the middle, so the
    
    // text box made here, and with its margins.
    if (style.verticalAlign === undefined && (body.from || body.madeHere === "text")) style.verticalAlign = "top";
    if (next.textInsets === undefined && body.madeHere === "text") next.textInsets = { ...DEFAULT_PRESENTATION_TEXT_INSETS };
  }
  // Likewise whether the first row's Spacing Before is drawn at the top of the
  // box: the import says it wherever a row has one, false where the frame
  
  if (saidEdgeSpacing && body.from && style.spaceFirstLastPara === undefined) style.spaceFirstLastPara = false;
  next.style = style;
  const source = next.source && typeof next.source === "object" ? { ...(next.source as Record<string, unknown>) } : null;
  if (source) {
    const imported = typeof source.slideId === "string" && typeof source.shapeId === "string";
    if (imported && body.from && !(body.from.slideId === source.slideId && body.from.shapeId === source.shapeId)) {
      source.paintedBodyFrom = {
        slideId: body.from.slideId,
        shapeId: body.from.shapeId,
        body: { block: body.block, style: body.style },
      };
    } else {
      delete source.paintedBodyFrom;
    }
    next.source = source;
  }
  // The words' 3-D is the frame's too (`a:bodyPr`'s own `a:scene3d` and
  // `a:sp3d`): it goes with the frame it is replaced with, as the file writes
  // it, and the source's comes. Kept on the words, a bevelled word stayed
  
  // sld262 shp17). Inferred from the body being replaced whole (truth
  // c62bodypr B3, W1-W3: its warp and autofit children are), not measured.
  return presentationBlockWithText3d(next as unknown as PresentationBlock, body.text3d);
}
