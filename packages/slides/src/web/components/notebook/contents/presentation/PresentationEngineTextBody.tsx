"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A slide's text body drawn line by line where the text engine lays it out
 * (`lib/text-engine/office-text-body.ts`): every line ends where PowerPoint
 * ends it, stands on PowerPoint's baseline and spreads its words as
 * PowerPoint does, from the served font files' own advances. The browser
 * only paints the glyphs: each stretch of a run on a line is placed at the
 * engine's position, with no line breaking, kerning or ligatures of its own.
 *
 * The rows are read exactly as the browser-flowed drawing reads them
 * (`planPresentationParagraphRows`); a body the engine cannot lay out yet
 * (its faces still loading) or at all (an equation, a right-to-left row, a
 * face the page does not serve) is drawn the browser's way, so a body is
 * never drawn worse than before.
 *
 * Where it draws (`PresentationTextEngineSurfaceContext`): the deck's printed
 * pages and the slide thumbnails first (phase 2, step 1 of the text engine
 * plan, `lib/text-engine/PLAN-phase2.md`); the canvas follows with its caret.
 */

import {
  PresentationPrintHeadingContext,
  PresentationPrintSemanticsContext,
  presentationPrintSlideLink,
  primaryLanguage,
} from "../../../../lib/presentation/print-semantics";
import { Children, cloneElement, createContext, Fragment, memo, useCallback, useContext, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type CSSProperties, type ReactElement, type ReactNode } from "react";
import { SMALL_CAPITAL_SHARE } from "@mrnote/core/web/lib/office-small-capitals.ts";
import { officeTextPaintFlatFill, officeTextSvgFill } from "@mrnote/core/web/lib/office-text-paint.ts";
import {
  layoutOfficeTextBody,
  type OfficeLaidLine,
  type OfficeParagraphInput,
  type OfficeTextAlign,
  type OfficeTextBodyLayout,
  type OfficeTextFont,
  type OfficeTextRunInput,
} from "@mrnote/core/web/lib/text-engine/office-text-body.ts";
import { pageOfficeTextMeasurer } from "@mrnote/core/web/lib/text-engine/office-text-measurer.ts";
import { powerPointLineLanguage, powerPointSpaceHoldLanguage } from "@mrnote/core/web/lib/text-engine/powerpoint-east-asian.ts";
import { OFFICE_TEXT_HIT_ATTRIBUTE, registerOfficeTextHitMap } from "@mrnote/core/web/lib/text-engine/office-text-hit.ts";
import { OFFICE_TEXT_MARKER_ATTRIBUTE } from "@mrnote/core/web/lib/presentation/math-atom.ts";
import { onTextEngineChange, resolveFace, textEngineEpoch } from "@mrnote/core/web/lib/text-engine/measure.ts";
import { keepLayout, touchLayout } from "@mrnote/core/web/lib/text-engine/kept-layouts.ts";
import { splitFamilyList } from "@mrnote/core/web/lib/text-engine/face-index.ts";
import { POWERPOINT_FAUX_BOLD_STROKE_WIDTH } from "@mrnote/core/web/lib/office-fonts/faux-bold.ts";
import { powerPointWindowsLineEndFace } from "@mrnote/core/web/lib/office-fonts/windows-office-faces.ts";
import { officeUnderline } from "@mrnote/core/web/lib/text-engine/office-underline.ts";
import {
  OFFICE_TEXT_OUTLINE_COLOR,
  OFFICE_TEXT_OUTLINE_DASH,
  OFFICE_TEXT_OUTLINE_JOIN,
  OFFICE_TEXT_OUTLINE_WIDTH,
  officeTextOutlineStrokeOfMarks,
  type OfficeTextOutlineStroke,
  officeTextOutlineGlyph,
  officeTextOutlineGlyphsEpoch,
  subscribeOfficeTextOutlineGlyphs,
} from "@mrnote/core/web/lib/office-text-outline/office-text-outline-css.ts";
import { textEngineOn } from "@mrnote/core/web/lib/text-engine/page-adapter.ts";
import { snapEngineSvgRoot } from "@mrnote/core/web/lib/text-engine/svg-root-snap.ts";
import { normalizeRunHyperlink, runSlideActionTarget, type TextRun } from "@mrnote/core/web/lib/presentation-point-runs.ts";
import { parseSlideLinkTarget } from "@mrnote/core/web/lib/presentation-block-fx.ts";
import { normalizeLinkTooltip } from "@mrnote/core/web/lib/presentation-link-settings.ts";
import { normalizePresentationTabStops, ownPresentationTabStops } from "../../../../lib/presentation-tab-stops";
import { cssTextShadowParts, powerPointTextShadowParts, PRESENTATION_SCRIPT_SCALE, runStyleCss, SHAPE_SHADOW_UNDER_TEXT_PROPERTY, TEXT_SHADOW_BASE_PROPERTY, type PresentationFontSizeUnit, withShapeShadowUnder } from "../../../../lib/presentation/text-layout-css";
import { POWERPOINT_MISSING_SCRIPT_FAMILY, type PresentationFontAliases } from "@mrnote/core/web/lib/presentation-font-faces.ts";
import { presentationDisplayRuns, PresentationSlideNumberContext } from "./PresentationRunsText";
import type { ParagraphEastAsianLines } from "@mrnote/core/web/lib/presentation-paragraphs.ts";
import { POWERPOINT_PICTURE_BULLET_EM, type PresentationParagraphRowPlan } from "./presentationParagraphRows";
import { PresentationFontAliasesContext } from "./usePresentationFontFaces";

/** Whether the bodies drawn under it may be drawn by the text engine. */
export const PresentationTextEngineSurfaceContext = createContext(false);

/**
 * How a run's hyperlink is drawn where the engine draws the words: `"show"` a
 * link to press, Tab to and open with Enter, with its ScreenTip (the slide
 * show, as PresentationRunsText's links); `"print"` its address only, the
 * printed PDF's link; none (the canvas at rest) no link, as before.
 */
export const PresentationEngineLinkSurfaceContext = createContext<"show" | "print" | null>(null);

/** The slides a run's link may name and the show's jump to one (PresentationRunsText's `slideIds` / `onNavigateToSlide`). */
export interface PresentationEngineLinks {
  readonly slideIds?: ReadonlySet<string>;
  readonly onNavigateToSlide?: (slideId: string) => void;
}
export const PresentationEngineLinksContext = createContext<PresentationEngineLinks | null>(null);

export type EngineRunLink =
  | { readonly kind: "address"; readonly href: string; readonly tip: string | undefined }
  | { readonly kind: "slide"; readonly href: string; readonly target: string; readonly slideLink: string | null; readonly tip: string | undefined };

/** A run's link as the engine draws it on `surface`, or null: the same reading as PresentationRunsText's. */
export function engineRunLink(run: TextRun, links: PresentationEngineLinks | null, surface: "show" | "print" | null): EngineRunLink | null {
  if (!surface) return null;
  const href = normalizeRunHyperlink(run.style?.href, links?.slideIds);
  if (!href) return null;
  const tip = normalizeLinkTooltip(run.style?.linkTooltip);
  const slideLink = parseSlideLinkTarget(href, links?.slideIds);
  if (slideLink || runSlideActionTarget(href)) {
    // A jump to a slide in print: a link the export points at that slide's page, as PowerPoint's PDF links it (a
    // Link element over the words, PDF structure tags; truth pdf-2b tags.pptx slide 2).
    if (surface === "print" && slideLink) return { kind: "address", href: presentationPrintSlideLink(slideLink), tip };
    // A jump to a slide (or Next / Previous / First / Last): only the show
    // jumps; drawn as plain words elsewhere, as the browser's drawing does.
    if (surface !== "show" || !links?.onNavigateToSlide) return null;
    return { kind: "slide", href, target: slideLink ?? href, slideLink, tip };
  }
  return { kind: "address", href, tip };
}

/** One run's stretch of a line inside its link: an SVG `a` around its tspans. */
export function EngineRunLinkAnchor({ link, children }: { link: EngineRunLink; children: ReactNode }): ReactElement {
  const links = useContext(PresentationEngineLinksContext);
  const surface = useContext(PresentationEngineLinkSurfaceContext);
  const tip = link.tip ? <title>{link.tip}</title> : null;
  if (link.kind === "slide") {
    const jump = (event: { stopPropagation: () => void; preventDefault: () => void }) => {
      event.preventDefault();
      event.stopPropagation();
      links?.onNavigateToSlide?.(link.target);
    };
    return (
      <a
        role="link"
        tabIndex={0}
        data-testid="presentation-present-run-slide-link"
        data-slide-link={link.slideLink ?? undefined}
        data-run-href={link.href}
        style={{ pointerEvents: "auto", cursor: "pointer" }}
        onClick={jump}
        onKeyDown={(event) => {
          if (event.key === "Enter" || event.key === " ") jump(event);
        }}
      >
        {tip}
        {children}
      </a>
    );
  }
  return (
    <a
      href={link.href}
      data-run-href={link.href}
      {...(surface === "show"
        ? { target: "_blank", rel: "noopener noreferrer", style: { pointerEvents: "auto" as const, cursor: "pointer" }, onClick: (event: { stopPropagation: () => void }) => event.stopPropagation() }
        : {})}
    >
      {tip}
      {children}
    </a>
  );
}

/** The attribute a body still waiting for its faces carries (the print waits on it). */
export const PRESENTATION_TEXT_ENGINE_ATTRIBUTE = "data-text-engine";

const PX_PER_PT = 4 / 3;
const PT_PER_PX = 0.75;

/** A CSS length in px: a number, `Npx`, or `Nem` of `emPx`; null for anything else. */
function cssPx(value: unknown, emPx: number): number | null {
  if (value === undefined || value === null || value === "") return 0;
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (typeof value !== "string") return null;
  const match = /^\s*(-?[0-9]*\.?[0-9]+(?:e-?[0-9]+)?)(px|em)?\s*$/i.exec(value);
  if (!match) return null;
  const number = Number(match[1]);
  if (!Number.isFinite(number)) return null;
  return match[2]?.toLowerCase() === "em" ? number * emPx : number;
}

function weightOf(value: unknown): number | null {
  if (value === undefined || value === null || value === "normal") return 400;
  if (value === "bold") return 700;
  const number = typeof value === "number" ? value : Number(value);
  return Number.isFinite(number) ? number : null;
}

function alignOf(textAlign: unknown, textAlignLast: unknown): OfficeTextAlign | null {
  if (textAlignLast === "justify") return "dist";
  switch (textAlign) {
    case undefined:
    case null:
    case "left":
    case "start":
      return "l";
    case "center":
      return "ctr";
    case "right":
    case "end":
      return "r";
    case "justify":
      return "just";
    default:
      return null;
  }
}



















const scriptShiftPt = new WeakMap<object, number>();
function scriptRunCss(run: TextRun, css: CSSProperties, rowFontPx: number): CSSProperties {
  const style = run.style as { superscript?: boolean; subscript?: boolean } | undefined;
  if (!style?.superscript && !style?.subscript) return css;
  const drawn = cssPx(css.fontSize, rowFontPx);
  if (drawn === null || !(drawn > 0)) return css;
  const basePt = (drawn / PRESENTATION_SCRIPT_SCALE) * PT_PER_PX;
  const scriptPt = Math.max(1, Math.round((basePt * 2) / 3));
  scriptShiftPt.set(run, (style.superscript ? 0.3 : -0.25) * basePt);
  return { ...css, fontSize: scriptPt * PX_PER_PT, verticalAlign: undefined };
}

const APP_SYSTEM_STACK = /^\s*(?:system-ui|-apple-system|blinkmacsystemfont)\b/i;
const APP_SYSTEM_NAME = /^["']?\s*(?:system-ui|-apple-system|blinkmacsystemfont)\s*["']?$/i;
function officeFaceOr(stack: unknown, bodyFace: string | undefined): unknown {
  if (typeof stack !== "string" || !APP_SYSTEM_STACK.test(stack)) return stack;
  if (bodyFace && !APP_SYSTEM_STACK.test(bodyFace)) return bodyFace;
  // A run whose own face is a CSS system keyword (`a:latin
  // typeface="-apple-system"`): no font PowerPoint can have, so it draws the
  // run as it draws any face it lacks, in the stand-in the stack carries after
  
  // in PowerPoint's PDF). Only that stack: the app's own system default stays.
  const families = stack.split(",").map((family) => family.trim());
  if (!families.some((family) => family.replace(/^["']|["']$/g, "") === POWERPOINT_MISSING_SCRIPT_FAMILY)) return stack;
  while (families.length && APP_SYSTEM_NAME.test(families[0])) families.shift();
  return families.join(", ");
}

/** A body the engine leaves to the browser: thrown as a plain value (no stack taken), caught below. */
class Unsupported {
  constructor(readonly message: string) {}
}

/** A length the page wrote from points (rounded to hundredths of a px), read back as the hundredths of a point it was. */
function hundredthPt(px: number): number {
  return Math.round(px * PT_PER_PX * 100) / 100;
}

function need<T>(value: T | null | undefined, why: string): T {
  if (value === null || value === undefined) throw new Unsupported(why);
  return value;
}

interface EngineBodyInput {
  readonly paragraphs: OfficeParagraphInput[];
  /** Each row's runs as drawn (fields shown as the slide shows them). */
  readonly rowRuns: TextRun[][];
  /**
   * Each row's runs' text shadow, the CSS `text-shadow` the browser-flowed
   * drawing gives them (their own over their row's over the body's; "" for
   * none): SVG text takes no `text-shadow`, so the line draws it itself
   * (`PresentationEngineLine`'s shadow copy).
   */
  readonly rowShadows?: string[][];
}

/** A `rowShadows` entry read from the shadow's model (`TEXT_SHADOW_BASE_PROPERTY`), which each line scales by its largest size. */
const ENGINE_SHADOW_BASE_MARK = "model:";
/** Behind a modelled shadow: the unfilled shape's own, under it. */
const ENGINE_SHAPE_SHADOW_MARK = "|shape:";

/** Everything the CSS cascade gives a run: its own style over its row's over the body's. */
function cascade(own: CSSProperties, row: CSSProperties, body: CSSProperties, key: keyof CSSProperties): unknown {
  return own[key] ?? row[key] ?? body[key];
}

/**
 * The engine's reading of a planned body, or why it cannot read it. Px are
 * the slide's design pixels (96 per inch); the engine works in points.
 */
export function presentationEngineBodyInput(args: {
  rows: readonly PresentationParagraphRowPlan[];
  bodyStyle: CSSProperties;
  fontSizeUnit: PresentationFontSizeUnit;
  fontAliases: PresentationFontAliases;
  autofitScale: number;
  slideNumber: number | undefined;
  tabStops: unknown;
  /** The default tab interval (`@defTabSz`), design px; unstated, an inch. */
  defaultTabPx?: unknown;
  /** `source.nativeKerning`: the size (pt) from which PowerPoint kerns each row's pairs. */
  kerning?: unknown;
  /** `source.nativeEastAsianLines` (readings row 1001): PowerPoint's own East Asian line rules. */
  eastAsianLines?: unknown;
  /** `source.nativeLineBox` (readings row 1013): the lines as PowerPoint for Windows stands them. */
  lineBox?: unknown;
  /** `source.nativeMarkLines` (readings row 1013): each paragraph's empty last line's mark ({@link presentationEmptyLineFonts}). */
  markLines?: unknown;
  /** `source.nativeBreakLineFaces` (readings row 1042): a line ending at a line break is laid with the break's face. */
  breakLines?: unknown;
  /** A flat body (no `paragraphs`): its text and runs, whose breaks set its empty rows (row 1013). */
  flatText?: string;
  flatRuns?: unknown;
  now?: Date;
}): EngineBodyInput | { unsupported: string } {
  const { rows, bodyStyle, fontSizeUnit, fontAliases, autofitScale } = args;
  try {
    const boxTabStops = normalizePresentationTabStops(args.tabStops);
    const paragraphs: OfficeParagraphInput[] = [];
    const rowRuns: TextRun[][] = [];
    const rowShadows: string[][] = [];
    // A row's own receipts (readings row 1009) go with it through edits; a
    // body whose rows carry none reads the body's, row by row number.
    const rowsCarryKerning = rows.some((row) => row.nativeKerning !== undefined);
    const rowsCarryEastAsianLines = rows.some((row) => row.nativeEastAsianLines !== undefined);
    const kerningOf = (row: PresentationParagraphRowPlan): number | null => {
      const value = rowsCarryKerning
        ? row.nativeKerning
        : Array.isArray(args.kerning) ? args.kerning[row.index] : args.kerning;
      return typeof value === "number" && Number.isFinite(value) && value > 0 ? value : null;
    };
    // A body imported under readings row 1001: each run breaks by its own
    // language (its `lang` / `altLang`, else what its row inherits) and the
    // row hangs punctuation unless it resolves `hangingPunct` 0.
    const bodyEastAsianLines =
      args.eastAsianLines && typeof args.eastAsianLines === "object" && !Array.isArray(args.eastAsianLines)
        ? (args.eastAsianLines as Record<string, unknown>)
        : null;
    // A body imported under readings row 1013 (`source.nativeLineBox`).
    const windowsLineBox = presentationWindowsLineBox(args.lineBox);
    // Under it, an empty line a paragraph ends on is laid in its mark's (or its break's) size and face.
    const emptyLineFonts = windowsLineBox
      ? presentationEmptyLineFonts({ markLines: args.markLines, flatText: args.flatText, flatRuns: args.flatRuns, rowCount: rows.length })
      : [];
    // Under row 1042 a flat body's rows that end at its line breaks are laid with the breaks' faces.
    const breakFaces = presentationBreakLinesOn(args.lineBox, args.breakLines)
      ? presentationBreakLineFaces({ flatText: args.flatText, flatRuns: args.flatRuns, rowCount: rows.length })
      : [];
    const eastAsianLines = rowsCarryEastAsianLines || bodyEastAsianLines !== null;
    const eastAsianRow = (key: keyof ParagraphEastAsianLines, row: PresentationParagraphRowPlan): unknown => {
      if (rowsCarryEastAsianLines) return row.nativeEastAsianLines?.[key];
      const value = bodyEastAsianLines?.[key];
      return Array.isArray(value) ? value[row.index] : value;
    };
    // A row with no words of its own (an empty paragraph, a marker's face
    // nobody states) takes the face the body's words are in, as its end
    // mark does in PowerPoint (the body's first stated face).
    const bodyFace = (() => {
      for (const row of rows) {
        const stated = row.rowTextStyle.fontFamily ?? row.runs?.map((run) => runStyleCss(run.style, fontSizeUnit, fontAliases, autofitScale).fontFamily).find(Boolean);
        if (typeof stated === "string" && stated.trim()) return stated;
      }
      return typeof bodyStyle.fontFamily === "string" ? bodyStyle.fontFamily : undefined;
    })();
    for (const row of rows) {
      // A right-to-left row of left-to-right words is laid as they are; one that holds a right-to-left letter, a marker
      // or a tab is the browser's.
      const rightToLeft = row.dir === "rtl";
      if (rightToLeft && (RIGHT_TO_LEFT.test(row.text ?? "") || (row.text ?? "").includes("\t") || row.markerText !== undefined || row.markerPicture)) {
        throw new Unsupported("right-to-left row");
      }
      const tabStops = ownPresentationTabStops(row.tabStops) ?? boxTabStops;
      if (tabStops.some((stop) => stop.align !== "left")) throw new Unsupported("aligned tab stop");
      const kernFrom = kerningOf(row);
      const rowStyle = row.rowTextStyle;
      const bodyFontPx = need(cssPx(bodyStyle.fontSize ?? 24, 16), "body size");
      const rowFontPx = need(cssPx(rowStyle.fontSize ?? bodyStyle.fontSize ?? 24, bodyFontPx), "row size");
      const fontOf = (css: CSSProperties): OfficeTextFont => {
        const stack = officeFaceOr(cascade(css, rowStyle, bodyStyle, "fontFamily") ?? bodyFace, bodyFace);
        if (typeof stack !== "string" || !stack.trim()) throw new Unsupported("no face");
        const size = need(cssPx(css.fontSize ?? rowStyle.fontSize ?? bodyStyle.fontSize ?? 24, rowFontPx), "run size");
        // DrawingML sizes are hundredths of a point; the CSS px they were
        // written as are rounded to hundredths of a pixel (10 pt -> 13.33 px
        // -> 9.9975 pt), and that shift moves glyph advances across the
        
        const sizePt = Math.round(size * PT_PER_PX * 100) / 100;
        return {
          stack,
          weight: need(weightOf(cascade(css, rowStyle, bodyStyle, "fontWeight")), "weight"),
          italic: cascade(css, rowStyle, bodyStyle, "fontStyle") === "italic",
          sizePt,
          // PowerPoint kerns a run's pairs from the row's `kern` size up.
          ...(kernFrom !== null && sizePt >= kernFrom - 1e-6 ? { kerning: true } : {}),
        };
      };
      const displayed = presentationDisplayRuns(row.runs ?? undefined, args.slideNumber, args.now ?? new Date()) ??
        (row.text ? [{ text: row.text }] : []);
      const shadows: string[] = [];
      const runs: OfficeTextRunInput[] = displayed.map((run) => {
        if (run.math) throw new Unsupported("equation");
        // WordArt on a run (gradient fills, outlines, effects) and symbol-font
        // characters are the browser drawing's. A run's colour seen through
        // (Text Fill > Transparency, readings row 1052) is the engine's: its
        // fill is drawn at that opacity over what is under it (tp-textalpha).
        if (run.style?.textPaint && !officeTextPaintFlatFill(run.style.textPaint)) throw new Unsupported("run WordArt");
        if (/[\uf000-\uf0ff]/.test(run.text)) throw new Unsupported("symbol-font characters");
        const css = scriptRunCss(run, row.runs ? runStyleCss(run.style, fontSizeUnit, fontAliases, autofitScale) : {}, rowFontPx);
        const font = fontOf(css);
        // The shadow as its model reads (unscaled: each line scales it by its
        // own largest size), else a plain CSS text-shadow as drawn.
        const base = cascade(css, rowStyle, bodyStyle, TEXT_SHADOW_BASE_PROPERTY as keyof CSSProperties);
        const drawn = cascade(css, rowStyle, bodyStyle, "textShadow");
        // An unfilled shape's own, under the words and their shadow: never scaled.
        const shape = cascade(css, rowStyle, bodyStyle, SHAPE_SHADOW_UNDER_TEXT_PROPERTY as keyof CSSProperties);
        shadows.push(
          (typeof base === "string" && base.trim()) || (typeof shape === "string" && shape.trim())
            ? `${ENGINE_SHADOW_BASE_MARK}${typeof base === "string" ? base.trim() : ""}${typeof shape === "string" && shape.trim() ? ENGINE_SHAPE_SHADOW_MARK + shape.trim() : ""}`
            : typeof drawn === "string" && drawn.trim() && drawn.trim() !== "none" ? drawn.trim() : "",
        );
        const spacing = cascade(css, rowStyle, bodyStyle, "letterSpacing");
        const spacingPx = spacing === "normal" ? 0 : need(cssPx(spacing, font.sizePt * PX_PER_PT), "letter spacing");
        const spaceHoldLanguage = powerPointSpaceHoldLanguage(
          run.style?.proofingLanguage ?? eastAsianRow("lang", row),
          run.style?.alternateLanguage ?? eastAsianRow("altLang", row),
        );
        return {
          text: run.text,
          font,
          ...(spacingPx ? { letterSpacingPt: hundredthPt(spacingPx) } : {}),
          ...(cascade(css, rowStyle, bodyStyle, "textTransform") === "uppercase" ? { allCaps: true }
            : cascade(css, rowStyle, bodyStyle, "fontVariant") === "small-caps" ? { smallCaps: true } : {}),
          ...(spaceHoldLanguage ? { spaceHoldLanguage } : {}),
          ...(eastAsianLines
            ? {
                lineLanguage: powerPointLineLanguage(
                  run.style?.proofingLanguage ?? eastAsianRow("lang", row),
                  run.style?.alternateLanguage ?? eastAsianRow("altLang", row),
                  eastAsianRow("koreanRules", row) === true,
                ),
              }
            : {}),
        };
      });
      rowRuns.push(displayed);
      rowShadows.push(shadows);
      // The font of the line that holds only the mark (or, in a flat body, only a break): readings row 1013.
      const emptyLine = emptyLineFonts[row.index];
      const endFont = emptyLine
        ? fontOf(runStyleCss({ fontSize: emptyLine.sizePt, ...(emptyLine.face ? { fontFamily: emptyLine.face } : {}) }, fontSizeUnit, fontAliases, autofitScale))
        : fontOf({});
      const align = need(alignOf(rowStyle.textAlign ?? bodyStyle.textAlign, rowStyle.textAlignLast ?? bodyStyle.textAlignLast), "alignment");
      // Line spacing: a unitless CSS line height is the percentage times
      // Office's single line (its autofit reduction already taken off); a
      // length is Line Spacing > Exactly.
      const lineHeight = rowStyle.lineHeight ?? bodyStyle.lineHeight ?? 1.2;
      const lineSpacing = typeof lineHeight === "number"
        ? { kind: "percent" as const, value: lineHeight / 1.2 }
        : { kind: "points" as const, value: hundredthPt(need(cssPx(lineHeight, rowFontPx), "line height")) };
      // The row's own spacing over its style's, as the drawn row stacks them:
      // a preserved diagram's label states its drawing's (`paragraphMetrics`,
      // none before its first row or after its last).
      const before = need(cssPx(row.indentCss.paddingTop ?? rowStyle.paddingTop, rowFontPx), "space before");
      const after = need(cssPx(row.indentCss.paddingBottom ?? rowStyle.paddingBottom, rowFontPx), "space after");
      // The row's own indentation over its gutter, as the row's flex box reads it.
      const indent = { ...row.gutterCss, ...pickIndent(rowStyle), ...row.indentCss };
      const start = need(cssPx(indent.paddingInlineStart, rowFontPx), "indent");
      const end = need(cssPx(indent.paddingInlineEnd, rowFontPx), "right indent");
      const textIndent = need(cssPx(indent.textIndent, rowFontPx), "first line");
      let marker: OfficeParagraphInput["marker"];
      if (row.markerText !== undefined || row.markerPicture) {
        if (row.markerFollowsText) throw new Unsupported("marker that moves with its text");
        const markerSizePx = need(cssPx(row.markerCss.fontSize ?? rowFontPx, rowFontPx), "marker size");
        const markerFont: OfficeTextFont = {
          stack: String(officeFaceOr(row.markerCss.fontFamily ?? rowStyle.fontFamily ?? bodyStyle.fontFamily ?? bodyFace, bodyFace) ?? ""),
          weight: need(weightOf(row.markerCss.fontWeight ?? rowStyle.fontWeight ?? bodyStyle.fontWeight), "marker weight"),
          italic: (row.markerCss.fontStyle ?? rowStyle.fontStyle ?? bodyStyle.fontStyle) === "italic",
          sizePt: Math.round(markerSizePx * PT_PER_PX * 100) / 100,
        };
        if (!markerFont.stack) throw new Unsupported("marker face");
        const box = row.markerBoxCss;
        const hanging = box.width !== undefined;
        const offsetPx = need(cssPx(box.marginInlineStart, markerSizePx), "marker offset");
        const boxPx = hanging ? need(cssPx(box.width, markerSizePx), "marker width") : 1.4 * markerSizePx;
        const gapPx = need(cssPx(indent.gap, rowFontPx), "marker gap");
        marker = {
          text: row.markerText ?? "",
          font: markerFont,
          ...(row.markerSymbol ? { symbol: row.markerSymbol } : {}),
          // A bullet in PowerPoint's fallback face: its width there (`powerPointBulletFace`).
          ...(row.markerFallback ? { fallback: row.markerFallback } : {}),
          // A picture marker is about as wide as it is tall (`POWERPOINT_PICTURE_BULLET_EM`).
          ...(row.markerPicture ? { widthPt: POWERPOINT_PICTURE_BULLET_EM * markerSizePx * PT_PER_PX } : {}),
          leftPt: Math.max(0, start + offsetPx) * PT_PER_PX,
          boxPt: boxPx * PT_PER_PX,
          gapPt: gapPx * PT_PER_PX,
          hanging,
        };
      }
      paragraphs.push({
        runs,
        endFont,
        // The mark's Latin face as the file states it (readings row 899), and
        // under row 1013 as a font the line that holds the mark is laid by.
        ...(row.endLatinFace ? { markLatinFace: row.endLatinFace } : {}),
        ...(windowsLineBox && row.endLatinFace
          ? { markLatinFont: fontOf({ fontFamily: runStyleCss({ fontFamily: row.endLatinFace }, fontSizeUnit, fontAliases, autofitScale).fontFamily }) }
          : {}),
        ...(row.endsInLineBreak ? { endsInLineBreak: true as const } : {}),
        ...(breakFaces[row.index]
          ? { breakLatinFont: fontOf({ fontFamily: runStyleCss({ fontFamily: powerPointWindowsLineEndFace(breakFaces[row.index]!) }, fontSizeUnit, fontAliases, autofitScale).fontFamily }) }
          : {}),
        align,
        marginLeftPt: (rightToLeft ? end : start) * PT_PER_PX,
        marginRightPt: (rightToLeft ? start : end) * PT_PER_PX,
        ...(rightToLeft ? { rightToLeft } : {}),
        indentPt: textIndent * PT_PER_PX,
        lineSpacing,
        spaceBeforePt: hundredthPt(before),
        spaceAfterPt: hundredthPt(after),
        ...(marker ? { marker } : {}),
        tabStops: tabStops.map((stop) => ({ positionPt: stop.pos * PT_PER_PX, align: "l" as const })),
        defaultTabPt:
          typeof args.defaultTabPx === "number" && args.defaultTabPx > 0 ? args.defaultTabPx * PT_PER_PX : 72,
        kinsoku: "zh-CN",
        ...(eastAsianLines
          ? {
              powerPointEastAsian: {
                hangingPunct: eastAsianRow("hangingPunct", row) !== false,
                ...(eastAsianRow("latinLnBrk", row) === true ? { latinLineBreak: true } : {}),
                ...(eastAsianRow("eaLnBrk", row) === false ? { eastAsianRules: false } : {}),
              },
            }
          : {}),
        ...(row.fontAlign ? { fontAlign: row.fontAlign } : {}),
      });
    }
    return { paragraphs, rowRuns, rowShadows };
  } catch (error) {
    if (error instanceof Unsupported) return { unsupported: error.message };
    throw error;
  }
}

/** Hebrew, Arabic and the other right-to-left letters, their presentation forms and the direction marks. */
const RIGHT_TO_LEFT = /[\u0590-\u08ff\u200f\u202b\u202e\u2067\ufb1d-\ufdff\ufe70-\ufefc]/;

function pickIndent(style: CSSProperties): CSSProperties {
  const out: CSSProperties = {};
  if (style.paddingInlineStart !== undefined) out.paddingInlineStart = style.paddingInlineStart;
  if (style.paddingInlineEnd !== undefined) out.paddingInlineEnd = style.paddingInlineEnd;
  if (style.textIndent !== undefined) out.textIndent = style.textIndent;
  if (style.gap !== undefined) out.gap = style.gap;
  return out;
}

/** Re-render when the engine's faces land; the epoch keys every layout. */
function useTextEngineEpoch(active: boolean): string {
  const [epoch, setEpoch] = useState(() => (active ? textEngineEpoch() : ""));
  useEffect(() => {
    if (!active) return;
    const update = () => setEpoch(textEngineEpoch());
    update();
    return onTextEngineChange(update);
  }, [active]);
  return epoch;
}

/** The columns a body is laid in (design px), filled to `heightPx`; `anchor`: the share of the room left that stands above the words (0 top, 0.5 middle, 1 bottom). */
export interface PresentationEngineColumns {
  readonly count: number;
  readonly gapPx: number;
  readonly heightPx: number;
  readonly rightToLeft: boolean;
  readonly anchor: number;
}

export type PresentationEngineBodyAnswer =
  | {
      readonly status: "ok";
      readonly layout: Extract<OfficeTextBodyLayout, { status: "ok" }>;
      readonly input: EngineBodyInput;
      /** A body in columns: its text area, and where in it the words are anchored. */
      readonly columns?: PresentationEngineColumns;
    }
  | { readonly status: "pending" }
  | { readonly status: "off" };

/**
 * The engine's layout of a body for this surface: `ok` to draw it line by
 * line, `pending` while its faces load (drawn the browser's way meanwhile,
 * the print waiting), `off` where the browser draws it.
 */
export function usePresentationEngineBody(args: {
  enabled: boolean;
  rows: readonly PresentationParagraphRowPlan[] | null;
  bodyStyle: CSSProperties;
  fontSizeUnit: PresentationFontSizeUnit;
  fontAliases: PresentationFontAliases;
  autofitScale: number;
  tabStops: unknown;
  defaultTabPx?: unknown;
  kerning?: unknown;
  /** `source.nativeEastAsianLines` (readings row 1001). */
  eastAsianLines?: unknown;
  /** `source.nativeLineBox` (readings row 1013). */
  lineBox?: unknown;
  /** `source.nativeMarkLines` and a flat body's text and runs (readings row 1013, {@link presentationEmptyLineFonts}). */
  markLines?: unknown;
  /** `source.nativeBreakLineFaces` (readings row 1042). */
  breakLines?: unknown;
  flatText?: string;
  flatRuns?: unknown;
  widthPx: number | null;
  wrap: boolean;
  /** Lay out whatever the surface: the lines a body being typed in should end at. */
  force?: boolean;
  /** A SmartArt diagram's label: lines step by the faces' own line height (`OfficeTextBodyInput.naturalLines`). */
  naturalLines?: boolean;
  columns?: PresentationEngineColumns | null;
}): PresentationEngineBodyAnswer {
  const surface = useContext(PresentationTextEngineSurfaceContext) || args.force === true;
  const slideNumber = useContext(PresentationSlideNumberContext);
  const active = args.enabled && surface && args.rows !== null && args.widthPx !== null && textEngineOn("slides");
  const epoch = useTextEngineEpoch(active);
  const { rows, bodyStyle, fontSizeUnit, fontAliases, autofitScale, tabStops, defaultTabPx, kerning, eastAsianLines, lineBox, markLines, breakLines, flatText, flatRuns, widthPx, wrap } = args;
  const naturalLines = args.naturalLines === true;
  const { count, gapPx, heightPx, rightToLeft, anchor } = args.columns ?? NO_COLUMNS;
  return useMemo((): PresentationEngineBodyAnswer => {
    void epoch;
    if (!surface) return { status: "off" };
    if (!active || !rows || widthPx === null) return noteEngine("off", !args.enabled ? "not a candidate" : !rows ? "no rows" : widthPx === null ? "no width" : "switched off");
    const input = presentationEngineBodyInput({ rows, bodyStyle, fontSizeUnit, fontAliases, autofitScale, slideNumber, tabStops, defaultTabPx, kerning, eastAsianLines, lineBox, markLines, breakLines, flatText, flatRuns });
    if ("unsupported" in input) return noteEngine("off", input.unsupported);
    const columns = count > 1 ? { count, gapPx, heightPx, rightToLeft, anchor } : null;
    const bodyInput = { widthPt: widthPx * PT_PER_PX, ...(columns ? { columns: { count, gapPt: gapPx * PT_PER_PX, heightPt: heightPx * PT_PER_PX, rightToLeft } } : {}), wrap, paragraphs: input.paragraphs, naturalLines, ...(presentationWindowsLineBox(lineBox) ? { windowsLineBox: true } : {}), ...(presentationBreakLinesOn(lineBox, breakLines) ? { breakLineFaces: true } : {}) };
    const layout = keptBodyLayout(bodyInput);
    if (layout.status === "pending") return noteEngine("pending", "pending");
    if (layout.status === "unsupported") return noteEngine("off", layout.reason);
    return noteEngine("ok", "laid", { status: "ok", layout, input, ...(columns ? { columns } : {}) });
  }, [surface, active, args.enabled, epoch, rows, bodyStyle, fontSizeUnit, fontAliases, autofitScale, slideNumber, tabStops, defaultTabPx, kerning, eastAsianLines, lineBox, markLines, breakLines, flatText, flatRuns, widthPx, wrap, naturalLines, count, gapPx, heightPx, rightToLeft, anchor]);
}

const NO_COLUMNS: PresentationEngineColumns = { count: 1, gapPx: 0, heightPx: 0, rightToLeft: false, anchor: 0 };

/** The size (pt) and Latin face an empty line is laid in. */
export interface PresentationEmptyLineFont {
  readonly sizePt: number;
  readonly face?: string;
}

















export function presentationEmptyLineFonts(args: {
  markLines: unknown;
  flatText?: string;
  flatRuns?: unknown;
  rowCount: number;
}): (PresentationEmptyLineFont | undefined)[] {
  const read = (value: unknown): PresentationEmptyLineFont | undefined => {
    if (!value || typeof value !== "object") return undefined;
    const raw = value as { sizePt?: unknown; face?: unknown };
    const size = raw.sizePt;
    if (typeof size !== "number" || !Number.isFinite(size) || size < 1 || size > 4000) return undefined;
    const face = typeof raw.face === "string" && raw.face.trim() ? raw.face.trim() : undefined;
    return face ? { sizePt: size, face } : { sizePt: size };
  };
  const marks = Array.isArray(args.markLines) ? args.markLines.map(read) : [];
  const out: (PresentationEmptyLineFont | undefined)[] = new Array(args.rowCount).fill(undefined);
  if (typeof args.flatText !== "string") {
    for (let index = 0; index < args.rowCount; index += 1) out[index] = marks[index];
    return out;
  }
  const rows = args.flatText.split("\n");
  if (rows.length !== args.rowCount) return out;
  const runText = (run: unknown): string =>
    run && typeof run === "object" && typeof (run as { text?: unknown }).text === "string" ? (run as { text: string }).text : "";
  // Runs that are not the text's own (a stale copy) say nothing of its breaks.
  const runs = Array.isArray(args.flatRuns) && args.flatRuns.map(runText).join("") === args.flatText ? args.flatRuns : [];
  // The style of the run that holds the text's character at `offset`.
  const styleAt = (offset: number): { fontSize?: unknown; fontFamily?: unknown } | undefined => {
    let start = 0;
    for (const run of runs) {
      const text = runText(run);
      if (offset >= start && offset < start + text.length) {
        const style = (run as { style?: unknown }).style;
        return style && typeof style === "object" ? (style as { fontSize?: unknown; fontFamily?: unknown }) : undefined;
      }
      start += text.length;
    }
    return undefined;
  };
  let offset = 0;
  rows.forEach((row, index) => {
    const breakAt = offset + row.length;
    if (index === rows.length - 1) {
      if (row === "" && index > 0) out[index] = marks[0];
    } else if (row === "") {
      const style = styleAt(breakAt);
      out[index] = read({ sizePt: style?.fontSize, face: style?.fontFamily });
    }
    offset = breakAt + 1;
  });
  return out;
}

/**
 * Readings row 1042: per planned row of a flat body (one paragraph, its line
 * breaks split into rows), the Latin face of the break a row WITH words ends
 * at -- the run that holds its "\n", the break's own `a:rPr` as read --, else
 * undefined (the last row, which holds the mark; an empty row, whose line is
 * its break's alone: {@link presentationEmptyLineFonts}). The engine lays such
 * a row's line with it beside its words' faces (office-truth/probes/
 * tp-markface: a break stating only its size, under a Calibri theme, set Arial
 * words' line 0.9425 em under its top, the text box's as the table cell's). A
 * paragraph's own rows reach the engine with their breaks' runs.
 */
export function presentationBreakLineFaces(args: { flatText?: string; flatRuns?: unknown; rowCount: number }): (string | undefined)[] {
  const out: (string | undefined)[] = new Array(args.rowCount).fill(undefined);
  if (typeof args.flatText !== "string") return out;
  const rows = args.flatText.split("\n");
  if (rows.length !== args.rowCount) return out;
  const runText = (run: unknown): string =>
    run && typeof run === "object" && typeof (run as { text?: unknown }).text === "string" ? (run as { text: string }).text : "";
  // Runs that are not the text's own (a stale copy) say nothing of its breaks.
  if (!Array.isArray(args.flatRuns) || args.flatRuns.map(runText).join("") !== args.flatText) return out;
  const faceAt = (offset: number): string | undefined => {
    let start = 0;
    for (const run of args.flatRuns as unknown[]) {
      const text = runText(run);
      if (offset >= start && offset < start + text.length) {
        const face = (run as { style?: { fontFamily?: unknown } }).style?.fontFamily;
        return typeof face === "string" && face.trim() ? face.trim() : undefined;
      }
      start += text.length;
    }
    return undefined;
  };
  let offset = 0;
  rows.forEach((row, index) => {
    const breakAt = offset + row.length;
    if (index < rows.length - 1 && row !== "") out[index] = faceAt(breakAt);
    offset = breakAt + 1;
  });
  return out;
}

/** Whether a body's receipts say its lines that end at line breaks are laid with the breaks' faces (readings row 1042, under row 1013). */
export function presentationBreakLinesOn(lineBox: unknown, breakLines: unknown): boolean {
  return presentationWindowsLineBox(lineBox) && breakLines === 1042;
}

/** Whether a body's receipt says its lines stand as PowerPoint for Windows stands them (readings row 1013). */
export function presentationWindowsLineBox(value: unknown): boolean {
  return value === 1013;
}

/**
 * Where each row's lines after its first start, as offsets in the row's text
 * (`ENGINE_LINE_STARTS_ATTRIBUTE`): the browser's rows of a body being typed
 * in are fitted to end their lines there (`powerpoint-line-fit-dom`).
 */
export function presentationEngineLineStarts(answer: Extract<PresentationEngineBodyAnswer, { status: "ok" }>): string[] {
  return answer.layout.paragraphs.map((paragraph, rowIndex) => {
    const runs = answer.input.rowRuns[rowIndex] ?? [];
    const runStarts: number[] = [];
    let total = 0;
    for (const run of runs) {
      runStarts.push(total);
      total += run.text.length;
    }
    return paragraph.lines
      .slice(1)
      .map((line) => line.segments[0])
      .filter((segment): segment is NonNullable<typeof segment> => Boolean(segment))
      .map((segment) => (runStarts[segment.run] ?? 0) + segment.start)
      .join(",");
  });
}

/**
 * What the engine answered for the bodies of this page, by reason
 * (`window.__mraiSlidesEngine`): the probes read it to see which bodies are
 * still drawn the browser's way, and why.
 */








const keptBodies = new Map<string, OfficeTextBodyLayout>();
function keptBodyLayout(input: Parameters<typeof layoutOfficeTextBody>[0]): OfficeTextBodyLayout {
  const key = `${textEngineEpoch()}\u0000${bodyKeyHash(JSON.stringify(input))}`;
  const hit = keptBodies.get(key);
  if (hit) {
    touchLayout(hit);
    noteBodyHit();
    return hit;
  }
  const laidAt = typeof performance === "undefined" ? 0 : performance.now();
  const layout = layoutOfficeTextBody(input, pageOfficeTextMeasurer);
  noteBodyLayout(laidAt);
  if (layout.status === "ok") {
    let glyphs = 1;
    for (const paragraph of layout.paragraphs) for (const line of paragraph.lines) for (const segment of line.segments) glyphs += segment.glyphs.length;
    keptBodies.set(key, layout);
    keepLayout(layout, glyphs, () => keptBodies.delete(key));
  }
  return layout;
}

/** FNV-1a 32-bit over a string's UTF-16 units, with its length: a content key, not a secret. */
function bodyKeyHash(text: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return `${text.length.toString(36)}.${hash.toString(36)}`;
}

/** A body laid out: count and ms, and the kept layouts used (`window.__mraiSlidesEngineBodies`, the probes' view of where a flip's time goes). */
function bodyTally(): { count: number; ms: number; maxMs: number; hits: number } | null {
  if (typeof window === "undefined") return null;
  return ((window as unknown as { __mraiSlidesEngineBodies?: { count: number; ms: number; maxMs: number; hits: number } }).__mraiSlidesEngineBodies ??= { count: 0, ms: 0, maxMs: 0, hits: 0 });
}
function noteBodyHit(): void {
  const seen = bodyTally();
  if (seen) seen.hits += 1;
}
function noteBodyLayout(started: number): void {
  const seen = bodyTally();
  if (!seen || typeof performance === "undefined") return;
  const ms = performance.now() - started;
  seen.count += 1;
  seen.ms += ms;
  seen.maxMs = Math.max(seen.maxMs, ms);
}

function noteEngine(status: "ok" | "pending" | "off", reason: string, answer?: PresentationEngineBodyAnswer): PresentationEngineBodyAnswer {
  if (typeof window !== "undefined") {
    const tally = ((window as unknown as { __mraiSlidesEngine?: Record<string, number> }).__mraiSlidesEngine ??= {});
    const key = `${status}: ${reason.slice(0, 80)}`;
    tally[key] = (tally[key] ?? 0) + 1;
  }
  return answer ?? ({ status } as PresentationEngineBodyAnswer);
}

/**
 * A run's look as SVG text paints it, from the CSS the browser-flowed drawing
 * gives it: its colour as the fill, its face, size, weight, slant and lines.
 * Its spacing is not: every grapheme stands at the engine's own position.
 */
export function svgTextPaint(css: CSSProperties, colorOverride: string | undefined): CSSProperties {
  const out: CSSProperties = {
    fontFamily: css.fontFamily,
    fontSize: css.fontSize,
    fontWeight: css.fontWeight,
    fontStyle: css.fontStyle,
    textDecoration: css.textDecoration,
    textDecorationStyle: css.textDecorationStyle,
  };
  // A run's colour seen through (readings row 1052) is its rgb at the exact
  // opacity (`officeTextSvgFill`): a colour's own alpha prints to 8 bits.
  const seen = colorOverride === undefined ? officeTextSvgFill(css) : {};
  const color = colorOverride ?? seen.fill ?? css.color;
  if (color !== undefined) out.fill = color as CSSProperties["fill"];
  if (seen.fillOpacity !== undefined) out.fillOpacity = seen.fillOpacity;
  const outline = outlineOf(css);
  if (outline) {
    // SVG text takes no -webkit-text-stroke: Office's outline as SVG's
    // stroke, centred and round over the fill (the glyphs' merged outlines
    // replace it where they are kept: PresentationEngineLine).
    out.stroke = outline.color;
    out.strokeWidth = `${outline.widthPt}pt`;
    // Its join, cap and dash as Office states them (round, solid if none).
    out.strokeLinejoin = outline.stroke.join;
    if (outline.stroke.join === "miter") out.strokeMiterlimit = outline.stroke.miterLimit;
    out.strokeLinecap = outline.stroke.dash ? outline.stroke.cap : "round";
    if (outline.stroke.dash) out.strokeDasharray = outline.stroke.dash.map((length) => `${length * outline.widthPt}pt`).join(" ");
    out.paintOrder = "normal";
  } else if (css.WebkitTextStroke) out.WebkitTextStroke = css.WebkitTextStroke;
  return out;
}

/**
 * The faux-bold stroke of a run the engine measured in a bold it synthesizes
 * (no declared face of the weight: Calibri Light, Open Sans SemiBold, 宋体,
 * Franklin Gothic Demi b="1"): PowerPoint draws such a bold as the regular
 * stroked in its fill, 1/35 em wide (POWERPOINT_FAUX_BOLD_STROKE_EM), so the
 * run is stroked so in every browser and the browser's own synthesis is off --
 * it drew none in Chrome on macOS, and none in WebKit where the stand-in's file
 * is already semibold (the Franklin Gothic Demi clone), so kickoff's bold
 * titles printed in the plain Demi. Empty for any other run.
 */
export function engineFauxBoldPaint(
  measured: { readonly stack: string; readonly weight: number; readonly italic: boolean },
  codePoint: number,
  fill: CSSProperties["fill"] | undefined,
): CSSProperties {
  if (measured.weight < 600) return {};
  const face = resolveFace(splitFamilyList(measured.stack), measured.weight, measured.italic, codePoint, true);
  if (typeof face !== "object" || !face.syntheticBold) return {};
  return {
    stroke: (fill ?? "currentColor") as CSSProperties["stroke"],
    strokeWidth: POWERPOINT_FAUX_BOLD_STROKE_WIDTH,
    strokeLinejoin: "round",
    fontSynthesisWeight: "none",
  };
}

/** A run's Office outline as its CSS states it (office-text-outline-css.ts). */
function outlineOf(css: CSSProperties): { color: string; widthPt: number; stroke: OfficeTextOutlineStroke } | null {
  const record = css as Record<string, unknown>;
  const color = record[OFFICE_TEXT_OUTLINE_COLOR];
  const widthPt = Number(record[OFFICE_TEXT_OUTLINE_WIDTH]);
  const mark = (key: string) => (typeof record[key] === "string" ? record[key] as string : "");
  return typeof color === "string" && /^#[0-9a-f]{6}(?:[0-9a-f]{2})?$/i.test(color) && widthPt > 0
    ? { color, widthPt, stroke: officeTextOutlineStrokeOfMarks(mark(OFFICE_TEXT_OUTLINE_JOIN), mark(OFFICE_TEXT_OUTLINE_DASH)) }
    : null;
}

const SVG_TEXT_STYLE: CSSProperties = {
  whiteSpace: "pre",
  fontKerning: "none",
  fontVariantLigatures: "none",
  letterSpacing: 0,
  wordSpacing: 0,
};















export const ENGINE_SVG_STYLE: CSSProperties = {
  position: "absolute",
  left: 0,
  top: 0,
  width: "100%",
  height: "100%",
  overflow: "visible",
  direction: "ltr",
};

/**
 * The engine's `<svg>` root, its drawing in an inner group that takes back the
 * fraction of a pixel the browser's snap of the root would take from it
 * (`snapEngineSvgRoot`): the words on screen and in print where the engine
 * laid them.
 */
/** Consecutive list items as one list (`role="list"`), a deeper level's items a list inside the item before them
 * (PowerPoint's L > LI > LBody > L), the other rows as they are (print only). Nesting `g`s draws the same. */
export function presentationPrintListGroups(
  nodes: readonly ReactElement[],
  roles: readonly string[],
  levels: readonly number[],
): ReactElement[] {
  interface Item { node: ReactElement; nested: List | null }
  interface List { level: number; items: Item[] }
  const render = (list: List, key: string): ReactElement => (
    <g key={key} role="list">
      {list.items.map((item, index) =>
        item.nested
          ? cloneElement(item.node, undefined, ...Children.toArray((item.node.props as { children?: ReactNode }).children), render(item.nested, `${key}-${index}`))
          : item.node,
      )}
    </g>
  );
  const out: ReactElement[] = [];
  let stack: List[] = [];
  const close = () => {
    if (stack.length) out.push(render(stack[0], `list-${out.length}`));
    stack = [];
  };
  nodes.forEach((node, index) => {
    if (roles[index] !== "listitem") {
      close();
      out.push(node);
      return;
    }
    const level = levels[index] ?? 0;
    if (!stack.length) stack = [{ level, items: [] }];
    while (stack.length > 1 && level < stack[stack.length - 1].level) stack.pop();
    let top = stack[stack.length - 1];
    if (level > top.level && top.items.length) {
      const parent = top.items[top.items.length - 1];
      parent.nested = parent.nested ?? { level, items: [] };
      top = parent.nested;
      stack.push(top);
    }
    top.items.push({ node, nested: null });
  });
  close();
  return out;
}

export function EngineSvgRoot({ children, testId, semanticRoot = false }: { children: ReactNode; testId?: string;
  /** Print: the svg is no element of its own, its rows are the text box's (`role="none"`). */
  semanticRoot?: boolean }): ReactElement {
  const svgRef = useRef<SVGSVGElement>(null);
  const groupRef = useRef<SVGGElement>(null);
  // Every draw: its words or its place may have moved.
  useLayoutEffect(() => {
    if (svgRef.current && groupRef.current) return snapEngineSvgRoot(svgRef.current, groupRef.current);
  });
  return (
    <svg ref={svgRef} data-testid={testId} style={ENGINE_SVG_STYLE} {...(semanticRoot ? { role: "none" } : {})}>
      <g ref={groupRef} data-engine-snap="">{children}</g>
    </svg>
  );
}









export function presentationEngineMarkerPaint(
  rowStyle: CSSProperties,
  markerCss: CSSProperties,
  colorOverride: string | undefined,
  measured: OfficeTextFont | undefined,
): CSSProperties {
  const paint = svgTextPaint({ ...rowStyle, ...markerCss }, colorOverride ?? (markerCss.color as string | undefined));
  return measured ? { ...paint, fontSize: px(measured.sizePt) } : paint;
}

/** Positions in CSS px, at most 1/1000 px apart from the engine's. */
function px(points: number): number {
  return Math.round(points * PX_PER_PT * 1000) / 1000;
}

/**
 * The body drawn from an `ok` layout, as SVG text: each run's stretch of
 * each line a `tspan` whose every grapheme stands at the engine's position
 * on the line's baseline -- PowerPoint's 1/8 pt advances, its kerning and
 * its justification, whatever advances the platform's text stack would
 * have used (Chromium on Linux rounds each to a whole pixel: up to 0.37 pt
 * a glyph). The marker of a row stands on its first line.
 */
type EngineLaidLine = Extract<OfficeTextBodyLayout, { status: "ok" }>["paragraphs"][number]["lines"][number];

/** A style object's contents as a string, once per object (styles are not changed in place). */
const styleKeys = new WeakMap<object, string>();
function styleKey(style: unknown): string {
  if (!style || typeof style !== "object") return "";
  let key = styleKeys.get(style);
  if (key === undefined) {
    key = JSON.stringify(style) ?? "";
    styleKeys.set(style, key);
  }
  return key;
}

/**
 * Everything one line's drawing is made of: where it stands, and each of its
 * stretches' run, look, face and glyph positions. Two lines with one
 * signature (and one body style) draw the same elements.
 */
function engineLineSignature(
  line: EngineLaidLine,
  runs: readonly TextRun[],
  runInputs: readonly OfficeTextRunInput[],
  shadows: readonly string[],
): string {
  let out = `${line.baseline}|${line.top}|${line.bottom}`;
  for (const segment of line.segments) {
    if (segment.tab) continue;
    const run = runs[segment.run];
    if (!run) continue;
    const input = runInputs[segment.run];
    const font = input?.font;
    out += `\u0001${segment.run}|${segment.x}|${segment.width}|${styleKey(run.style)}|${font ? `${font.stack}|${font.sizePt}|${font.weight}|${font.italic ? 1 : 0}` : ""}|${input?.allCaps ? 1 : 0}|${scriptShiftPt.get(run) ?? ""}|${segment.baseline ?? ""}|${shadows[segment.run] ?? ""}|`;
    for (const glyph of segment.glyphs) out += `${glyph.text}\u0002${glyph.x}\u0003`;
  }
  return out;
}

interface EngineDrawingParts {
  readonly rows: readonly PresentationParagraphRowPlan[];
  /** Per row, per line: `engineLineSignature`. */
  readonly lines: readonly (readonly string[])[];
  /** Per row: its own look (style, marker) and whether it has runs. */
  readonly rowKeys: readonly string[];
  /** The whole drawing, its hit map (each row's run lengths) and its height. */
  readonly whole: string;
}

/** An answer's drawing, read once per answer and rows (answers are not changed once made). */
const drawingParts = new WeakMap<object, EngineDrawingParts>();
function engineDrawingParts(
  answer: Extract<PresentationEngineBodyAnswer, { status: "ok" }>,
  rows: readonly PresentationParagraphRowPlan[],
): EngineDrawingParts {
  const known = drawingParts.get(answer);
  if (known && known.rows === rows) return known;
  const { layout, input } = answer;
  const lines: string[][] = [];
  const rowKeys: string[] = [];
  let whole = `${layout.height}`;
  layout.paragraphs.forEach((paragraph, rowIndex) => {
    const row = rows[rowIndex];
    const runs = input.rowRuns[rowIndex] ?? [];
    const runInputs = input.paragraphs[rowIndex]?.runs ?? [];
    const rowKey = row
      ? `${row.runs ? 1 : 0}|${styleKey(row.rowTextStyle)}|${styleKey(row.markerCss)}|${row.markerText ?? ""}|${row.markerPicture ?? ""}`
      : "-";
    rowKeys.push(rowKey);
    const signatures = paragraph.lines.map((line) => engineLineSignature(line, runs, runInputs, input.rowShadows?.[rowIndex] ?? []));
    lines.push(signatures);
    whole += `\u0004${rowKey}|${paragraph.marker ? paragraph.marker.x : ""}|${runs.map((run) => run.text.length).join(",")}\u0005${signatures.join("\u0006")}`;
  });
  const parts = { rows, lines, rowKeys, whole };
  drawingParts.set(answer, parts);
  return parts;
}

/**
 * Whether two answers draw one body the same: the same elements, the same
 * hit map. A body being typed in keeps the drawing it made for the letters
 * when the window then lays the same letters out (`PresentationEngineEditLayer`).
 */
export function presentationEngineDrawsSame(
  a: Extract<PresentationEngineBodyAnswer, { status: "ok" }>,
  aRows: readonly PresentationParagraphRowPlan[],
  b: Extract<PresentationEngineBodyAnswer, { status: "ok" }>,
  bRows: readonly PresentationParagraphRowPlan[],
): boolean {
  if (a === b && aRows === bRows) return true;
  return engineDrawingParts(a, aRows).whole === engineDrawingParts(b, bRows).whole;
}

/** The line's last segment that holds more than spaces (U+0020), and where its last such character ends, pt. */
export function lineWordsEnd(line: OfficeLaidLine): { lastWorded: number; wordsEnd: number } {
  for (let index = line.segments.length - 1; index >= 0; index -= 1) {
    const segment = line.segments[index]!;
    const end = segment.x + segment.width;
    if (segment.tab) return { lastWorded: index, wordsEnd: end };
    const glyphs = segment.glyphs.filter((glyph) => glyph.text !== "\n");
    let last = glyphs.length - 1;
    while (last >= 0 && !/[^ ]/.test(glyphs[last]!.text)) last -= 1;
    // Right-to-left words run the other way: their spaces end at the left, and the whole stretch keeps its line.
    if (last >= 0) return { lastWorded: index, wordsEnd: glyphs[last + 1] && glyphs[last + 1]!.x > glyphs[last]!.x ? glyphs[last + 1]!.x : end };
  }
  return { lastWorded: line.segments.length, wordsEnd: 0 };
}

/** A stretch of a line under one text shadow ("" none): its spans, outline fills and bands, underlines and x extent (pt). */
interface EngineLineChunk {
  readonly shadow: string;
  readonly spans: ReactElement[];
  readonly fills: ReactElement[];
  readonly bands: ReactElement[];
  readonly underlines: { x0: number; x1: number; top: number; height: number; color: string }[];
  x0: number;
  x1: number;
}

interface EngineLineProps {
  readonly signature: string;
  readonly rowKey: string;
  readonly line: EngineLaidLine;
  readonly lineIndex: number;
  readonly row: PresentationParagraphRowPlan | undefined;
  readonly runs: readonly TextRun[];
  readonly runInputs: readonly OfficeTextRunInput[];
  /** Each run's CSS text shadow ("" for none: `EngineBodyInput.rowShadows`). */
  readonly shadows: readonly string[];
  readonly fontSizeUnit: PresentationFontSizeUnit;
  readonly fontAliases: PresentationFontAliases;
  readonly autofitScale: number;
  readonly colorOverride: string | undefined;
}







const PresentationEngineLine = memo(
  function PresentationEngineLine({ line, lineIndex, row, runs, runInputs, shadows, fontSizeUnit, fontAliases, autofitScale, colorOverride }: EngineLineProps) {
    // Drawn again when glyph outlines a run's outline waits on come.
    useSyncExternalStore(subscribeOfficeTextOutlineGlyphs, officeTextOutlineGlyphsEpoch, officeTextOutlineGlyphsEpoch);
    const linkSurface = useContext(PresentationEngineLinkSurfaceContext);
    const links = useContext(PresentationEngineLinksContext);
    // Print: a run in another language than the deck's states it, kept by the PDF's structure as a Span /Lang.
    const printSemantics = useContext(PresentationPrintSemanticsContext);
    const shadowId = useId().replace(/[^A-Za-z0-9_-]/g, "");
    const rowStyle = row?.rowTextStyle ?? {};
    const rowPaint = svgTextPaint(rowStyle, colorOverride ?? (rowStyle.color as string | undefined));
    // Highlights, each under the shadow of its stretch: PowerPoint casts a
    // run's text shadow from its highlight box too, under the box, the words'
    
    
    const highlightRects: { readonly shadow: string; readonly rect: ReactElement; readonly x0: number; readonly x1: number }[] = [];
    // The line's stretches in order, cut where the text shadow changes: each
    // piece its own text element (every glyph keeps its own x, so the cut
    // moves nothing), drawn under its shadow copy when it casts one.
    const chunks: EngineLineChunk[] = [];
    let bands: ReactElement[] = [];
    let fills: ReactElement[] = [];
    let spans: ReactElement[] = [];
    let underlines: EngineLineChunk["underlines"] = [];
    // Text alignment Top stands runs on baselines of their own: then every
    // stretch states its y (a tspan's y holds for the stretches after it).
    const ownBaselines = line.segments.some((segment) => segment.baseline !== undefined);
    // An underline ends with the line's last word: the spaces after it, where the line wraps or the paragraph ends, have
    
    const { lastWorded, wordsEnd } = lineWordsEnd(line);
    line.segments.forEach((segment, segmentIndex) => {
      const segmentBaseline = segment.baseline ?? line.baseline;
      const segmentY = ownBaselines ? px(segmentBaseline) : undefined;
      if (segment.tab) return;
      const run = runs[segment.run];
      if (!run) return;
      const shadow = shadows[segment.run] ?? "";
      let chunk = chunks[chunks.length - 1];
      if (!chunk || chunk.shadow !== shadow) {
        chunk = { shadow, spans: [], fills: [], bands: [], underlines: [], x0: segment.x, x1: segment.x + segment.width };
        chunks.push(chunk);
        ({ spans, fills, bands, underlines } = chunk);
      }
      chunk.x0 = Math.min(chunk.x0, segment.x);
      chunk.x1 = Math.max(chunk.x1, segment.x + segment.width);
      const caps = runInputs[segment.run]?.allCaps === true;
      const css = row?.runs ? runStyleCss(run.style, fontSizeUnit, fontAliases, autofitScale) : {};
      // Drawn in exactly the face, size, weight and slant the engine measured.
      const runFont = runInputs[segment.run]?.font;
      const measured = runFont && segment.small ? { ...runFont, sizePt: runFont.sizePt * SMALL_CAPITAL_SHARE } : runFont;
      const paint: CSSProperties = {
        ...svgTextPaint(css, colorOverride),
        ...(scriptShiftPt.has(run) ? { baselineShift: px(scriptShiftPt.get(run)!) } : {}),
        ...(measured
          ? { fontFamily: measured.stack, fontSize: px(measured.sizePt), fontWeight: measured.weight, fontStyle: measured.italic ? "italic" : "normal" }
          : {}),
      };
      // A single underline in whole points from the Office face's own
      // metrics, as PowerPoint draws it (lib/text-engine/office-underline.ts).
      const decoration = typeof paint.textDecoration === "string" ? paint.textDecoration : "";
      const underline =
        runFont && /\bunderline\b/.test(decoration) && (paint.textDecorationStyle === undefined || paint.textDecorationStyle === "solid")
          ? officeUnderline(runFont.stack, runFont.weight, runFont.italic, runFont.sizePt)
          : null;
      if (underline) {
        paint.textDecoration = decoration.replace(/\bunderline\b/, "").trim() || "none";
        // A colour seen through draws its underline seen through too (its `#rrggbbaa`).
        const color = paint.fillOpacity !== undefined && typeof css.color === "string" ? css.color : String(paint.fill ?? rowPaint.fill ?? "currentColor");
        const top = segmentBaseline + underline.topPt - (scriptShiftPt.get(run) ?? 0);
        const last = underlines[underlines.length - 1];
        const until = segmentIndex < lastWorded ? segment.x + segment.width : segmentIndex === lastWorded ? wordsEnd : segment.x;
        if (last && last.color === color && last.top === top && last.height === underline.thicknessPt && Math.abs(last.x1 - segment.x) < 0.5) {
          last.x1 = Math.max(last.x1, until);
        } else if (until > segment.x) {
          underlines.push({ x0: segment.x, x1: until, top, height: underline.thicknessPt, color });
        }
      }
      const highlight = typeof run.style?.highlight === "string" ? run.style.highlight : undefined;
      if (highlight) {
        highlightRects.push({
          shadow,
          x0: segment.x,
          x1: segment.x + segment.width,
          rect: <rect key={`h${segmentIndex}`} x={px(segment.x)} y={px(line.top)} width={px(segment.width)} height={px(line.bottom - line.top)} fill={highlight} />,
        });
      }
      const glyphs = segment.glyphs.filter((glyph) => glyph.text !== "\n");
      const shown = (text: string) => (caps ? text.toUpperCase() : text);
      // A bold the engine measured as synthesized (no declared face of the
      // weight: Calibri Light, Open Sans SemiBold, 宋体, Franklin Gothic Demi
      // b="1"): PowerPoint's 1/35 em stroke in the fill, the browser's own
      // synthesis off (engineFauxBoldPaint).
      const firstCode = glyphs.find((glyph) => glyph.text.trim())?.text.codePointAt(0);
      if (measured && paint.stroke === undefined && firstCode !== undefined) {
        Object.assign(paint, engineFauxBoldPaint(measured, firstCode, paint.fill ?? rowPaint.fill));
        // Its stroke as see-through as its fill.
        if (paint.stroke !== undefined && paint.fillOpacity !== undefined) paint.strokeOpacity = paint.fillOpacity;
      }
      // Office's outline: one stroke along each glyph's merged outline,
      // centred and round, over the fill, at the engine's own positions;
      // the text's SVG stroke stands in until every glyph's is kept.
      const outline = outlineOf(css);
      if (outline && measured) {
        const sizePx = px(measured.sizePt);
        const placed = glyphs.map((glyph) =>
          glyph.text.trim() ? officeTextOutlineGlyph(shown(glyph.text), measured.stack, measured.weight, measured.italic, sizePx) : "space" as const);
        if (placed.every((glyph) => glyph !== null && glyph !== "pending")) {
          const baseline = px(segmentBaseline - (scriptShiftPt.get(run) ?? 0));
          // Where an installed font draws the words (not the file the band
          // is read from), they are filled from the band's outlines too, and
          // the text's own fill is see-through.
          const fill = placed.some((glyph) => glyph !== "space" && glyph.installed) && typeof (paint.fill ?? rowPaint.fill) === "string" ? String(paint.fill ?? rowPaint.fill) : null;
          placed.forEach((glyph, glyphIndex) => {
            if (glyph === "space" || !glyph.d) return;
            const x = px(glyphs[glyphIndex].x);
            const s = glyph.scale;
            const transform = `matrix(${s} 0 ${glyph.skew * s} ${-s} ${x} ${baseline})`;
            if (fill) fills.push(<path key={`f${segmentIndex}-${glyphIndex}`} d={glyph.d} transform={transform} fill={fill} />);
            bands.push(
              <path key={`o${segmentIndex}-${glyphIndex}`} d={glyph.d} transform={transform}
                fill="none" stroke={outline.color} strokeWidth={(outline.widthPt * PX_PER_PT) / s}
                strokeLinejoin={outline.stroke.join} strokeMiterlimit={outline.stroke.join === "miter" ? outline.stroke.miterLimit : undefined}
                strokeLinecap={outline.stroke.dash ? outline.stroke.cap : "round"}
                strokeDasharray={outline.stroke.dash ? outline.stroke.dash.map((length) => (length * outline.widthPt * PX_PER_PT) / s).join(" ") : undefined} />,
            );
          });
          paint.stroke = "none";
          if (fill) paint.fill = "transparent";
        }
      }
      const segmentSpans: ReactElement[] = [];
      const runLanguage = (run.style as { proofingLanguage?: unknown } | undefined)?.proofingLanguage;
      const langProps =
        printSemantics && primaryLanguage(runLanguage) && primaryLanguage(runLanguage) !== (printSemantics.language ?? "")
          ? { lang: runLanguage as string }
          : {};
      if (glyphs.every((glyph) => shown(glyph.text).length === 1)) {
        segmentSpans.push(
          <tspan key={segmentIndex} data-run-index={segment.run} x={glyphs.map((glyph) => px(glyph.x)).join(" ")} y={segmentY} style={paint}>
            {glyphs.map((glyph) => shown(glyph.text)).join("")}
          </tspan>,
        );
      } else {
        glyphs.forEach((glyph, glyphIndex) => {
          segmentSpans.push(
            <tspan key={`${segmentIndex}-${glyphIndex}`} data-run-index={segment.run} x={px(glyph.x)} y={segmentY} style={paint}>
              {shown(glyph.text)}
            </tspan>,
          );
        });
      }
      // Print: a run in another language is one element stating it -- Chromium's tagged PDF gives /Lang only to an
      
      const worded: ReactElement[] = "lang" in langProps
        ? [<tspan key={`l${segmentIndex}`} role="group" lang={langProps.lang}>{segmentSpans}</tspan>]
        : segmentSpans;
      // A run's hyperlink: its stretch inside the link (TRIAGE 181: the show's links, the print's PDF links).
      const link = engineRunLink(run, links, linkSurface);
      if (link) spans.push(<EngineRunLinkAnchor key={`a${segmentIndex}`} link={link}>{worded}</EngineRunLinkAnchor>);
      else spans.push(...worded);
    });
    if (!chunks.some((chunk) => chunk.spans.length)) return null;
    const textStyle = { ...SVG_TEXT_STYLE, ...rowPaint };
    // Consecutive highlights under one shadow, drawn (and cast) together.
    const highlightPieces: { shadow: string; rects: ReactElement[]; x0: number; x1: number }[] = [];
    for (const { shadow, rect, x0, x1 } of highlightRects) {
      const last = highlightPieces[highlightPieces.length - 1];
      if (last && last.shadow === shadow) {
        last.rects.push(rect);
        last.x1 = Math.max(last.x1, x1);
      } else highlightPieces.push({ shadow, rects: [rect], x0, x1 });
    }
    // A drawing under its shadow: the same elements again (`<use>`, no
    // second copy of the words in the page's text) through an SVG drop
    // shadow -- `drop-shadow()`'s offset, blur (a Gaussian of half the
    // radius) and colour, `presentationTextShadowCss`'s own -- under the
    // drawing, which stays unfiltered: a CSS filter on the words themselves
    // makes Chrome print them as a picture, no text left in the PDF.
    // PowerPoint scales a text shadow by the largest drawn size on its line
    // (`powerPointTextShadowScale`): every run of the line casts at that size.
    const lineSizePt = Math.max(0, ...line.segments.map((segment) => (segment.tab ? 0 : runInputs[segment.run]?.font.sizePt ?? 0)));
    const castShadow = (shadow: string, key: string, x0: number, x1: number, drawing: ReactElement): ReactElement => {
      const modelled = shadow.startsWith(ENGINE_SHADOW_BASE_MARK);
      const [words, shape] = modelled ? shadow.slice(ENGINE_SHADOW_BASE_MARK.length).split(ENGINE_SHAPE_SHADOW_MARK) : [shadow];
      const cast = withShapeShadowUnder(
        cssTextShadowParts(words).map((parts) => (modelled && lineSizePt > 0 ? powerPointTextShadowParts(parts, lineSizePt) : parts)),
        cssTextShadowParts(shape)[0],
      );
      if (!cast.length) return <Fragment key={key}>{drawing}</Fragment>;
      const group = `${shadowId}-${key}`;
      const filter = `${shadowId}-${key}-shadow`;
      // The filter's region, in the line's own space: the stretch's box grown
      // by each shadow's offset and three deviations of its blur, and by half
      // the line for strokes and underlines below the line box.
      const reach = Math.max(...cast.map((parts) => Math.abs(parts.x) + Math.abs(parts.y) + 1.5 * parts.blur)) + px(line.bottom - line.top) / 2 + 2;
      return (
        <Fragment key={key}>
          <filter id={filter} filterUnits="userSpaceOnUse" colorInterpolationFilters="sRGB"
            x={px(x0) - reach} y={px(line.top) - reach} width={px(x1 - x0) + 2 * reach} height={px(line.bottom - line.top) + 2 * reach}>
            {cast.map((parts, index) => (
              <Fragment key={index}>
                <feGaussianBlur in="SourceAlpha" stdDeviation={parts.blur / 2} result={`b${index}`} />
                <feOffset in={`b${index}`} dx={parts.x} dy={parts.y} result={`o${index}`} />
                <feFlood floodColor={parts.color} result={`c${index}`} />
                <feComposite in={`c${index}`} in2={`o${index}`} operator="in" result={`s${index}`} />
              </Fragment>
            ))}
            {/* CSS draws a text-shadow list's first shadow on top. */}
            <feMerge>{cast.map((_parts, index) => <feMergeNode key={index} in={`s${cast.length - 1 - index}`} />)}</feMerge>
          </filter>
          <use
            href={`#${group}`}
            filter={`url(#${filter})`}
            aria-hidden="true"
            data-presentation-selection-ignore="true"
            data-testid="presentation-engine-text-shadow"
            style={{ pointerEvents: "none" }}
          />
          <g id={group}>{drawing}</g>
        </Fragment>
      );
    };
    return (
      <g data-testid="presentation-engine-line" data-engine-line={lineIndex}>
        {highlightPieces.map((piece, pieceIndex) => castShadow(piece.shadow, `h${pieceIndex}`, piece.x0, piece.x1, <>{piece.rects}</>))}
        {chunks.map((chunk, chunkIndex) => {
          const drawing = (
            <>
              <text y={px(line.baseline)} style={textStyle}>
                {chunk.spans}
              </text>
              {chunk.fills.length ? <g aria-hidden="true" data-office-text-outline-fill="">{chunk.fills}</g> : null}
              {chunk.bands.length ? <g aria-hidden="true" data-office-text-outline-band="">{chunk.bands}</g> : null}
              {chunk.underlines.map((rule, index) => (
                // PowerPoint's underline is whole points long too.
                <rect key={`u${index}`} data-testid="presentation-engine-underline" x={px(rule.x0)} y={px(rule.top)} width={px(Math.max(1, Math.round(rule.x1 - rule.x0)))} height={px(rule.height)} fill={rule.color} />
              ))}
            </>
          );
          return castShadow(chunk.shadow, `t${chunkIndex}`, chunk.x0, chunk.x1, drawing);
        })}
      </g>
    );
  },
  (a, b) =>
    a.signature === b.signature &&
    a.rowKey === b.rowKey &&
    a.lineIndex === b.lineIndex &&
    a.fontSizeUnit === b.fontSizeUnit &&
    a.fontAliases === b.fontAliases &&
    a.autofitScale === b.autofitScale &&
    a.colorOverride === b.colorOverride,
);

/**
 * The body drawn from an `ok` layout, as SVG text: each run's stretch of
 * each line a `tspan` whose every grapheme stands at the engine's position
 * on the line's baseline -- PowerPoint's 1/8 pt advances, its kerning and
 * its justification, whatever advances the platform's text stack would
 * have used (Chromium on Linux rounds each to a whole pixel: up to 0.37 pt
 * a glyph). The marker of a row stands on its first line.
 */
export function PresentationEngineTextBody({
  answer,
  rows,
  fontSizeUnit,
  fontAliases,
  autofitScale,
  colorOverride,
  overlay = false,
  links,
}: {
  answer: Extract<PresentationEngineBodyAnswer, { status: "ok" }>;
  rows: readonly PresentationParagraphRowPlan[];
  fontSizeUnit: PresentationFontSizeUnit;
  fontAliases: PresentationFontAliases;
  autofitScale: number;
  colorOverride?: string;
  /** Drawn over a body's editing rows (`PresentationEngineEditLayer`): the
   * rows are the text the readers read, so this drawing carries none of a
   * row's reading marks, takes no caret and is no part of the body's text. */
  overlay?: boolean;
  /** The slides a run's link may name and the show's jump (drawn as links where `PresentationEngineLinkSurfaceContext` says). */
  links?: PresentationEngineLinks;
}): ReactElement {
  const { layout, input } = answer;
  const parts = engineDrawingParts(answer, rows);
  const nodes: ReactElement[] = [];
  // Print (PDF structure tags, GAP 16 commit 2b): each row is a heading (a title placeholder's), a list item (a
  // bulleted row, consecutive ones one list) or a paragraph; elsewhere the rows carry no role.
  const printSemantics = useContext(PresentationPrintSemanticsContext) !== null && !overlay;
  const printHeading = useContext(PresentationPrintHeadingContext);
  const markerLinkSurface = useContext(PresentationEngineLinkSurfaceContext);
  const contextLinks = useContext(PresentationEngineLinksContext);
  const printRoles: ("heading" | "listitem" | "paragraph")[] = [];
  const printLevels: number[] = [];
  layout.paragraphs.forEach((paragraph, rowIndex) => {
    const row = rows[rowIndex];
    const runs = input.rowRuns[rowIndex] ?? [];
    const runInputs = input.paragraphs[rowIndex]?.runs ?? [];
    const rowStyle = row?.rowTextStyle ?? {};
    const firstLine = paragraph.lines[0];
    // The row as the text readers read a drawn row (`presentationPreviewDomPoint`,
    // find highlights): its marker apart, its words in order in one group.
    const markerNodes: ReactElement[] = [];
    if (paragraph.marker && row && firstLine) {
      const markerPaint = presentationEngineMarkerPaint(rowStyle, row.markerCss, colorOverride, input.paragraphs[rowIndex]?.marker?.font);
      if (row.markerPicture) {
        const size = POWERPOINT_PICTURE_BULLET_EM * (input.paragraphs[rowIndex]?.marker?.font.sizePt ?? runInputs[0]?.font.sizePt ?? paragraph.lines[0].sizePt);
        markerNodes.push(
          <image
            key={`m${rowIndex}`}
            // Print: the row's label (the PDF's Lbl, `pdf_structure`), as PowerPoint tags a bullet.
            {...(printSemantics ? { role: "img", "aria-label": "" } : {})}
            href={row.markerPicture}
            x={px(paragraph.marker.x)}
            y={px(firstLine.baseline - size)}
            // As tall as that whatever its shape, from the marker's place on.
            width={px(size * 3)}
            height={px(size)}
            preserveAspectRatio="xMinYMax meet"
          />,
        );
      } else if (row.markerText) {
        markerNodes.push(
          <text key={`m${rowIndex}`} {...(printSemantics ? { role: "img", "aria-label": row.markerText } : { "aria-hidden": "true" as const })} data-presentation-selection-ignore="true" data-testid="presentation-paragraph-marker" x={px(paragraph.marker.x)} y={px(firstLine.baseline)} style={{ ...SVG_TEXT_STYLE, ...markerPaint }}>
            {row.markerText}
          </text>,
        );
      }
    }
    const lineNodes = paragraph.lines.map((line, lineIndex) => (
      <PresentationEngineLine
        key={`${rowIndex}-${lineIndex}`}
        signature={parts.lines[rowIndex]?.[lineIndex] ?? ""}
        rowKey={parts.rowKeys[rowIndex] ?? ""}
        line={line}
        lineIndex={lineIndex}
        row={row}
        runs={runs}
        runInputs={runInputs}
        shadows={input.rowShadows?.[rowIndex] ?? []}
        fontSizeUnit={fontSizeUnit}
        fontAliases={fontAliases}
        autofitScale={autofitScale}
        colorOverride={colorOverride}
      />
    ));
    // Print: a row whose first run is a link gives its bullet or number the same link, as PowerPoint's PDF does (a
    // Link annotation over the glyph; the PDF's structure keeps that Link, OBJR only, first in the LBody and the glyph
    // in the Lbl, `pdf_structure`). Truth pdf-bullet-link: a link on a later run leaves the glyph alone.
    if (printSemantics && markerLinkSurface === "print" && markerNodes.length) {
      const firstRun = runs.find((run) => run.text.length > 0);
      const markerLink = firstRun ? engineRunLink(firstRun, links ?? contextLinks, markerLinkSurface) : null;
      if (markerLink?.kind === "address") {
        const marker = markerNodes.splice(0, markerNodes.length);
        markerNodes.push(
          <a key={`ml${rowIndex}`} href={markerLink.href} data-presentation-print-marker-link="true">
            {marker}
          </a>,
        );
      }
    }
    const printRole = printHeading ? "heading" : markerNodes.length ? "listitem" : "paragraph";
    printRoles.push(printRole);
    printLevels.push(row?.level ?? 0);
    nodes.push(
      overlay ? (
        <g key={rowIndex} data-testid="presentation-engine-paragraph">
          {markerNodes}
          <g>{lineNodes}</g>
        </g>
      ) : (
        <g
          key={rowIndex}
          data-testid="presentation-engine-paragraph"
          data-presentation-paragraph-index={rowIndex}
          {...(printSemantics
            ? printRole === "heading"
              ? { role: "heading", "aria-level": printHeading }
              : { role: printRole }
            : {})}
        >
          {markerNodes}
          <g data-presentation-paragraph-text="true">{lineNodes}</g>
        </g>
      ),
    );
  });
  // A press on the drawn words finds its character from the engine's lines
  // (`officeTextOffsetAtPoint`): SVG text is no caret target of the body's.
  const registerHits = useCallback(
    (element: HTMLDivElement | null) => {
      if (element) registerOfficeTextHitMap(element, { layout, runLengths: input.rowRuns.map((runs) => runs.map((run) => run.text.length)) });
    },
    [layout, input],
  );
  const body = (
    <div
      ref={registerHits}
      data-testid={overlay ? "presentation-engine-edit-text" : "presentation-engine-text"}
      {...(overlay
        ? { [OFFICE_TEXT_HIT_ATTRIBUTE]: "", [OFFICE_TEXT_MARKER_ATTRIBUTE]: "", "aria-hidden": true, contentEditable: false, "data-presentation-selection-ignore": "true" }
        : { [PRESENTATION_TEXT_ENGINE_ATTRIBUTE]: "laid", [OFFICE_TEXT_HIT_ATTRIBUTE]: "" })}
      // Never shrunk by the anchoring flex column it stands in: its words are
      // an absolute SVG, so the box had no content height and a body taller
      // than its frame shrank to the frame -- a centred or bottom-anchored
      // body that overflows stood from the frame's top. PowerPoint overflows
      
      
      style={{ position: "relative", width: "100%", height: px(layout.height), flexShrink: 0, ...(overlay ? { userSelect: "none" as const } : {}) }}
    >
      <PresentationEngineLinksContext.Provider value={overlay ? null : (links ?? null)}>
        <EngineSvgRoot testId="presentation-engine-text-svg" semanticRoot={printSemantics}>
          {printSemantics ? presentationPrintListGroups(nodes, printRoles, printLevels) : nodes}
        </EngineSvgRoot>
      </PresentationEngineLinksContext.Provider>
    </div>
  );
  if (!answer.columns) return body;
  // Laid in columns already: it stands across all of its host's (`column-count`), over the whole text area, its words
  // anchored in it by their tallest column, past both ends where they are taller.
  const { heightPx, anchor } = answer.columns;
  return (
    <div data-testid="presentation-engine-columns" style={{ columnSpan: "all", width: "100%", height: heightPx, flexShrink: 0 }}>
      <div style={{ position: "relative", top: (heightPx - px(layout.height)) * anchor }}>{body}</div>
    </div>
  );
}

/**
 * A body drawn by the engine where it can be, else `fallback` (the
 * browser-flowed drawing) -- for a host whose own render cannot call the
 * engine's hook unconditionally (a shape's label).
 */
export function PresentationEngineOrFallback({
  rows,
  bodyStyle,
  fontSizeUnit,
  autofitScale,
  tabStops,
  defaultTabPx,
  kerning,
  eastAsianLines,
  lineBox,
  markLines,
  breakLines,
  flatText,
  flatRuns,
  widthPx,
  wrap,
  colorOverride,
  naturalLines,
  links,
  columns,
  fallback,
}: {
  rows: readonly PresentationParagraphRowPlan[] | null;
  bodyStyle: CSSProperties;
  fontSizeUnit: PresentationFontSizeUnit;
  autofitScale: number;
  tabStops?: unknown;
  defaultTabPx?: unknown;
  kerning?: unknown;
  /** `source.nativeEastAsianLines` (readings row 1001). */
  eastAsianLines?: unknown;
  /** `source.nativeLineBox` (readings row 1013). */
  lineBox?: unknown;
  /** `source.nativeMarkLines` and a flat body's text and runs (readings row 1013, {@link presentationEmptyLineFonts}). */
  markLines?: unknown;
  /** `source.nativeBreakLineFaces` (readings row 1042). */
  breakLines?: unknown;
  flatText?: string;
  flatRuns?: unknown;
  widthPx: number | null;
  wrap: boolean;
  colorOverride?: string;
  /** A SmartArt diagram's label (`usePresentationEngineBody`). */
  naturalLines?: boolean;
  /** A run's link's slides and jump (`PresentationEngineTextBody`'s `links`). */
  links?: PresentationEngineLinks;
  columns?: PresentationEngineColumns | null;
  fallback: ReactElement;
}): ReactElement {
  const fontAliases = useContext(PresentationFontAliasesContext);
  const engine = usePresentationEngineBody({
    enabled: true,
    rows,
    columns,
    bodyStyle,
    fontSizeUnit,
    fontAliases,
    autofitScale,
    tabStops,
    defaultTabPx,
    kerning,
    eastAsianLines,
    lineBox,
    markLines,
    breakLines,
    flatText,
    flatRuns,
    widthPx,
    wrap,
    naturalLines,
  });
  if (engine.status === "ok" && rows) {
    return (
      <PresentationEngineTextBody
        answer={engine}
        rows={rows}
        fontSizeUnit={fontSizeUnit}
        fontAliases={fontAliases}
        autofitScale={autofitScale}
        colorOverride={colorOverride}
        links={links}
      />
    );
  }
  return engine.status === "pending" ? (
    <>
      <span hidden {...{ [PRESENTATION_TEXT_ENGINE_ATTRIBUTE]: "pending" }} />
      {fallback}
    </>
  ) : (
    fallback
  );
}
