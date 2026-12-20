"use client";


































/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, useContext, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactElement, type ReactNode } from "react";
import { flushSync } from "react-dom";
import { SMALL_CAPITAL_SHARE } from "@mrnote/core/web/lib/office-small-capitals.ts";
import { officeTextPaintFlatFill, officeTextSvgFill } from "@mrnote/core/web/lib/office-text-paint.ts";
import type { PresentationTableBlock, PresentationTableCell } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { layoutOfficeTextBody, type OfficeParagraphInput, type OfficeTextBodyLayout, type OfficeTextFont } from "@mrnote/core/web/lib/text-engine/office-text-body.ts";
import { pageOfficeTextMeasurer } from "@mrnote/core/web/lib/text-engine/office-text-measurer.ts";
import { powerPointLineLanguage, powerPointSpaceHoldLanguage } from "@mrnote/core/web/lib/text-engine/powerpoint-east-asian.ts";
import { nativeBulletGlyphIsGuess, normalizeParagraphEastAsianLines, type ParagraphEastAsianLines } from "@mrnote/core/web/lib/presentation-paragraphs.ts";
import { presentationNativeMarkerFace } from "./presentationParagraphRows";
import { onTextEngineChange, textEngineEpoch } from "@mrnote/core/web/lib/text-engine/measure.ts";
import { forgetLayout, keepLayout, touchLayout } from "@mrnote/core/web/lib/text-engine/kept-layouts.ts";
import { engineSnapFramePlace, engineSnapReference, engineSnapWordShift } from "@mrnote/core/web/lib/text-engine/svg-root-snap.ts";
import { textEngineOn } from "@mrnote/core/web/lib/text-engine/page-adapter.ts";
import { cellCharacterRuns, presentationCellTextRunCss } from "@mrnote/core/web/lib/presentation-cell-rich-text.ts";
import { tableCellRunsInDisplayFaces } from "@mrnote/core/web/lib/presentation-run-script-faces.ts";
import { officeRowsUnderMerges } from "@mrnote/core/web/lib/office-table-merged-rows.ts";
import { normalizeCellStyle } from "@mrnote/core/web/lib/presentation-table-style.ts";
import { powerPointWindowsLineEndFace } from "@mrnote/core/web/lib/office-fonts/windows-office-faces.ts";
import {
  presentationTableCellParagraphBreakStyles,
  presentationTableCellParagraphSpacing,
  presentationTableCellRunParagraphs,
  presentationTableCellTrailingParagraphStyle,
  type CellParagraphMarker,
} from "../../../../lib/presentation/table-cell-paragraphs";
import {
  TABLE_CELL_NORMAL_MARGIN_PX,
  tableCellTdStyle,
  tableCellVisualTextStyle,
  importedTableRowMinimums,
} from "../../../../lib/presentation/table-canvas-layout";
import { logicalCellPositions, tableLogicalWidth } from "@mrnote/core/web/lib/presentation-table-merge.ts";
import { asRecord } from "@mrnote/core/web/lib/presentation/deck-model.ts";
import { isImportedPptxBlock } from "@mrnote/core/web/lib/presentation-object-buttons.ts";
import type { TextRun } from "@mrnote/core/web/lib/presentation-point-runs.ts";
import { EngineRunLinkAnchor, engineRunLink, EngineSvgRoot, PRESENTATION_TEXT_ENGINE_ATTRIBUTE, PresentationEngineLinkSurfaceContext, PresentationEngineLinksContext, PresentationTextEngineSurfaceContext, type PresentationEngineLinks } from "./PresentationEngineTextBody";

const PT_PER_PX = 0.75;
const EMU_PER_PX = 9_525;
const PX_PER_PT = 4 / 3;

class Unsupported extends Error {}

/** A CSS length in px: a number, `Npx`, `Npt`, or `Nem` of `emPx`. */
function lengthPx(value: unknown, emPx: number): number {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const match = typeof value === "string" ? /^\s*(-?[0-9]*\.?[0-9]+)(px|pt|em)?\s*$/i.exec(value) : null;
  if (!match) throw new Unsupported(`length ${String(value)}`);
  const number = Number(match[1]);
  const unit = (match[2] ?? "px").toLowerCase();
  return unit === "pt" ? number * PX_PER_PT : unit === "em" ? number * emPx : number;
}

function weight(value: unknown): number {
  if (value === undefined || value === null || value === "normal") return 400;
  if (value === "bold") return 700;
  const number = Number(value);
  if (!Number.isFinite(number)) throw new Unsupported("weight");
  return number;
}

export interface EngineTableCell {
  readonly layout: Extract<OfficeTextBodyLayout, { status: "ok" }>;
  /** East Asian vertical words: each line a column, its centre from the
   * cell's text area's right edge (pt, in line order), the columns' whole
   * width (pt) and their length, the wrap width (pt). */
  readonly vertical?: { readonly centresPt: readonly number[]; readonly blockPt: number; readonly lengthPt: number };
  /** The cell's runs per paragraph, as drawn. */
  readonly paragraphs: readonly (readonly TextRun[])[];
  /** Each run's CSS, per paragraph, as the browser-flowed cell draws it. */
  readonly runCss: readonly (readonly CSSProperties[])[];
  readonly fonts: readonly (readonly OfficeTextFont[])[];
  /** Each paragraph's bullet or number as painted (readings row 1036), null where it has none. */
  readonly markers?: readonly (EngineCellMarker | null)[];
}

/** A cell paragraph's marker as the engine laid it out: its characters, face and colour. */
export interface EngineCellMarker {
  readonly text: string;
  readonly font: OfficeTextFont;
  readonly color?: string;
}

export type EngineTableAnswer =
  | { readonly status: "ok"; readonly rowHeightsPx: readonly number[]; readonly cells: readonly (readonly (EngineTableCell | null)[])[] }
  | { readonly status: "pending" }
  | { readonly status: "off" };













function cellTdTextStyle(table: PresentationTableBlock, cell: PresentationTableCell, rowIndex: number, cellIndex: number): CSSProperties {
  const td = tableCellTdStyle(table, cell, rowIndex, cellIndex) ?? {};
  const out: CSSProperties = {};
  if (td.color !== undefined) out.color = td.color;
  if (td.fontWeight !== undefined) out.fontWeight = td.fontWeight;
  if (td.fontStyle !== undefined) out.fontStyle = td.fontStyle;
  if (td.fontFamily !== undefined) out.fontFamily = td.fontFamily;
  return out;
}

/**
 * Readings row 1042 (`source.nativeCellLineFaces[row][cell]`): per paragraph
 * of a cell, `[mark, breaks]` -- the Latin face its mark is set in and each
 * line break's, in order, null where it is the words' --, or null for a cell
 * whose lines all end in their words' faces.
 */
type CellLineFaces = readonly (readonly [unknown, unknown])[] | null;

/** A cell's row-1042 line-end faces, or null where the table says none for it. */
function cellLineFacesOf(table: PresentationTableBlock, rowIndex: number, cellIndex: number): CellLineFaces {
  const rows = asRecord(table.source)?.nativeCellLineFaces;
  const row = Array.isArray(rows) ? rows[rowIndex] : undefined;
  const cell = Array.isArray(row) ? row[cellIndex] : undefined;
  return Array.isArray(cell) && cell.every((entry) => Array.isArray(entry) && entry.length === 2) ? (cell as CellLineFaces) : null;
}

/** A stated face of a row-1042 receipt, or undefined. */
function lineEndFace(value: unknown): string | undefined {
  // As PowerPoint for Windows measures it: a face it lacks by its substitute (`powerPointWindowsLineEndFace`).
  return typeof value === "string" && value.trim() && value.length <= 200 ? powerPointWindowsLineEndFace(value.trim()) : undefined;
}

function cellInput(
  table: PresentationTableBlock,
  cell: PresentationTableCell,
  rowIndex: number,
  kernFrom: number | null,
  tableFace: string | null,
  vertical = false,
  cellIndex: number | null = null,
  lineFaces: CellLineFaces = null,
): { paragraphs: OfficeParagraphInput[]; drawn: TextRun[][]; css: CSSProperties[][]; fonts: OfficeTextFont[][]; markers: (EngineCellMarker | null)[] } {
  const style = normalizeCellStyle(cell);
  if (style.textDirection !== (vertical ? "eastAsianVertical" : "horizontal")) throw new Unsupported("turned words");
  if (style.textPaint) throw new Unsupported("cell WordArt");
  // Right-to-Left paragraphs (readings row 831) are the browser's: it orders
  // a bidi line's words.
  if ((cell as { dir?: unknown }).dir === "rtl") throw new Unsupported("right-to-left words");
  // Line Spacing > Exactly (readings row 832) too, until the engine pitches a cell's lines at it.
  if ((cell as { lineSpacingPoints?: unknown }).lineSpacingPoints !== undefined) throw new Unsupported("exact line spacing");
  // A paragraph's margin and first-line indent are the engine's as a text
  // box's are (in a vertical cell, where its columns start down the cell:
  
  // horizontal cell of a table read under readings row 1036
  // (`source.cellMarkers`), as a text box draws them; else the browser's.
  const markersDrawn = !vertical && (asRecord(table.source) as { cellMarkers?: unknown } | null)?.cellMarkers === true;
  const spacing = presentationTableCellParagraphSpacing(cell, String(cell.text ?? ""), true, markersDrawn);
  if (spacing === "drawn") throw new Unsupported("cell markers or indents");
  const header = table.headerRow === true && rowIndex === 0;
  // The cell's text box over its `<td>`'s words' look (colour, weight, slant, face), as the browser cascades them.
  const visual = tableCellVisualTextStyle(table, { ...style, superscript: false, subscript: false }, header, false, cell);
  const base: CSSProperties = {
    ...(cellIndex === null ? {} : cellTdTextStyle(table, cell, rowIndex, cellIndex)),
    ...Object.fromEntries(Object.entries(visual).filter(([, value]) => value !== undefined)),
  };
  const baseSizePx = lengthPx(base.fontSize ?? 24, 16);
  const runs = [...tableCellRunsInDisplayFaces(
    cellCharacterRuns(String(cell.text ?? ""), (cell as { runs?: unknown }).runs),
    (cell as { scriptFaces?: unknown }).scriptFaces,
  )];
  const plainSplit = presentationTableCellRunParagraphs(runs);
  // Readings row 1042: a receipt said of these paragraphs (an edit that adds or
  // removes one leaves the cell's lines to its words' faces).
  const faces = lineFaces && lineFaces.length === plainSplit.length ? lineFaces : null;
  // Each line break ("\v") a run of its own, so the line it ends is laid with
  // the break's face (`breakLineFaces`); drawn as before.
  const split = faces
    ? plainSplit.map((paragraph) =>
        paragraph.flatMap((run) =>
          run.text.includes("\v") && run.text !== "\v"
            ? run.text.split(/(\v)/).filter(Boolean).map((piece) => ({ ...run, text: piece }))
            : [run],
        ),
      )
    : plainSplit;
  const breakStyles = presentationTableCellParagraphBreakStyles(runs);
  const lineHeight = typeof base.lineHeight === "number" ? base.lineHeight : 1.2;
  const align = base.textAlignLast === "justify" ? "dist" : base.textAlign === "center" ? "ctr" : base.textAlign === "right" ? "r" : base.textAlign === "justify" ? "just" : "l";
  // A paragraph in an alignment of its own (readings row 1350), else the cell's.
  const alignOf = (spaced: { align?: string } | undefined): typeof align =>
    spaced?.align === undefined
      ? align
      : spaced.align === "center" ? "ctr" : spaced.align === "right" ? "r" : spaced.align === "left" ? "l" : spaced.align === "justify" ? "just" : "dist";
  const fontOf = (css: CSSProperties): OfficeTextFont => {
    // A cell that states no face (an empty one, words inheriting the
    // table's) takes the face the table's words are in.
    const stack = css.fontFamily ?? base.fontFamily ?? tableFace;
    if (typeof stack !== "string" || !stack.trim()) throw new Unsupported("no face");
    const sizePt = Math.round(lengthPx(css.fontSize ?? base.fontSize ?? 24, baseSizePx) * PT_PER_PX * 100) / 100;
    return {
      stack,
      weight: weight(css.fontWeight ?? base.fontWeight),
      italic: (css.fontStyle ?? base.fontStyle) === "italic",
      sizePt,
      ...(kernFrom !== null && sizePt >= kernFrom - 1e-6 ? { kerning: true } : {}),
    };
  };
  const endFont = fontOf({});
  // The empty last paragraph's line is its end mark's size, two thirds of it
  // raised or lowered (`presentationTableCellTrailingParagraphStyle`).
  const trailing = presentationTableCellTrailingParagraphStyle(table, cell);
  // The cell's last words end in a line break: their last line is the mark's
  // too, read as an empty last paragraph's is (readings rows 478 / 1004).
  const brokenEnd = typeof cell.text === "string" && cell.text.endsWith("\v")
    ? presentationTableCellTrailingParagraphStyle(table, { ...cell, text: `${cell.text.slice(0, -1)}\n` })
    : null;
  const trailingFont = trailing
    ? fontOf({ ...base, ...presentationCellTextRunCss(trailing, base, { superscript: style.superscript, subscript: style.subscript }) })
    : null;
  const drawn: TextRun[][] = [];
  const cssRows: CSSProperties[][] = [];
  const fontRows: OfficeTextFont[][] = [];
  const markerRows: (EngineCellMarker | null)[] = [];
  const statedFontAlign = (cell as { fontAlign?: unknown }).fontAlign;
  const cellFontAlign =
    statedFontAlign === "auto" || statedFontAlign === "t" || statedFontAlign === "ctr" || statedFontAlign === "base" || statedFontAlign === "b"
      ? statedFontAlign
      : undefined;
  // A cell of East Asian words read under readings row 1024 breaks and hangs
  // its lines by PowerPoint's East Asian line rules, as a text box does:
  // each paragraph's (`eastAsianLines`, by position -- a paragraph typed past
  // the last takes the last's) and each run's own languages.
  const eastAsianLines = presentationTableCellEastAsianLines(cell);
  const paragraphs = split.map((paragraph, paragraphIndex): OfficeParagraphInput => {
    const spaced = spacing?.[paragraphIndex];
    const lines = eastAsianLines ? eastAsianLines[Math.min(paragraphIndex, eastAsianLines.length - 1)] : undefined;
    const css = paragraph.map((run) => {
      if ((run as { math?: unknown }).math) throw new Unsupported("equation");
      // A run's colour seen through (readings row 1052) is drawn here, blended over the cell's fill (tp-textalpha).
      if (run.style?.textPaint && !officeTextPaintFlatFill(run.style.textPaint)) throw new Unsupported("run WordArt");
      if (/[-]/.test(run.text)) throw new Unsupported("symbol-font characters");
      return { ...base, ...presentationCellTextRunCss(run.style, base, { superscript: style.superscript, subscript: style.subscript }) };
    });
    const breakFaces = faces && Array.isArray(faces[paragraphIndex]?.[1]) ? (faces[paragraphIndex]![1] as unknown[]) : [];
    let breakOrdinal = 0;
    const fonts = css.map((runCss, index) => {
      if (paragraph[index]?.text !== "\v") return fontOf(runCss);
      const face = lineEndFace(breakFaces[breakOrdinal]);
      breakOrdinal += 1;
      return fontOf(face ? { ...runCss, fontFamily: presentationCellTextRunCss({ fontFamily: face }, base, {}).fontFamily ?? runCss.fontFamily } : runCss);
    });
    const markFace = faces ? lineEndFace(faces[paragraphIndex]?.[0]) : undefined;
    drawn.push(paragraph);
    cssRows.push(css);
    fontRows.push(fonts);
    // The paragraph's bullet or number (readings row 1036).
    const marker = spaced?.marker ? cellMarkerInput(spaced.marker, paragraph, css, fonts, spaced) : undefined;
    markerRows.push(marker ? { text: marker.text, font: marker.font, ...(marker.color !== undefined ? { color: marker.color } : {}) } : null);
    return {
      runs: paragraph.map((run, index) => ({
        text: run.text,
        font: fonts[index],
        ...(css[index].textTransform === "uppercase" ? { allCaps: true } : css[index].fontVariantCaps === "small-caps" ? { smallCaps: true } : {}),
        ...(typeof css[index].letterSpacing === "string"
          ? { letterSpacingPt: Math.round(lengthPx(css[index].letterSpacing, 16) * PT_PER_PX * 100) / 100 }
          : {}),
        ...((spaceHoldLanguage) => (spaceHoldLanguage ? { spaceHoldLanguage } : {}))(
          powerPointSpaceHoldLanguage(run.style?.proofingLanguage ?? lines?.lang, run.style?.alternateLanguage ?? lines?.altLang),
        ),
        ...(lines
          ? {
              lineLanguage: powerPointLineLanguage(
                run.style?.proofingLanguage ?? lines.lang,
                run.style?.alternateLanguage ?? lines.altLang,
                lines.koreanRules === true,
              ),
            }
          : {}),
      })),
      // An empty paragraph stands on its end mark, the size its closing
      // break carries (readings row 807); else the cell's.
      endFont:
        // Words that end in a line break leave a last line of their own, as
        
        // 10 pt words, a 14 pt mark).
        (paragraph[paragraph.length - 1]?.text.endsWith("\v")
          ? ((mark) =>
              mark?.fontSize !== undefined
                ? fontOf({ ...base, ...presentationCellTextRunCss(mark, base, { superscript: style.superscript, subscript: style.subscript }) })
                : null)(paragraphIndex === split.length - 1 ? brokenEnd : breakStyles[paragraphIndex])
          : null) ??
        fonts[fonts.length - 1] ??
        (trailingFont && paragraphIndex === split.length - 1 ? trailingFont : null) ??
        (breakStyles[paragraphIndex]
          ? fontOf({ ...base, ...presentationCellTextRunCss(breakStyles[paragraphIndex], base, { superscript: style.superscript, subscript: style.subscript }) })
          : endFont),
      align: alignOf(spaced),
      marginLeftPt: spaced?.marginLeftPt ?? 0,
      // A cell paragraph's right indent (readings row 1028), else none.
      marginRightPt: spaced?.marginRightPt ?? 0,
      indentPt: spaced?.indentPt ?? 0,
      lineSpacing: { kind: "percent", value: spaced?.lineSpacing ?? lineHeight / 1.2 },
      // Before the first paragraph and after the last none shows, as the
      // browser's field pads them (`presentationTableCellParagraphStyles`).
      spaceBeforePt: paragraphIndex > 0 ? spaced?.spaceBeforePt ?? 0 : 0,
      spaceAfterPt: paragraphIndex < split.length - 1 ? spaced?.spaceAfterPt ?? 0 : 0,
      ...(marker ? { marker: marker.input } : {}),
      kinsoku: "zh-CN",
      ...(lines
        ? {
            powerPointEastAsian: {
              hangingPunct: lines.hangingPunct !== false,
              ...(lines.latinLnBrk === true ? { latinLineBreak: true } : {}),
              ...(lines.eaLnBrk === false ? { eastAsianRules: false } : {}),
            },
          }
        : {}),
      // The cell's Text alignment (`a:pPr@fontAlgn` its rows state, readings row 513).
      ...(cellFontAlign ? { fontAlign: cellFontAlign } : {}),
      // Readings row 1042: the mark's face, the line that holds it laid by it beside the words'.
      ...(markFace
        ? { markLatinFont: fontOf({ ...base, fontFamily: presentationCellTextRunCss({ fontFamily: markFace }, base, {}).fontFamily ?? markFace }) }
        : {}),
    };
  });
  return { paragraphs, drawn, css: cssRows, fonts: fontRows, markers: markerRows };

  /**
   * A paragraph's marker as a text box's row lays it out
   * (`planPresentationParagraphRows`, `PresentationEngineTextBody`): its glyph
   * and face by `presentationNativeMarkerFace` (the package's `a:buFont`
   * glyph where it is drawn, its stand-in, PowerPoint's fallback face), its
   * size `a:buSzPts`, else `a:buSzPct` of the first run's, else the first
   * run's (`a:buSzTx`), its colour the first run's unless `a:buClr`
   * (`a:buFontTx` / `a:buClrTx`), a number's weight and slant too, hung at marL + indent in a box
   * as wide as the hang. Never a guess: a symbol face's character with no
   * drawn face or measured stand-in, or a marker that moves with centred or
   * right-aligned words, leaves the table to the browser.
   */
  function cellMarkerInput(
    stated: CellParagraphMarker,
    paragraph: TextRun[],
    css: CSSProperties[],
    fonts: OfficeTextFont[],
    spaced: { marginLeftPt: number; indentPt: number; align?: string },
  ): { input: NonNullable<OfficeParagraphInput["marker"]>; text: string; font: OfficeTextFont; color?: string } | undefined {
    const firstIndex = paragraph.findIndex((run) => run.text.length > 0);
    // PowerPoint draws no marker for an empty paragraph (`officeTextLayoutLines` states none).
    if (firstIndex < 0) return undefined;
    if (alignOf(spaced) !== "l" && alignOf(spaced) !== "just") throw new Unsupported("marker that moves with its text");
    const firstFont = fonts[firstIndex];
    const native = stated.bullet ? { char: stated.bullet.char, ...(stated.bullet.typeface !== undefined ? { typeface: stated.bullet.typeface } : {}) } : null;
    const face = presentationNativeMarkerFace(native, firstFont.stack, paragraph[firstIndex].style?.fontFamily, {});
    if (native && nativeBulletGlyphIsGuess(native, face.glyph)) throw new Unsupported("symbol bullet without its face");
    const sizePt = stated.sizePt ?? (stated.scale !== undefined ? firstFont.sizePt * stated.scale : firstFont.sizePt);
    const font: OfficeTextFont = {
      stack: typeof face.fontFamily === "string" && face.fontFamily.trim() ? face.fontFamily : firstFont.stack,
      // A bullet is upright and regular whatever its words wear, as a text box's is; a number wears theirs.
      weight: native ? 400 : firstFont.weight,
      italic: native ? false : firstFont.italic,
      sizePt: Math.round(sizePt * 100) / 100,
    };
    const text = face.glyph?.text ?? stated.text;
    const color = stated.color ?? (typeof css[firstIndex].color === "string" ? (css[firstIndex].color as string) : undefined);
    return {
      input: {
        text,
        font,
        ...(native?.typeface !== undefined ? { symbol: { family: native.typeface, char: native.char } } : {}),
        ...(face.fallback ? { fallback: face.fallback } : {}),
        leftPt: Math.max(0, spaced.marginLeftPt + Math.min(0, spaced.indentPt)),
        boxPt: Math.abs(spaced.indentPt),
        gapPt: 0,
        hanging: true,
      },
      text,
      font,
      ...(color !== undefined ? { color } : {}),
    };
  }
}

/**
 * A cell's East Asian line rules by paragraph (`eastAsianLines`, readings row
 * 1024), each bounded as a text body row's (`normalizeParagraphEastAsianLines`),
 * or undefined for a cell read before it.
 */
export function presentationTableCellEastAsianLines(cell: PresentationTableCell): ParagraphEastAsianLines[] | undefined {
  const raw = (cell as { eastAsianLines?: unknown }).eastAsianLines;
  if (!Array.isArray(raw) || !raw.length || raw.length > 1000) return undefined;
  return raw.map((entry) => normalizeParagraphEastAsianLines(entry) ?? {});
}

/**
 * Where a cell's last whole line ends (its last line's full pitch, not its descent), pt. For a row's height and the cell's
 * drawn box (`sizing`), the last line's baseline and its single line's share under it, the spacing above single counted
 * above it (TRIAGE 137, tp-cellspc: rows the words size): PowerPoint for Windows centres or bottom-aligns that same block in
 * a taller row (TRIAGE 137e, tp-cellanchor: ctr / b x 100 / 120 / 168 % x Arial, Calibri, Times New Roman, with and
 * without bullets, all within 0.1 pt; the full pitch stood 1-5.6 pt high above single). A vertical cell's columns keep
 * the full pitch: not measured there.
 */
function cellLinesBottomPt(layout: Extract<OfficeTextBodyLayout, { status: "ok" }>, sizing = false): number {
  const lastLines = layout.paragraphs.map((paragraph) => paragraph.lines[paragraph.lines.length - 1]).filter(Boolean);
  return lastLines.length ? Math.max(...lastLines.map((line) => (sizing ? line.cellBottom ?? line.bottom : line.bottom))) : layout.height;
}

/** The height of a horizontal cell's drawn box, pt: the block a centred or bottom-anchored cell places in a taller row. */
export function engineTableCellBoxPt(layout: Extract<OfficeTextBodyLayout, { status: "ok" }>): number {
  return cellLinesBottomPt(layout, true);
}










export function verticalColumnCentrePt(
  line: { readonly top: number; readonly bottom: number; readonly sizePt?: number },
  face: { readonly ascent: number; readonly descent: number },
  fallbackSizePt: number,
): number {
  const sizePt = line.sizePt || fallbackSizePt;
  return (line.top + line.bottom) / 2 + ((face.ascent + face.descent - 1) / 2) * sizePt;
}

/** The size PowerPoint for Windows draws an upright glyph of vertical words at: the run's own (P4-vert-win: 10.5 pt at 10.5; Mac's drew 11). */
export function verticalGlyphSizePt(sizePt: number): number {
  return Math.max(1, sizePt);
}

/** Lay every cell of `table` out and work out its rows' heights, in px. */
export function layoutPresentationEngineTable(table: PresentationTableBlock): EngineTableAnswer {
  try {
    const rowCount = table.rows.length;
    const columnCount = tableLogicalWidth(table.rows);
    const positions = logicalCellPositions(table.rows);
    const colWidths = Array.isArray(table.colWidths) ? table.colWidths : null;
    const rowHeights = Array.isArray(table.rowHeights) ? table.rowHeights : null;
    if (!colWidths || colWidths.length !== columnCount || !rowHeights || rowHeights.length !== rowCount) {
      return tableOff("grid sizes");
    }
    const tableFace = (() => {
      for (const row of table.rows) {
        for (const cell of row) {
          const family = normalizeCellStyle(cell).fontFamily ??
            cellCharacterRuns(String(cell.text ?? ""), (cell as { runs?: unknown }).runs).find((run) => run.style?.fontFamily)?.style?.fontFamily;
          if (typeof family === "string" && family.trim()) return family;
        }
      }
      return null;
    })();
    const kerning = asRecord(table.source)?.nativeKerning;
    // A table read under readings row 1042 (`source.nativeCellLineBox`).
    const cellLineBox = asRecord(table.source)?.nativeCellLineBox === 1042;
    const kernFrom = typeof kerning === "number" && kerning > 0 ? kerning : null;
    // Each row its stated height, a minimum its words grow (ECMA-376
    // 21.1.3.18 `a:tr@h`; `importedTableRowMinimums`, the browser's table
    
    // 2.4 pt rows of 6 pt words, 7.2 pt apart in PowerPoint, drawn at the
    // frame's average 6.9 pt). A row still as imported takes its exact
    // `a:tr@h` from the source grid.
    const stated = importedTableRowMinimums(table);
    const storedRows = stated && stated.length === rowCount ? stated : rowHeights;
    const sourceRows = asRecord(asRecord(table.source)?.slideSizeOriginalTableGrid)?.rows;
    const heights = storedRows.map((height, index) => {
      if (typeof height !== "number" || !(height > 0)) return 0;
      const emu = Array.isArray(sourceRows) ? sourceRows[index] : undefined;
      return typeof emu === "number" && Math.abs(emu / EMU_PER_PX - height) <= 0.06 ? emu / EMU_PER_PX : height;
    });
    const cells: (EngineTableCell | null)[][] = table.rows.map((row) => row.map(() => null));
    const spanned: { row: number; span: number; need: number }[] = [];
    const verticalCells: { rowIndex: number; cellIndex: number; row: number; cell: PresentationTableCell }[] = [];
    let pending = false;
    table.rows.forEach((row, rowIndex) => {
      row.forEach((cell, cellIndex) => {
        const position = positions[rowIndex]?.[cellIndex];
        if (!position) return;
        const style = normalizeCellStyle(cell);
        // Turned or vertical words (Text Direction, `a:tcPr@vert`): that cell
        // alone is the browser's, drawn in its writing mode in the row the
        // engine sizes (a row is a minimum, so it still grows to them); the
        
        // eaVert row label was the browser's whole, 74 slides of cells.
        // East Asian vertical words are the engine's too, once the rows'
        // heights are known (their columns wrap at them).
        if (style.textDirection === "eastAsianVertical") {
          verticalCells.push({ rowIndex, cellIndex, row: position.row, cell });
          return;
        }
        if (style.textDirection !== "horizontal") return;
        const colspan = Math.max(1, Math.floor(Number(cell.colspan) || 1));
        let widthPx = 0;
        for (let offset = 0; offset < colspan && position.col + offset < columnCount; offset += 1) {
          widthPx += Number(colWidths[position.col + offset]) || 0;
        }
        const marginLeft = style.marginLeft ?? TABLE_CELL_NORMAL_MARGIN_PX.horizontal;
        const marginRight = style.marginRight ?? TABLE_CELL_NORMAL_MARGIN_PX.horizontal;
        const marginTop = style.marginTop ?? TABLE_CELL_NORMAL_MARGIN_PX.vertical;
        const marginBottom = style.marginBottom ?? TABLE_CELL_NORMAL_MARGIN_PX.vertical;
        const input = cellInput(table, cell, rowIndex, kernFrom, tableFace, false, cellIndex, cellLineBox ? cellLineFacesOf(table, rowIndex, cellIndex) : null);
        const layout = layoutOfficeTextBody(
          {
            widthPt: Math.max(0, widthPx - marginLeft - marginRight) * PT_PER_PX,
            wrap: true,
            // A word wider than the cell breaks between characters, as a text box's does: PowerPoint for Windows breaks
            // every kind of long word in a cell exactly as in a text box of its width (office-truth/probes/tp-longword:
            
            // header row two lines tall). A vertical cell keeps its words whole (not measured).
            cellLines: true,
            paragraphs: input.paragraphs,
            // Readings row 1042: the lines stand as a text box's under row 1013, the faces of the marks and breaks
            // that end them among their faces (office-truth/probes/tp-markface).
            ...(cellLineBox ? { windowsLineBox: true, breakLineFaces: true } : {}),
          },
          pageOfficeTextMeasurer,
        );
        if (layout.status === "pending") {
          pending = true;
          return;
        }
        if (layout.status === "unsupported") throw new Unsupported(`cell: ${layout.reason}`);
        cells[rowIndex][cellIndex] = {
          layout, paragraphs: input.drawn, runCss: input.css, fonts: input.fonts,
          ...(input.markers.some((marker) => marker !== null) ? { markers: input.markers } : {}),
        };
        // A row is as tall as its tallest cell's lines, each a whole line
        // (the last one too, not cut at its descent as a text box's height
        
        
        // 8 pt header row 67.2 pt and its margin.
        const linesHeight = cellLinesBottomPt(layout, true);
        const need = marginTop + linesHeight * PX_PER_PT + marginBottom;
        const span = Math.max(1, Math.floor(Number(cell.rowspan) || 1));
        if (span === 1) heights[position.row] = Math.max(heights[position.row], need);
        else spanned.push({ row: position.row, span, need });
      });
    });
    if (pending) return { status: "pending" };
    // A merged cell taller than the rows it spans: the last of them grows,
    // merges settled by their last rows (`officeRowsUnderMerges`).
    heights.splice(0, heights.length, ...officeRowsUnderMerges(
      heights,
      spanned.map(({ row, span, need }) => ({ start: row, end: Math.min(rowCount - 1, row + span - 1), need })),
    ));
    for (const { rowIndex, cellIndex, row, cell } of verticalCells) {
      const style = normalizeCellStyle(cell);
      const span = Math.max(1, Math.floor(Number(cell.rowspan) || 1));
      let rowsPx = 0;
      for (let index = row; index < Math.min(rowCount, row + span); index += 1) rowsPx += heights[index];
      const marginTop = style.marginTop ?? TABLE_CELL_NORMAL_MARGIN_PX.vertical;
      const marginBottom = style.marginBottom ?? TABLE_CELL_NORMAL_MARGIN_PX.vertical;
      const lengthPt = Math.max(0, rowsPx - marginTop - marginBottom) * PT_PER_PX;
      // What the engine cannot lay out of a vertical cell leaves that cell the
      // browser's, as before; the table's other cells stay the engine's.
      let input: ReturnType<typeof cellInput>;
      try {
        input = cellInput(table, cell, rowIndex, kernFrom, tableFace, true, cellIndex);
      } catch (error) {
        if (error instanceof Unsupported) {
          tableOff(`vertical cell: ${error.message}`);
          continue;
        }
        throw error;
      }
      const layout = layoutOfficeTextBody(
        { widthPt: lengthPt, wrap: true, keepLongWords: true, cellLines: true, paragraphs: input.paragraphs },
        pageOfficeTextMeasurer,
      );
      if (layout.status === "pending") return { status: "pending" };
      if (layout.status === "unsupported") {
        tableOff(`vertical cell: ${layout.reason}`);
        continue;
      }
      const centresPt: number[] = [];
      let faces: "ok" | "pending" | "unsupported" = "ok";
      for (let paragraphIndex = 0; paragraphIndex < layout.paragraphs.length && faces === "ok"; paragraphIndex += 1) {
        const paragraph = layout.paragraphs[paragraphIndex];
        const font = input.fonts[paragraphIndex]?.[0] ?? input.paragraphs[paragraphIndex]?.endFont;
        const face = font ? pageOfficeTextMeasurer.verticals(font) : null;
        if (!font || !face || face.status === "unsupported") faces = "unsupported";
        else if (face.status === "pending") faces = "pending";
        else for (const line of paragraph.lines) centresPt.push(verticalColumnCentrePt(line, face.value, font.sizePt));
      }
      if (faces === "pending") return { status: "pending" };
      if (faces === "unsupported") {
        tableOff("vertical cell: face");
        continue;
      }
      cells[rowIndex][cellIndex] = {
        layout, paragraphs: input.drawn, runCss: input.css, fonts: input.fonts,
        vertical: { centresPt, blockPt: cellLinesBottomPt(layout), lengthPt },
      };
    }
    return { status: "ok", rowHeightsPx: heights, cells };
  } catch (error) {
    if (error instanceof Unsupported) return tableOff(error.message);
    throw error;
  }
}

/** The table's answer tallied with the bodies' (`window.__mraiSlidesEngine`, the probes' view). */
function tableOff(reason: string): EngineTableAnswer {
  if (typeof window !== "undefined") {
    const tally = ((window as unknown as { __mraiSlidesEngine?: Record<string, number> }).__mraiSlidesEngine ??= {});
    const key = `table off: ${reason.slice(0, 80)}`;
    tally[key] = (tally[key] ?? 0) + 1;
  }
  return { status: "off" };
}

/** The engine's table for this surface: `ok` to place its rows and draw its cells. */
export function usePresentationEngineTable(table: PresentationTableBlock | null): EngineTableAnswer {
  const surface = useContext(PresentationTextEngineSurfaceContext);
  const active =
    surface &&
    table !== null &&
    isImportedPptxBlock(table) &&
    // Read under the text engine's reading row (a page stored before keeps its look).
    asRecord(table.source)?.nativeKerning !== undefined &&
    textEngineOn("slides");
  const [epoch, setEpoch] = useState("");
  useEffect(() => {
    if (!active) return;
    const update = () => setEpoch(textEngineEpoch());
    update();
    return onTextEngineChange(update);
  }, [active]);
  return useMemo(() => {
    void epoch;
    if (surface && table && !active) return tableOff("not a candidate");
    return active && table ? cachedEngineTable(table) : { status: "off" as const };
  }, [surface, active, table, epoch]);
}















const engineTableCache = new WeakMap<object, Map<string, EngineTableAnswer>>();
export function cachedEngineTable(table: PresentationTableBlock): EngineTableAnswer {
  const started = typeof performance === "undefined" ? 0 : performance.now();
  const { rows, source, ...facts } = table;
  const key = `${textEngineEpoch()}\u0000${objectSerial(source)}\u0000${contentHash(JSON.stringify(facts))}`;
  noteKeyTime(started);
  let kept = engineTableCache.get(rows);
  const hit = kept?.get(key);
  if (hit) {
    touchLayout(hit);
    return hit;
  }
  const laidAt = typeof performance === "undefined" ? 0 : performance.now();
  const answer = layoutPresentationEngineTable(table);
  noteLayoutTime(laidAt);
  if (answer.status !== "pending") {
    if (!kept) engineTableCache.set(rows, (kept = new Map()));
    if (kept.size >= 8) {
      for (const old of kept.values()) forgetLayout(old);
      kept.clear();
    }
    kept.set(key, answer);
    const owner = kept;
    keepLayout(answer, answerGlyphs(answer), () => owner.delete(key));
  }
  return answer;
}

/** A number of its own for each object (its identity in a key; the import's receipts are never edited in place). */
const serials = new WeakMap<object, number>();
let nextSerial = 1;
function objectSerial(value: unknown): string {
  if (!value || typeof value !== "object") return String(value);
  let serial = serials.get(value);
  if (serial === undefined) serials.set(value, (serial = nextSerial++));
  return `#${serial}`;
}

/** The glyphs a layout holds (its size, roughly: a kept layout's cost). */
function answerGlyphs(answer: EngineTableAnswer): number {
  if (answer.status !== "ok") return 1;
  let glyphs = 1;
  for (const row of answer.cells) for (const cell of row) {
    if (!cell) continue;
    for (const paragraph of cell.layout.paragraphs) for (const line of paragraph.lines) for (const segment of line.segments) glyphs += segment.glyphs.length;
  }
  return glyphs;
}

/** A table laid out again (no kept layout for it): count, total and largest ms, with the key's (the probes' view). */
function noteLayoutTime(started: number): void {
  if (typeof window === "undefined" || typeof performance === "undefined") return;
  const ms = performance.now() - started;
  const seen = ((window as unknown as { __mraiSlidesEngineTableKey?: { count: number; totalMs: number; maxMs: number; layouts?: number; layoutMs?: number; layoutMaxMs?: number } }).__mraiSlidesEngineTableKey ??= { count: 0, totalMs: 0, maxMs: 0 });
  seen.layouts = (seen.layouts ?? 0) + 1;
  seen.layoutMs = (seen.layoutMs ?? 0) + ms;
  seen.layoutMaxMs = Math.max(seen.layoutMaxMs ?? 0, ms);
}

/** What working out a table's key takes (`window.__mraiSlidesEngineTableKey`: count, total and largest ms; the probes' view). */
function noteKeyTime(started: number): void {
  if (typeof window === "undefined" || typeof performance === "undefined") return;
  const ms = performance.now() - started;
  const seen = ((window as unknown as { __mraiSlidesEngineTableKey?: { count: number; totalMs: number; maxMs: number } }).__mraiSlidesEngineTableKey ??= { count: 0, totalMs: 0, maxMs: 0 });
  seen.count += 1;
  seen.totalMs += ms;
  seen.maxMs = Math.max(seen.maxMs, ms);
}

/** FNV-1a 32-bit over a string's UTF-16 units, with its length: a content key, not a secret. */
function contentHash(text: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return `${text.length.toString(36)}.${hash.toString(36)}`;
}

/** One cell's words, drawn where the engine laid them, filling the cell's text box. */
export function PresentationEngineTableCellText({ cell }: { cell: EngineTableCell }): ReactElement {
  const linkSurface = useContext(PresentationEngineLinkSurfaceContext);
  const links = useContext(PresentationEngineLinksContext);
  if (cell.vertical) return <PresentationEngineVerticalCellText cell={cell} vertical={cell.vertical} />;
  return (
    <div
      data-testid="presentation-engine-table-cell"
      {...{ [PRESENTATION_TEXT_ENGINE_ATTRIBUTE]: "laid" }}
      style={engineCellBoxStyle(cell)}
    >
      <EngineSvgRoot>{engineCellNodes(cell, links, linkSurface)}</EngineSvgRoot>
    </div>
  );
}














export function presentationEngineTableOneRoot(table: PresentationTableBlock, answer: EngineTableAnswer): boolean {
  if (answer.status !== "ok") return false;
  if (table.rows.some((row) => row.some((cell) => cellHasLink(cell)))) return false;
  // Every cell holding words laid out by the engine: a cell the browser draws keeps its words in its `<td>`, before the
  // layer's in the page's order, and the printed PDF's text would no longer run cell by cell, row by row, as the
  
  return table.rows.every((row, rowIndex) => row.every((cell, cellIndex) => !cellHasWords(cell) || answer.cells[rowIndex]?.[cellIndex] != null));
}

function cellHasWords(cell: PresentationTableCell): boolean {
  if (typeof cell.text === "string" && cell.text.trim() !== "") return true;
  const runs = (cell as { runs?: readonly { text?: unknown }[] }).runs;
  return Array.isArray(runs) && runs.some((run) => typeof run?.text === "string" && run.text.trim() !== "");
}

function cellHasLink(cell: PresentationTableCell): boolean {
  const runs = (cell as { runs?: readonly { style?: { href?: unknown } }[] }).runs;
  return Array.isArray(runs) && runs.some((run) => typeof run?.style?.href === "string" && run.style.href.trim() !== "");
}

/** An engine cell's box in its `<td>`: the size its words are laid out in, with nothing in it but its origin's mark. */
export function PresentationEngineTableCellBox({ cell, rowIndex, cellIndex }: { cell: EngineTableCell; rowIndex: number; cellIndex: number }): ReactElement {
  const drawing = useContext(EngineTableLayerPlacedContext);
  const linkSurface = useContext(PresentationEngineLinkSurfaceContext);
  const links = useContext(PresentationEngineLinksContext);
  return (
    <div
      data-testid="presentation-engine-table-cell"
      data-engine-vertical={cell.vertical ? "true" : undefined}
      data-engine-cell={`${rowIndex}:${cellIndex}`}
      {...{ [PRESENTATION_TEXT_ENGINE_ATTRIBUTE]: "laid" }}
      style={engineCellBoxStyle(cell)}
    >
      <span data-engine-cell-origin="" style={ORIGIN_MARK_STYLE} />
      {



}
      {drawing === "own" ? <EngineSvgRoot>{engineCellNodes(cell, links, linkSurface)}</EngineSvgRoot> : null}
    </div>
  );
}

/** Who draws a one-root table's words: nobody yet (the first draw, before its places are read: never painted), the
 * layer (its places read), or each cell its own root (places not to be read, or not yet after a try). */
type EngineTableWordsDrawer = "probing" | "layer" | "own";
const EngineTableLayerPlacedContext = createContext<EngineTableWordsDrawer>("own");

/**
 * A table drawn with one engine root (TRIAGE 195): its `<table>` (children) and the layer, the cells drawing their own
 * roots until the layer has read their places -- then, in the same frame, the layer's.
 */
export function PresentationEngineTableOneRoot({ cells, children }: { cells: readonly (readonly (EngineTableCell | null)[])[] | null; children: ReactNode }): ReactElement {
  const [drawing, setDrawing] = useState<EngineTableWordsDrawer>("probing");
  return (
    <EngineTableLayerPlacedContext.Provider value={cells === null ? "own" : drawing}>
      {children}
      {cells ? <PresentationEngineTableTextLayer cells={cells} onDrawer={setDrawing} /> : null}
    </EngineTableLayerPlacedContext.Provider>
  );
}

const ORIGIN_MARK_STYLE: CSSProperties = { position: "absolute", left: 0, top: 0, width: 0, height: 0 };


const LAYER_STYLE: CSSProperties = { position: "absolute", left: 0, top: 0, width: "100%", height: "100%", overflow: "visible", zIndex: 7, pointerEvents: "none" };
const LAYER_WORDS_STYLE: CSSProperties = { pointerEvents: "auto" };
/** Tries (or, whichever comes first, ms -- a headless print may advance no frame) the layer reads its places for before
 * it leaves the cells to draw their own roots for good. */
const PLACE_TRIES = 30;
const PLACE_WAIT_MS = 2000;






type QueuedRead = { read: () => unknown; apply: (result: never) => void };
let queuedReads: QueuedRead[] = [];
function queueEngineTableRead<R>(read: () => R, apply: (result: R) => void): void {
  queuedReads.push({ read, apply: apply as (result: never) => void });
  if (queuedReads.length > 1) return;
  queueMicrotask(() => {
    const batch = queuedReads;
    queuedReads = [];
    const results = batch.map((entry) => entry.read());
    flushSync(() => batch.forEach((entry, index) => entry.apply(results[index] as never)));
  });
}

/** The wall clock, ms (read only in effects and timers). */
function clockMs(): number {
  return Date.now();
}
/** The corners of a 1000 px square of the layer's own plane: the frame's transform read from where they land. */
const AXIS_POINTS: readonly (readonly [number, number])[] = [[0, 0], [1000, 0], [0, 1000], [1000, 1000]];
const AXIS_MARKS: readonly CSSProperties[] = AXIS_POINTS.map(([left, top]) => ({ ...ORIGIN_MARK_STYLE, left, top }));

/**
 * The plane-to-screen map of four point pairs (a homography: any CSS transform of a flat layer, 3D and perspective
 * included, lands on the screen as one), returned as its inverse, screen to plane. Null where the four do not span a
 * plane (a frame collapsed to a line or a point, an entrance's first frame at scale 0, a turn edge-on).
 */
function screenToPlane(plane: readonly (readonly [number, number])[], screen: readonly (readonly [number, number])[]): ((x: number, y: number) => [number, number]) | null {
  // h0..h7 with h8 = 1: x = (h0 u + h1 v + h2) / (h6 u + h7 v + 1), y = (h3 u + h4 v + h5) / (h6 u + h7 v + 1).
  const rows: number[][] = [];
  plane.forEach(([u, v], i) => {
    const [x, y] = screen[i]!;
    rows.push([u, v, 1, 0, 0, 0, -u * x, -v * x, x]);
    rows.push([0, 0, 0, u, v, 1, -u * y, -v * y, y]);
  });
  for (let col = 0; col < 8; col += 1) {
    let pivot = col;
    for (let row = col + 1; row < 8; row += 1) if (Math.abs(rows[row]![col]!) > Math.abs(rows[pivot]![col]!)) pivot = row;
    if (Math.abs(rows[pivot]![col]!) < 1e-9) return null;
    [rows[col], rows[pivot]] = [rows[pivot]!, rows[col]!];
    for (let row = 0; row < 8; row += 1) {
      if (row === col) continue;
      const factor = rows[row]![col]! / rows[col]![col]!;
      if (factor) for (let k = col; k < 9; k += 1) rows[row]![k]! -= factor * rows[col]![k]!;
    }
  }
  const h = rows.map((row, i) => row[8]! / row[i]!);
  const [a, b, c, d, e, f, g, k] = h as [number, number, number, number, number, number, number, number];
  // The inverse of [[a b c] [d e f] [g k 1]], by its adjugate.
  const m = [e - f * k, c * k - b, b * f - c * e, f * g - d, a - c * g, c * d - a * f, d * k - e * g, b * g - a * k, a * e - b * d];
  const det = a * m[0]! + b * m[3]! + c * m[6]!;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return null;
  return (x, y) => {
    const w = m[6]! * x + m[7]! * y + m[8]!;
    return [(m[0]! * x + m[1]! * y + m[2]!) / w, (m[3]! * x + m[4]! * y + m[5]!) / w];
  };
}

type CellPlaces = ReadonlyMap<string, readonly [number, number]>;










export function measureEngineCellPlaces(layer: HTMLElement, host: ParentNode): CellPlaces | null {
  const axes = [...layer.querySelectorAll<HTMLElement>("[data-engine-axis]")].map((mark) => mark.getBoundingClientRect());
  if (axes.length !== AXIS_POINTS.length) return null;
  const toPlane = screenToPlane(AXIS_POINTS, axes.map((r) => [r.left, r.top] as const));
  if (!toPlane) return null;
  // Each cell's words exactly where its own root put them: svg-root-snap moves a root's box to the whole px and its
  // words back by the same fraction, so the words stood at their cell's fractional place -- less the box move's cut to
  // the layout's 1/64 px (engineSnapWordShift), which the layer's own root makes once for the table: each cell gets its
  
  
  // instead moved 281-297 printed pages farther from Windows (dc93c64abfc, 0655d803de4). A frame turned, mirrored or
  // in perspective is not snapped (svg-root-snap leaves such a root as drawn): no shift there.
  const [o, x, y, xy] = axes as [DOMRect, DOMRect, DOMRect, DOMRect];
  const sx = (x.left - o.left) / 1000, sy = (y.top - o.top) / 1000;
  const straight = Math.abs(x.top - o.top) < 1e-6 && Math.abs(y.left - o.left) < 1e-6 && sx > 0 && sy > 0
    && Math.abs(xy.left - x.left) < 1e-6 && Math.abs(xy.top - y.top) < 1e-6;
  const frame = straight ? engineSnapFramePlace(layer, o.left, o.top, sx, sy) : null;
  const shifted = (value: number, axis: 0 | 1) =>
    frame ? value + engineSnapWordShift(frame[axis] + value) - engineSnapWordShift(frame[axis]) : value;
  const places = new Map<string, readonly [number, number]>();
  for (const box of host.querySelectorAll<HTMLElement>("[data-engine-cell]")) {
    const mark = box.querySelector<HTMLElement>("[data-engine-cell-origin]");
    const key = box.getAttribute("data-engine-cell");
    if (!mark || !key) continue;
    const r = mark.getBoundingClientRect();
    const [u, v] = toPlane(r.left, r.top);
    if (!Number.isFinite(u) || !Number.isFinite(v)) return null;
    // (To a millionth of a px: the solve's float residue off, far under the layout's 1/64.)
    places.set(key, [Math.round(shifted(u, 0) * 1e6) / 1e6, Math.round(shifted(v, 1) * 1e6) / 1e6]);
  }
  return places;
}

function samePlaces(a: CellPlaces | null, b: CellPlaces | null): boolean {
  if (a === b) return true;
  if (!a || !b || a.size !== b.size) return false;
  for (const [key, [x, y]] of a) {
    const other = b.get(key);
    if (!other || Math.abs(other[0] - x) > 1e-6 || Math.abs(other[1] - y) > 1e-6) return false;
  }
  return true;
}

/**
 * A table's engine words, every cell in one SVG root (TRIAGE 195, above). Placed in the table's frame beside its
 * `<table>`; hidden from assistive reading (each cell's `<td>` carries its words as its name). Its words are the only
 * copy of them on the page: the boxes in the cells hold none (find, select and copy, and the printed PDF's text, meet
 * each word once).
 */
export function PresentationEngineTableTextLayer({ cells, onDrawer }: { cells: readonly (readonly (EngineTableCell | null)[])[]; onDrawer?: (drawer: EngineTableWordsDrawer) => void }): ReactElement {
  const linkSurface = useContext(PresentationEngineLinkSurfaceContext);
  const links = useContext(PresentationEngineLinksContext);
  const layerRef = useRef<HTMLDivElement>(null);
  const [places, setPlaces] = useState<CellPlaces | null>(null);
  const placesRef = useRef<CellPlaces | null>(null);
  const triesRef = useRef(0);
  const firstTryRef = useRef<number | null>(null);
  // Reading (no writes) and applying apart: a frame's reads of every table's layer go together, then all the state
  // they set (queueEngineTableRead below) -- one layout for a slide of many tables, no read after a write.
  type Read = { kind: "none" } | { kind: "detached" } | { kind: "places"; places: CellPlaces | null };
  const read = (): Read => {
    const layer = layerRef.current;
    const host = layer?.parentElement;
    if (!layer || !host) return { kind: "none" };
    // Out of the page (the show's next slide laid out ahead in a detached portal): nothing to read, and nothing drawn --
    
    if (!layer.ownerDocument.documentElement.contains(layer)) return { kind: "detached" };
    return { kind: "places", places: measureEngineCellPlaces(layer, host) };
  };
  const apply = (result: Read): void => {
    if (result.kind === "none") {
      onDrawer?.("own");
      return;
    }
    if (result.kind === "detached") {
      onDrawer?.("own");
      return;
    }
    const next = result.places;
    if (!next) {
      if (placesRef.current) return; // Read once: kept (the boxes' places are the layer's own px, whatever the frame does).
      // Collapsed (an entrance's first frame): read again shortly, a few times, then the cells keep their own roots. A
      // timer, not a frame: a headless print may advance frames slowly or not at all.
      onDrawer?.("own");
      triesRef.current += 1;
      firstTryRef.current ??= clockMs();
      // The cells draw their own roots meanwhile; past the tries the table keeps them.
      if (triesRef.current < PLACE_TRIES && clockMs() - firstTryRef.current < PLACE_WAIT_MS) setTimeout(measure, 16);
      return;
    }
    if (samePlaces(placesRef.current, next)) return;
    placesRef.current = next;
    setPlaces(next);
    onDrawer?.("layer");
  };
  // Reads only refs and sets state: the same function serves every draw and the observers.
  const measure = (): void => queueEngineTableRead(read, apply);
  // Each new layout of the table's words, before it is painted (not every draw of the slide around it: the show draws
  
  useLayoutEffect(() => {
    measure();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [cells]);
  // And whenever the table's frame changes size without a draw of the layer (a browser-drawn cell's words growing a row).
  useEffect(() => {
    const host = layerRef.current?.parentElement;
    if (!host || typeof ResizeObserver === "undefined") return;
    const observer = new ResizeObserver(() => measure());
    observer.observe(host);
    const table = host.querySelector("table");
    if (table) observer.observe(table);
    // And when the frame the cells are snapped in may have changed (an ancestor's style: the show's window resized,
    // the presenter view's thumbnail, the stage zoomed or panned). The frame's own scale or move leaves every place in
    // its local px as it was -- the layer's and the cells' alike, so their whole px too: nothing to read. Only a new
    // frame (another ancestor now scaled, or none) is read again, once a frame at most however often the style changes
    // (a zoom's pan writes it every frame; each read brings the page's layout up to date).
    // Every ancestor is watched, not the frame alone: a frame can begin where there was none (the magnifying glass
    // scales the projected slide with the `scale` property when it turns on, set by an attribute on the stage).
    let reference = typeof MutationObserver === "undefined" ? null : engineSnapReference(host);
    let frame: number | null = null;
    const restyled = typeof MutationObserver === "undefined" ? null : new MutationObserver(() => {
      if (frame !== null) return;
      frame = requestAnimationFrame(() => {
        frame = null;
        const now = engineSnapReference(host);
        if (now === reference) return;
        reference = now;
        measure();
      });
    });
    if (restyled) for (let element: Element | null = host; element; element = element.parentElement) restyled.observe(element, { attributes: true });
    return () => {
      observer.disconnect();
      restyled?.disconnect();
      if (frame !== null) cancelAnimationFrame(frame);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  const groups: ReactElement[] = [];
  if (places) {
    cells.forEach((row, rowIndex) =>
      row.forEach((cell, cellIndex) => {
        if (!cell) return;
        const place = places.get(`${rowIndex}:${cellIndex}`);
        if (!place) return;
        groups.push(
          <g key={`${rowIndex}:${cellIndex}`} transform={`translate(${place[0]} ${place[1]})`}>
            {engineCellNodes(cell, links, linkSurface)}
          </g>,
        );
      }),
    );
  }
  return (
    <div ref={layerRef} data-testid="presentation-engine-table-layer" aria-hidden="true" style={places ? LAYER_STYLE : { ...LAYER_STYLE, visibility: "hidden" }}>
      {AXIS_MARKS.map((style, index) => (
        <span key={index} data-engine-axis="" style={style} />
      ))}
      {places ? (
        <EngineSvgRoot testId="presentation-engine-table-svg">
          <g style={LAYER_WORDS_STYLE}>{groups}</g>
        </EngineSvgRoot>
      ) : null}
    </div>
  );
}

/** A cell's drawn box: as tall as the block its row is sized by (PowerPoint centres or bottom-aligns a cell's words on it, TRIAGE 137e); a vertical cell's columns across and its wrap length down. */
function engineCellBoxStyle(cell: EngineTableCell): CSSProperties {
  if (cell.vertical) {
    return {
      position: "relative",
      writingMode: "horizontal-tb",
      width: Math.round(cell.vertical.blockPt * PX_PER_PT * 1000) / 1000,
      height: Math.round(cell.vertical.lengthPt * PX_PER_PT * 1000) / 1000,
    };
  }
  return { position: "relative", width: "100%", height: Math.round(engineTableCellBoxPt(cell.layout) * PX_PER_PT * 1000) / 1000 };
}

/** A cell's words as SVG, in its box's own coordinates (its top left the origin). */
function engineCellNodes(cell: EngineTableCell, links: PresentationEngineLinks | null, linkSurface: "show" | "print" | null): ReactElement[] {
  if (cell.vertical) return engineVerticalCellNodes(cell, cell.vertical);
  const { layout } = cell;
  const nodes: ReactElement[] = [];
  layout.paragraphs.forEach((paragraph, paragraphIndex) => {
    paragraph.lines.forEach((line, lineIndex) => {
      const spans: ReactElement[] = [];
      // Text alignment Top: every stretch states its own y (`PresentationEngineLine`).
      const ownBaselines = line.segments.some((segment) => segment.baseline !== undefined);
      line.segments.forEach((segment, segmentIndex) => {
        if (segment.tab) return;
        const segmentY = ownBaselines ? Math.round((segment.baseline ?? line.baseline) * PX_PER_PT * 1000) / 1000 : undefined;
        const run = cell.paragraphs[paragraphIndex]?.[segment.run];
        const css = cell.runCss[paragraphIndex]?.[segment.run];
        const font = cell.fonts[paragraphIndex]?.[segment.run];
        if (!run || !css || !font) return;
        const caps = css.textTransform === "uppercase";
        const paint: CSSProperties = {
          fontFamily: font.stack,
          fontSize: Math.round(font.sizePt * (segment.small ? SMALL_CAPITAL_SHARE : 1) * PX_PER_PT * 1000) / 1000,
          fontWeight: font.weight,
          fontStyle: font.italic ? "italic" : "normal",
          textDecorationLine: css.textDecorationLine,
          textDecorationStyle: css.textDecorationStyle,
          ...cellRunSvgFill(css),
          ...(css.verticalAlign === "super" || css.verticalAlign === "sub" ? ({ baselineShift: css.verticalAlign } as CSSProperties) : {}),
        };
        const glyphs = segment.glyphs;
        if (typeof css.backgroundColor === "string" && css.backgroundColor) {
          spans.push(
            <rect key={`h${segmentIndex}`} x={segment.x * PX_PER_PT} y={line.top * PX_PER_PT} width={segment.width * PX_PER_PT} height={(line.bottom - line.top) * PX_PER_PT} fill={css.backgroundColor} />,
          );
        }
        const shown = (text: string) => (caps ? text.toUpperCase() : text);
        const segmentSpans: ReactElement[] = [];
        if (glyphs.every((glyph) => shown(glyph.text).length === 1)) {
          segmentSpans.push(
            <tspan key={segmentIndex} x={glyphs.map((glyph) => Math.round(glyph.x * PX_PER_PT * 1000) / 1000).join(" ")} y={segmentY} style={paint}>
              {glyphs.map((glyph) => shown(glyph.text)).join("")}
            </tspan>,
          );
        } else {
          glyphs.forEach((glyph, glyphIndex) => {
            segmentSpans.push(
              <tspan key={`${segmentIndex}-${glyphIndex}`} x={Math.round(glyph.x * PX_PER_PT * 1000) / 1000} y={segmentY} style={paint}>
                {shown(glyph.text)}
              </tspan>,
            );
          });
        }
        // A word's hyperlink in a cell, as in a text box (TRIAGE 181: the show's links, the print's PDF links).
        const link = run ? engineRunLink(run, links, linkSurface) : null;
        if (link) spans.push(<EngineRunLinkAnchor key={`a${segmentIndex}`} link={link}>{segmentSpans}</EngineRunLinkAnchor>);
        else spans.push(...segmentSpans);
      });
      // The paragraph's bullet or number (readings row 1036) on its first
      // line, on the line's baseline at the x the engine hung it.
      const marker = lineIndex === 0 && paragraph.marker ? cell.markers?.[paragraphIndex] : undefined;
      if (marker && paragraph.marker) {
        spans.unshift(
          <tspan
            key="marker"
            x={Math.round(paragraph.marker.x * PX_PER_PT * 1000) / 1000}
            style={{
              fontFamily: marker.font.stack,
              fontSize: Math.round(marker.font.sizePt * PX_PER_PT * 1000) / 1000,
              fontWeight: marker.font.weight,
              fontStyle: marker.font.italic ? "italic" : "normal",
              ...(marker.color !== undefined ? { fill: marker.color } : {}),
            }}
          >
            {marker.text}
          </tspan>,
        );
      }
      if (!spans.length) return;
      nodes.push(
        <g key={`${paragraphIndex}-${lineIndex}`}>
          {spans.filter((span) => span.type === "rect")}
          <text y={Math.round(line.baseline * PX_PER_PT * 1000) / 1000} style={{ whiteSpace: "pre", fontKerning: "none", fontVariantLigatures: "none" }}>
            {spans.filter((span) => span.type !== "rect")}
          </text>
        </g>,
      );
    });
  });
  return nodes;
}

/** A run's paint in the cell, as the horizontal cell draws it. */
function cellRunPaint(css: CSSProperties, font: OfficeTextFont): CSSProperties {
  return {
    fontFamily: font.stack,
    fontSize: Math.round(font.sizePt * PX_PER_PT * 1000) / 1000,
    fontWeight: font.weight,
    fontStyle: font.italic ? "italic" : "normal",
    textDecorationLine: css.textDecorationLine,
    textDecorationStyle: css.textDecorationStyle,
    ...cellRunSvgFill(css),
  };
}

/** A cell run's SVG fill: its colour, or its colour seen through at the exact opacity (readings row 1052). */
function cellRunSvgFill(css: CSSProperties): CSSProperties {
  const { fill, fillOpacity } = officeTextSvgFill(css);
  return { ...(fill !== undefined ? { fill: fill as CSSProperties["fill"] } : {}), ...(fillOpacity !== undefined ? { fillOpacity } : {}) };
}

/**
 * A cell of East Asian vertical words: each engine line a column, from the
 * right; each glyph where the engine put it down the column. The cell's own
 * box stands in vertical-rl (`tableCellTdStyle`), so this block is its columns'
 * width across (its anchor places them right, centre or left) and its wrap
 * length down; inside it the columns are drawn in vertical SVG text, upright
 * ideographs and turned Latin as the browser stands them on their central
 * baseline (`text-orientation: mixed`, the `vert` forms of the punctuation).
 */
function PresentationEngineVerticalCellText({
  cell,
  vertical,
}: {
  cell: EngineTableCell;
  vertical: NonNullable<EngineTableCell["vertical"]>;
}): ReactElement {
  return (
    <div
      data-testid="presentation-engine-table-cell"
      data-engine-vertical="true"
      {...{ [PRESENTATION_TEXT_ENGINE_ATTRIBUTE]: "laid" }}
      // Its columns' width across and its wrap length down, in the cell's
      // vertical-rl box: written horizontally itself, so these are its width
      // and height on the page.
      style={engineCellBoxStyle(cell)}
    >
      <EngineSvgRoot>{engineVerticalCellNodes(cell, vertical)}</EngineSvgRoot>
    </div>
  );
}

function engineVerticalCellNodes(cell: EngineTableCell, vertical: NonNullable<EngineTableCell["vertical"]>): ReactElement[] {
  const nodes: ReactElement[] = [];
  let column = 0;
  cell.layout.paragraphs.forEach((paragraph, paragraphIndex) => {
    paragraph.lines.forEach((line, lineIndex) => {
      const centre = vertical.centresPt[column];
      column += 1;
      if (centre === undefined) return;
      const x = Math.round((vertical.blockPt - centre) * PX_PER_PT * 1000) / 1000;
      const spans: ReactElement[] = [];
      line.segments.forEach((segment, segmentIndex) => {
        if (segment.tab) return;
        const run = cell.paragraphs[paragraphIndex]?.[segment.run];
        const css = cell.runCss[paragraphIndex]?.[segment.run];
        const font = cell.fonts[paragraphIndex]?.[segment.run];
        if (!run || !css || !font) return;
        const caps = css.textTransform === "uppercase";
        segment.glyphs.forEach((glyph, glyphIndex) => {
          // Drawn at the run's size from where the engine put it (P4-vert-win:
          // a 10.5 pt column's glyphs 10.5 pt, 10.5 pt apart).
          const drawnPt = verticalGlyphSizePt(font.sizePt * (segment.small ? SMALL_CAPITAL_SHARE : 1));
          const y = glyph.x;
          spans.push(
            <tspan key={`${segmentIndex}-${glyphIndex}`} x={x} y={Math.round(y * PX_PER_PT * 1000) / 1000} style={{ ...cellRunPaint(css, font), fontSize: Math.round(drawnPt * PX_PER_PT * 1000) / 1000 }}>
              {caps ? glyph.text.toUpperCase() : glyph.text}
            </tspan>,
          );
        });
      });
      if (!spans.length) return;
      nodes.push(
        <text
          key={`${paragraphIndex}-${lineIndex}`}
          style={{ whiteSpace: "pre", fontKerning: "none", fontVariantLigatures: "none", writingMode: "vertical-rl", textOrientation: "mixed" }}
        >
          {spans}
        </text>,
      );
    });
  });
  return nodes;
}

