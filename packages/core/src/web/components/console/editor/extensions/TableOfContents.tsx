"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createBackgroundLane, requestLaneFrame } from "../../../../lib/background-work";
import { newFontFacesOf } from "../../../../lib/font-face-news";
import { loadedFaceRanges, textDrawsCodePointIn } from "../native-document/paged/ledger/ledgerFontRanges";
import { followLinkHint } from "../native-document/pictureLink";
import { isMacPlatform } from "../../../../lib/mac-platform";
import { ptToPx } from "../../../../lib/office-units";
import { textHasEastAsian, wordSingleLineRatio } from "../native-document/noteTextStyle";
import { wordFontIsEastAsian } from "../native-document/wordFontMetrics";
import { useReferenceStyles } from "../native-document/useReferenceStyles";
import { documentPageNumberLabel, samePrintedPageLabels, withPrintedPageLabels } from "../native-document/documentPageNumbers";
import {
  referenceStyleCss,
  type ReferenceStyleId,
} from "../native-document/referenceStyles";
import { Node, mergeAttributes } from "@tiptap/core";
import type { NodeViewProps } from "@tiptap/react";
import { NodeViewWrapper } from "@tiptap/react";
import { reactNodeViewWithLivePosition } from "./reactNodeViewPosition";
import { useEditorSurfaceEditable } from "../useEditorSurfaceEditable";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { NodeSelection, Plugin, PluginKey, type EditorState, type Transaction } from "@tiptap/pm/state";
import { closeHistory } from "@tiptap/pm/history";
import { yUndoPluginKey } from "@tiptap/y-tiptap";
import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
  type CSSProperties,
  type ReactElement,
} from "react";
import { insideEditablePreviewLayer } from "../../../../lib/document-import/editable-first-pages";
import { watchIslandDraft, type IslandDraft } from "../../../../lib/editor/island-draft";
import {
  HELD_KEYS_ISLAND_EVENT,
  previewIslandsHeld,
  type HeldIslandReplay,
  type HeldKey,
} from "../../../../lib/editor/held-keys";
import { sameJsonData, sameJsonValue } from "../../../../lib/same-json-value";
import { useTranslations } from "../../../../../host/next-intl";
import { headingStyleCss, normalizeHeadingStyles } from "../../../../lib/document-heading-styles";
import {
  HEADING_TOC_ANCHOR_ID_ATTR,
  collectHeadingsFromDoc,
  collectTocEntriesFromDoc,
  collectTocRightToLeftIdsFromDoc,
  normalizeTocEntrySnapshot,
  normalizeTocHeadingLevel,
  resolveTocSourceLevel,
  sanitizeAnchorId,
  sanitizeTocEntryText,
  tocStyleLevelsOf,
  unlaidTocPageNumbers,
  type HeadingTraversalPolicy,
  type TocHeading,
  type TocLevelNormalizer,
} from "../native-document/tableOfContents";
import {
  normalizeTocSettings,
  tocEntryMaximumLevel,
  tocPageNumberOmittedLevels,
  tocSourceLevelResolver,
  type TocSettings,
} from "../native-document/referenceSettings";
import {
  PAGE_ROW_ATTR,
  PAGE_ROW_SLICE_ATTR,
  rowSliceStamp,
  rowSliceView,
} from "../native-document/paged/atomRowSlices";
import { updateRowSlicedNodeView } from "../native-document/paged/rowSliceNodeView";
import {
  TOC_CONTROL_TAB_ATTR,
  TocControlTab,
} from "../native-document/TocControlTab";
import { requestTocControl } from "../native-document/tocControlRequests";
import { generatedListLineGridPitch } from "../native-document/sectionLineGrid";
import { fragmentCarries } from "../native-document/paged/fragmentRoles";
import { officeFontSubstitution } from "../../../../lib/office-fonts/substitutes";

/**
 * Resolve the ProseMirror position of the heading that owns a given anchor id.
 *
 * The anchor ids are derived through the same pure helper the rendered list uses
 * (collectHeadings), so a click target always lines up with its entry label -
 * even for headings whose `anchor_id` attribute has not yet been back-filled.
 * Returns the position of the heading node, or null when no entry matches.
 */
/** The position of the heading a row (`anchorId`) of the TOC whose attrs are
 * `tocAttrs` names, by that TOC's own levels (the row click's own lookup). */
export function tocRowHeadingPos(
  doc: ProseMirrorNode,
  tocAttrs: unknown,
  anchorId: string,
): number | null {
  return findHeadingPos(doc, anchorId, tocSourceLevelResolver(normalizeTocSettings(tocAttrs)));
}

export function findHeadingPos(
  doc: ProseMirrorNode,
  anchorId: string,
  // The level normalizer MUST match the one `collectHeadings` was called with to
  // build the list (default = TOC 1–3; the outline pane passes the h1–h6
  // normalizer) — the by-index lookup below aligns the positions array with the
  // ids array, and both must filter the same level set or they desynchronize.
  normalizeLevel: TocLevelNormalizer = normalizeTocHeadingLevel,
  shouldDescend: HeadingTraversalPolicy = () => true,
): number | null {
  // Collect every eligible heading position in document order, then map them to
  // anchor ids via the SAME pure derivation the rendered list used
  // (collectHeadings). Matching by index guarantees the click target lines up
  // exactly with the entry label, even for de-duplicated or length-clamped ids.
  const positions: number[] = [];
  const styleLevelOf = tocStyleLevelsOf(doc.attrs);
  doc.descendants((node, pos) => {
    if (!shouldDescend(node.type.name)) return false;
    if (node.type.name !== "heading" && node.type.name !== "paragraph") {
      return true;
    }
    // A physical-page continuation is still the same logical heading.
    if (!fragmentCarries("headingEntry", node.attrs)) return true;
    if (
      resolveTocSourceLevel(node.type.name, node.attrs, normalizeLevel, styleLevelOf) !== null
    ) {
      positions.push(pos);
    }
    return true;
  });
  const ids = collectHeadingsFromDoc(doc, normalizeLevel, shouldDescend).map(
    (h) => h.id,
  );
  const index = ids.indexOf(anchorId);
  if (index >= 0 && index < positions.length) return positions[index];
  // A row Word cached names the heading by its `_Toc` bookmark, which an
  // imported heading keeps as its alias beside its own anchor id.
  let aliased: number | null = null;
  doc.descendants((node, pos) => {
    if (aliased !== null) return false;
    if (!shouldDescend(node.type.name)) return false;
    if (
      (node.type.name === "heading" || node.type.name === "paragraph") &&
      (node.attrs?.[HEADING_TOC_ANCHOR_ID_ATTR] === anchorId ||
        // A cached row's id is the alias as the snapshot slugs it
        // (`_Toc402299822` → `toc402299822`, normalizeTocEntrySnapshot).
        (typeof node.attrs?.[HEADING_TOC_ANCHOR_ID_ATTR] === "string" &&
          sanitizeAnchorId(node.attrs[HEADING_TOC_ANCHOR_ID_ATTR]) === anchorId))
    ) {
      aliased = pos;
      return false;
    }
    return true;
  });
  return aliased;
}

/** Compact, order-sensitive signature of a heading list for cheap equality. */
function tocSignature(headings: TocHeading[]): string {
  return headings
    .map((h) => [h.level, h.id, h.number ?? "", h.text, h.pageNumber ?? 1].join("|"))
    .join("\n");
}

/** What a leader is drawn with: Word draws its tab leader as the
 * character itself, repeated (the Leader list of the Tabs dialog). */
export const TOC_LEADER_CHARACTER: Record<string, string> = {
  dot: ".",
  middleDot: "\u00b7",
  hyphen: "-",
  underscore: "_",
  none: "",
};
export const TOC_LEADER_RUN = 400;

/** Narrowest leader that stays on the entry's last line (in ems); a shorter
 * gap sends the tab and the page number to a line of their own, as Word's
 * right tab does when the words reach the margin. */
const TOC_MIN_LEADER_EM = 0.6;

/** Word's right tab of a contents row (and of a table of figures' row) sits
 * half a point (10 twips) inside the text width (41 of 43 Word-written
 * tables in the round-trip corpus; the export writes the same stop). In CSS
 * px. The row still wraps at the text width, so the inset is also the room
 * a rounded width needs. */
export const TOC_RIGHT_TAB_INSET_PX = (0.5 * 96) / 72;

/**
 * Lay out every entry's leader: an entry is a paragraph (its words wrap at
 * the margins, as Word's TOC paragraph does) ending in a right tab at the
 * text width, so the leader runs from the end of its LAST line to the page
 * number at the right margin. The width is measured, row by row: all
 * leaders collapsed, all rows read, all widths written.
 */
/** `window.__docsRtlTocRowsOff = true` draws right-to-left rows left to right,
 * as before, for an A/B of one build. */
function rtlTocRowsOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsRtlTocRowsOff?: boolean }).__docsRtlTocRowsOff === true;
}

/** Word lays out in device units of 0.12 pt (its PDFs: 11 pt at 11.04, a
 * leader dot's advance a whole number of them). */
const WORD_DEVICE_UNIT_PT = 0.12;



















export function wordLeaderGapPt(numberEdgePt: number, rtl: boolean, glyphPt: number, sizePt: number): number {
  if (!(glyphPt > 0) || !(sizePt > 0) || !Number.isFinite(numberEdgePt)) return 0;
  const deviceSize = Math.max(WORD_DEVICE_UNIT_PT, Math.round(sizePt / WORD_DEVICE_UNIT_PT) * WORD_DEVICE_UNIT_PT);
  const cell = Math.max(1, Math.round((glyphPt * (deviceSize / sizePt)) / WORD_DEVICE_UNIT_PT)) * WORD_DEVICE_UNIT_PT;
  const epsilon = 1e-6;
  const gap = rtl
    ? Math.ceil(numberEdgePt / cell - epsilon) * cell - numberEdgePt
    : numberEdgePt - ((Math.floor(numberEdgePt / cell + epsilon) - 1) * cell + glyphPt);
  return gap > 0 && gap < cell + glyphPt ? gap : 0;
}

/**
 * The width Word gives a page number: each character's advance at Word's
 * device size, cut down to whole device units (toc-leader-grid: Times New
 * Roman 10 pt "17" is 9.84 pt in Word's layout, 9.96 in the face; with the
 * face's width the leader started a cell late in 2 of 54 rows).
 */
export function wordNumberWidthPt(advancesPt: readonly number[], sizePt: number): number {
  if (!(sizePt > 0)) return 0;
  const deviceSize = Math.max(WORD_DEVICE_UNIT_PT, Math.round(sizePt / WORD_DEVICE_UNIT_PT) * WORD_DEVICE_UNIT_PT);
  return advancesPt.reduce(
    (sum, advance) => sum + Math.floor((advance * (deviceSize / sizePt)) / WORD_DEVICE_UNIT_PT + 1e-6) * WORD_DEVICE_UNIT_PT,
    0,
  );
}

/** One measuring canvas a document: a canvas measures in its own
 * document's faces (a print copy's are not the editor's). */
const glyphCanvasByDocument = new WeakMap<Document, CanvasRenderingContext2D | null>();

/** The advances of `text`'s characters in the face of `style`, CSS px (null
 * where they cannot be measured). */
function glyphAdvancesPx(owner: Document, style: CSSStyleDeclaration, text: string): number[] | null {
  if (!glyphCanvasByDocument.has(owner)) {
    let created: CanvasRenderingContext2D | null = null;
    try {
      created = owner.createElement("canvas").getContext("2d");
    } catch {
      created = null;
    }
    glyphCanvasByDocument.set(owner, created);
  }
  const context = glyphCanvasByDocument.get(owner) ?? null;
  if (!context || !text) return null;
  // Measured at 1000 px and scaled: a face's advance at the drawn size may
  // come back rounded, and Word's cell rounds the exact one (Arial 14 pt's
  // dot is 32.505 device units: 33, where a hundredth less made it 32).
  const size = Number.parseFloat(style.fontSize);
  if (!(size > 0)) return null;
  context.font = `${style.fontStyle} ${style.fontWeight} 1000px ${style.fontFamily}`;
  const advances = Array.from(text).map((character) => (context.measureText(character).width * size) / 1000);
  return advances.every((advance) => advance > 0) ? advances : null;
}

/** The advance of a leader's character in its face, CSS px (null where it
 * cannot be measured). */
function leaderGlyphPx(leader: HTMLElement, style: CSSStyleDeclaration): number | null {
  const kind = leader.getAttribute("data-leader");
  const glyph = kind === "middleDot" ? "\u00b7" : kind === "hyphen" ? "-" : kind === null || kind === "dot" ? "." : null;
  return glyph === null ? null : (glyphAdvancesPx(leader.ownerDocument, style, glyph)?.[0] ?? null);
}

export function layoutTocLeaders(list: HTMLElement | null, options: { fromCollapsed?: boolean } = {}): void {
  if (!list) return;
  const rows = Array.from(list.querySelectorAll<HTMLElement>('.note-editor-toc__link[data-toc-tail="leader"]'));
  const leaders = rows.map((row) => row.querySelector<HTMLElement>(".note-editor-toc__leader"));
  // `fromCollapsed`: the leaders were measured in another document (a print's
  // copy of the sheets, its faces not the editor's). A leader sized for
  // narrower words pushes the last word onto a line of its own, where every
  
  // printed drew "مقدمة" over "الدليل....1", its Arabic in another face than
  // the editor's). Collapsed first, each row is read with its words alone.
  // A row that cannot be read (no box) keeps the width it came with.
  const copied = leaders.map((leader) => leader?.style.width ?? "");
  if (options.fromCollapsed) {
    for (const leader of leaders) if (leader) leader.style.width = "0px";
  }
  // Read every row with the leaders as they stand, then write the widths
  // that changed. A leader follows its words in the line, so its width moves
  // neither the words' last line nor the page number's width; collapsing
  // every leader first invalidated the page for every layout of every copy
  // of the table (WebKit, the 296-page book: ~40 s of forced layout).
  const widths = rows.map((row, index) => {
    if (!leaders[index] || row.offsetWidth === 0) return null;
    const box = row.getBoundingClientRect();
    if (box.width === 0) return null;
    // The page may be zoomed: screen px over the row's own px. Its own width
    // is the computed one: offsetWidth is a whole pixel, and a 649.33px row
    // read as 649 shortened every leader by a quarter pixel.
    const style = getComputedStyle(row);
    const px = (value: string) => Number.parseFloat(value) || 0;
    const ownWidth =
      style.boxSizing === "border-box"
        ? px(style.width)
        : px(style.width) +
          px(style.paddingLeft) +
          px(style.paddingRight) +
          px(style.borderLeftWidth) +
          px(style.borderRightWidth);
    const scale = box.width / (ownWidth > 0 ? ownWidth : row.offsetWidth);
    const contentLeft =
      box.left + (Number.parseFloat(style.paddingLeft) + Number.parseFloat(style.borderLeftWidth)) * scale;
    const contentRight =
      box.right - (Number.parseFloat(style.paddingRight) + Number.parseFloat(style.borderRightWidth)) * scale;
    const label = row.querySelector<HTMLElement>(".note-editor-toc__entry-label");
    const rects = label ? label.getClientRects() : null;
    const lastLine = rects && rects.length > 0 ? rects[rects.length - 1] : null;
    const page = row.querySelector<HTMLElement>(".note-editor-toc__page-number");
    const pageWidth = page ? page.getBoundingClientRect().width : 0;
    const em = Number.parseFloat(style.fontSize) * scale;
    // The gap Word leaves between the leader's last dot and the number
    // (wordLeaderGapPt), from the page's left edge; the leader keeps its
    // width, so the number stays at the tab stop.
    const sheet = row.closest("article[data-page-sheet]");
    const leader = leaders[index]!;
    const leaderStyle = getComputedStyle(leader);
    const glyphPx = sheet ? leaderGlyphPx(leader, leaderStyle) : null;
    const sheetLeft = sheet ? sheet.getBoundingClientRect().left : 0;
    // The number's edge where Word puts it: at the tab stop, its width
    // Word's (wordNumberWidthPt), else the drawn one.
    const pageStyle = glyphPx !== null && page ? getComputedStyle(page) : null;
    const pageAdvances = pageStyle ? glyphAdvancesPx(row.ownerDocument, pageStyle, page!.textContent ?? "") : null;
    const toPt = (cssPx: number) => (cssPx * 72) / 96;
    const numberWidthPt = pageAdvances
      ? wordNumberWidthPt(pageAdvances.map(toPt), toPt(Number.parseFloat(pageStyle!.fontSize)))
      : toPt(pageWidth / scale);
    // The leader's box ends at the number as drawn: its padding is the room
    // from there to Word's last dot, Word's gap plus what Word's number is
    // wider than the drawn one.
    // Word's number stands one device unit right of the tab stop, in either
    // direction (toc-leader-grid: "5" from 72.62 at a 72.5 pt tab right to
    // left, to 522.96 at 522.8 left to right; without it the first dot of a
    // right-to-left row came a cell early in 1 of 54 rows).
    const gapPx = (tab: number, rtl: boolean) =>
      glyphPx === null
        ? 0
        : Math.max(
            0,
            ((wordLeaderGapPt(
              toPt((tab - sheetLeft) / scale) + WORD_DEVICE_UNIT_PT + (rtl ? numberWidthPt : -numberWidthPt),
              rtl,
              toPt(glyphPx),
              toPt(Number.parseFloat(leaderStyle.fontSize)),
            ) +
              numberWidthPt) *
              96) /
              72 -
              pageWidth / scale,
          );
    // A right-to-left row's words end on the left of their last line, and its
    // tab stop stands in from the left margin (nativeRowCss). The words' left
    // end is the leftmost of the boxes on that line: words of two directions
    // ("PDF دليل"), or a space drawn in another face, are cut into boxes the
    // browser does not list in reading order, and the last one listed was the
    // right-hand word -- the leader came out a word too long and pushed the
    
    // the server prints).
    if (style.direction === "rtl") {
      const rtlStop = contentLeft + TOC_RIGHT_TAB_INSET_PX * scale;
      let wordsLeft = lastLine ? lastLine.left : contentRight;
      if (rects && rects.length > 1) {
        const lowest = Array.from(rects).reduce((low, rect) => (rect.top > low.top ? rect : low));
        for (const rect of Array.from(rects)) {
          if (rect.width > 0 && rect.bottom > lowest.top + lowest.height / 2 && rect.left < wordsLeft) wordsLeft = rect.left;
        }
      }
      let rtlWidth = wordsLeft - rtlStop - pageWidth;
      if (rtlWidth < em * TOC_MIN_LEADER_EM) rtlWidth = contentRight - rtlStop - pageWidth;
      const width = Math.max(0, rtlWidth / scale);
      return { width, gap: Math.min(width, gapPx(rtlStop, true)), rtl: true };
    }
    const tabStop = contentRight - TOC_RIGHT_TAB_INSET_PX * scale;
    let width = tabStop - (lastLine ? lastLine.right : contentLeft) - pageWidth;
    if (width < em * TOC_MIN_LEADER_EM) width = tabStop - contentLeft - pageWidth;
    const ownWidthPx = Math.max(0, width / scale);
    return { width: ownWidthPx, gap: Math.min(ownWidthPx, gapPx(tabStop, false)), rtl: false };
  });
  widths.forEach((measured, index) => {
    const leader = leaders[index];
    if (leader && measured === null && options.fromCollapsed) leader.style.width = copied[index] ?? "";
    if (!leader || measured === null) return;
    const value = `${measured.width}px`;
    if (leader.style.width !== value) leader.style.width = value;
    // The leader's run of dots (TocLeader) stands at the number's side of
    // its box, the gap Word leaves before them away from it: the leader's
    // width and the number's place do not change.
    const gap = measured.gap > 0 ? `${measured.gap}px` : "";
    if (leader.style.getPropertyValue("--toc-leader-gap") !== gap) {
      if (gap) leader.style.setProperty("--toc-leader-gap", gap);
      else leader.style.removeProperty("--toc-leader-gap");
    }
    const from = measured.rtl ? "left" : null;
    if (leader.getAttribute("data-leader-from") !== from) {
      if (from) leader.setAttribute("data-leader-from", from);
      else leader.removeAttribute("data-leader-from");
    }
  });
}








export function TocLeader({ leader, className }: { leader: string; className?: string }) {
  return (
    <span
      className={className ? `${className} note-editor-toc__leader` : "note-editor-toc__leader"}
      data-leader={leader}
      data-leader-run=""
      aria-hidden
    >
      <span className="note-editor-toc__leader-run">{(TOC_LEADER_CHARACTER[leader] ?? "").repeat(TOC_LEADER_RUN)}</span>
    </span>
  );
}

/**
 * A numbered heading's row is its number, a tab, its words: Word sets a left
 * tab stop past the number, at the first whole multiple of the row's
 * character width that leaves at least one character's room after it
 * ("2" -> 2, "2.1" -> 3, "2.1.1" -> 4 widths from the row's indent, measured
 * in Word 16.86). The number box takes that width.
 */
const TOC_WORD_LINE_ATTR = "data-toc-word-line";

/**
 * Each row of a table Word wrote (its heading, and the blank paragraph its
 * field ends in) set on Word's single line for its face, times the
 * document's line multiple, as the imported body's paragraphs are: CSS
 * `line-height: 1` is the font size, a line Word draws taller (Cambria
 * 12 pt: 14.06 pt, corpus R44-D15's 30 rows came out 61 pt short; R12-D12's
 * "Contents" in Calibri Light 16 pt at 1.08 is 20.95 pt in Word, 17.3 pt as
 * CSS drew it). A row whose look states its own line height keeps it; a face
 * not measurable yet is left to the CSS.
 */
/**
 * The Word line each row of a table was last laid out with, per editor, by
 * the row's heading. A row the ledger moves to another page is drawn by
 * another copy of the table, freshly: written from its first render, its
 * height is there before anything measures it. Laid out only after paint,
 * the copy on a page just reached was read at the bare CSS line (13.33 px
 * for 21.73 px) and its last row fitted the page before; there it measured
 * true, did not, and went back (the 296-page book's rows 266/267 and
 * 382/383, every page of the table once).
 */
const tocWordLineCache = new WeakMap<Element, Map<string, number>>();

export function tocWordLineHeightFor(editorRoot: Element | null | undefined, rowId: string): number | undefined {
  return editorRoot ? tocWordLineCache.get(editorRoot)?.get(rowId) : undefined;
}

/**
 * A row's Word single line, per em. East Asian text in a Latin-first row is
 * set in the row's East Asian face, so the line is the taller of the Latin
 * face's line and that face's (DocumentPageSetup's wordGridRunFaces rule for
 * body lines). Reading the East Asian 1.3x off the Latin face instead made
 * Calibri rows 1.587 em: on R25-D12's 15.6 pt grid each CJK row took two
 * pitches where Word gives one (宋体 10.5 pt, 1.2933 em).
 */
function tocRowSingleLineRatio(doc: Document, family: string, eastAsianText: boolean): number | null {
  if (!eastAsianText) return wordSingleLineRatio(doc, family, false);
  const eastAsianFace = family
    .split(",")
    .map((token) => token.trim().replace(/^["']|["']$/g, ""))
    .find((token) => token && wordFontIsEastAsian(token));
  if (!eastAsianFace) return wordSingleLineRatio(doc, family, true);
  const latin = wordSingleLineRatio(doc, family, false);
  const eastAsian = wordSingleLineRatio(doc, eastAsianFace, true);
  if (!latin || !eastAsian) return null;
  return Math.max(latin, eastAsian);
}

/** A row's "At least" line height, px (a native row's `lineHeightRule`). */
const TOC_LINE_AT_LEAST_VAR = "--toc-line-at-least";

export function layoutTocWordLines(list: HTMLElement | null): void {
  const root = list?.parentElement;
  if (!list || !root) return;
  const editorRoot = list.closest(".ProseMirror");
  let cache = editorRoot ? tocWordLineCache.get(editorRoot) : undefined;
  if (editorRoot && !cache) tocWordLineCache.set(editorRoot, (cache = new Map()));
  const lines = [
    ...Array.from(root.querySelectorAll<HTMLElement>(":scope > .note-editor-toc__heading")),
    ...Array.from(list.querySelectorAll<HTMLElement>(".note-editor-toc__item")),
    ...Array.from(root.querySelectorAll<HTMLElement>(":scope > .note-editor-toc__field-end")),
  ];
  const doc = list.ownerDocument;
  // Writes after all reads, and only the lines whose height changed. What a
  // line's Word line is read from (its size, faces, the document's multiple
  // and grid) does not depend on the line height written here, so a line
  // laid out before is read as it stands: clearing every row's height to
  // read it invalidated the whole table on every layout of every copy, even
  // when no row changed (OI29500's long table, at each font arriving).
  const set = lines.filter((line) => line.hasAttribute(TOC_WORD_LINE_ATTR) || !line.style.lineHeight);
  const heights = set.map((line) => {
    const style = getComputedStyle(line);
    const size = Number.parseFloat(style.fontSize);
    const multiple = Number.parseFloat(style.getPropertyValue("--doc-default-line-height"));
    if (!(size > 0) || !(multiple > 0) || multiple > 10) return null;
    const ratio = tocRowSingleLineRatio(doc, style.fontFamily, textHasEastAsian(line.textContent ?? ""));
    if (!ratio || !(ratio > 0)) return null;
    // On a document line grid a row takes whole grid lines, as the body's
    // paragraphs do (DocumentPageSetup's grid projection: its natural line,
    // at least one pitch, rounded up to whole pitches). Word 16.86, corpus
    // R38-D26 (grid 18 pt): its 12 pt TOC 1 rows stand 24.15 pt apart, one
    // 18 pt line and 6 pt before; set on the font's line they were 16.8 pt.
    // The title keeps its line (Word sets R38-D26's within 0.5 pt of it).
    const pitch = tocGridPitchPx(line);
    if (pitch > 0 && !line.classList.contains("note-editor-toc__heading")) {
      return Math.max(1, Math.ceil(Math.max(pitch, ratio * size) / pitch - 0.000_001)) * pitch;
    }
    const floor = Number.parseFloat(style.getPropertyValue(TOC_LINE_AT_LEAST_VAR)) || 0;
    return Math.max(ratio * size * multiple, floor);
  });
  set.forEach((line, index) => {
    const height = heights[index];
    // Not measurable now (a face still loading): it keeps the line it had.
    if (height === null) return;
    const value = `${height}px`;
    if (line.style.lineHeight !== value) line.style.lineHeight = value;
    if (!line.hasAttribute(TOC_WORD_LINE_ATTR)) line.setAttribute(TOC_WORD_LINE_ATTR, "");
    const rowId = line.getAttribute(TOC_ROW_ID_ATTR);
    if (cache && rowId) cache.set(rowId, height);
  });
}

/** The heading a row of the table stands for (tocWordLineCache). */
const TOC_ROW_ID_ATTR = "data-toc-row-id";

/** The document line grid's pitch (px) a TOC row is laid on, or 0 for none. */
/** The grid pitch (px) the rows of a table of contents are set on when the
 * body is off the grid (generatedListLineGridPitch). */
const TOC_GRID_PITCH_ATTR = "data-toc-grid-pitch";

function tocGridPitchPx(line: HTMLElement): number {
  if (line.closest('[data-snap-to-grid="false"]')) return 0;
  if (!line.closest('[data-doc-grid="lines"]')) {
    // The body is off the grid but the table's own rows are on it
    // (generatedListLineGridPitch).
    const own = Number.parseFloat(line.closest(".note-editor-toc")?.getAttribute(TOC_GRID_PITCH_ATTR) ?? "");
    return Number.isFinite(own) && own > 0 ? own : 0;
  }
  const pitch = Number.parseFloat(getComputedStyle(line).getPropertyValue("--doc-grid-pitch"));
  return Number.isFinite(pitch) && pitch > 0 ? pitch : 0;
}

export function layoutTocNumbers(list: HTMLElement | null): void {
  if (!list) return;
  const numbers = Array.from(list.querySelectorAll<HTMLElement>(".note-editor-toc__number"));
  if (numbers.length === 0) return;
  for (const number of numbers) number.style.width = "";
  const widths = numbers.map((number) => {
    const natural = number.offsetWidth;
    const em = Number.parseFloat(getComputedStyle(number).fontSize);
    if (!(em > 0)) return null;
    return (Math.floor((natural + em) / em) + 1) * em;
  });
  widths.forEach((width, index) => {
    if (width !== null) numbers[index].style.width = `${width}px`;
  });
}

function tocLevelOmitsPageNumber(settings: TocSettings, level: number): boolean {
  const omitted = tocPageNumberOmittedLevels(settings);
  return omitted !== null && level >= omitted[0] && level <= omitted[1];
}

type TocEntryContentProps = {
  heading: TocHeading;
  settings: TocSettings;
  fallback: string;
  /** The number the heading's page prints (its section's Start at / format). */
  pageLabel: string;
  /** Present while the document is editable: a table of contents is text in
   * Word, and what is typed into an entry stays until the whole table is
   * updated ("Update page numbers only" keeps it). Stable across renders. */
  onEditEntry?: (anchorId: string, text: string) => void;
  /** Each keystroke in the entry: its leader is laid out again. Stable. */
  onTextInput?: () => void;
  /** The caret left the entry (after its last writing). Stable. */
  onEntryLeft?: () => void;
  /** Undo or Redo pressed with the caret in the entry, its typing written
   * first: the document's own, never the browser's for the entry's text. Stable. */
  onEntryHistory?: (redo: boolean) => void;
  /** False where the entry is not opened for typing though the document is
   * editable: an import's first pages (lib/editor/held-keys, the island's
   * keys are the window's until the page's editor types them here). */
  entryEditable?: boolean;
};

/**
 * What an entry last wrote to the document, by its label: typing that rests
 * is written (below), and the leaving of the entry writes only what was not
 * written yet. Absent: what the entry is drawn with.
 */
const tocEntryWritten = new WeakMap<HTMLElement, string>();

/** `window.__docsIslandCommitPerKeyOff = true`: typing that rests in an entry
 * is not written; it is when the entry is left (blur, Enter, Escape) as
 * before, and when the page is hidden, closed or saved or the entry goes. */
function tocEntryWritesAtRest(): boolean {
  return !(typeof window !== "undefined" &&
    (window as Window & { __docsIslandCommitPerKeyOff?: boolean }).__docsIslandCommitPerKeyOff === true);
}

/** Counts only, never the words (`window.__docsIslandTrace`). */
function tocIslandTrace(step: string): void {
  if (typeof window === "undefined") return;
  const holder = window as Window & { __docsIslandTrace?: string[] };
  (holder.__docsIslandTrace ??= []).push(`${Math.round(performance.now())}:${step}`);
  if (holder.__docsIslandTrace.length > 80) holder.__docsIslandTrace.shift();
}

/** Writes the entry's typed text to the document unless it is what the entry
 * last wrote (or, never written, what it is drawn with: `drawn`). */
function writeTocEntryLabel(label: HTMLElement, drawn: string, write: (text: string) => void): boolean {
  const typed = sanitizeTocEntryText(label.textContent ?? "");
  if (typed === (tocEntryWritten.get(label) ?? drawn)) return false;
  tocEntryWritten.set(label, typed);
  write(typed);
  return true;
}

/** The caret of `label` after `offset` characters of its text. */
function placeTocEntryCaret(label: HTMLElement, offset: number): void {
  const doc = label.ownerDocument;
  const selection = doc.getSelection();
  if (!selection) return;
  const range = doc.createRange();
  const walker = doc.createTreeWalker(label, 4 /* NodeFilter.SHOW_TEXT */);
  let left = Math.max(0, offset);
  let last: Text | null = null;
  let placed = false;
  for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null) {
    last = text;
    if (left <= text.data.length) {
      range.setStart(text, left);
      placed = true;
      break;
    }
    left -= text.data.length;
  }
  if (!placed) {
    if (last) range.setStart(last, last.data.length);
    else range.selectNodeContents(label);
  }
  range.collapse(true);
  selection.removeAllRanges();
  selection.addRange(range);
}

/** One edit at the caret of `label`, as the keyboard makes it: by the browser's
 * own editing where it has one (an `input` event of its own), else on the text
 * with the `input` event told. */
function editTocEntryAtCaret(label: HTMLElement, edit: { insert: string } | { remove: "back" | "forward" }): void {
  const doc = label.ownerDocument;
  const command = "insert" in edit ? "insertText" : edit.remove === "back" ? "delete" : "forwardDelete";
  try {
    if (typeof doc.execCommand === "function" && doc.execCommand(command, false, "insert" in edit ? edit.insert : undefined)) return;
  } catch {
    // no editing of its own here: on the text below
  }
  const selection = doc.getSelection();
  if (!selection || selection.rangeCount === 0 || !label.contains(selection.anchorNode)) return;
  const range = selection.getRangeAt(0);
  const caretAt = (node: globalThis.Node, at: number) => {
    const caret = doc.createRange();
    caret.setStart(node, at);
    caret.collapse(true);
    selection.removeAllRanges();
    selection.addRange(caret);
  };
  if (!range.collapsed) range.deleteContents();
  const node = range.startContainer;
  const at = range.startOffset;
  if ("insert" in edit) {
    if (node.nodeType === 3) {
      (node as Text).insertData(at, edit.insert);
      caretAt(node, at + edit.insert.length);
    } else {
      const text = doc.createTextNode(edit.insert);
      node.insertBefore(text, node.childNodes[at] ?? null);
      caretAt(text, edit.insert.length);
    }
  } else {
    if (node.nodeType !== 3) return;
    const text = node as Text;
    if (edit.remove === "back" ? at === 0 : at >= text.data.length) return;
    const from = edit.remove === "back" ? at - 1 : at;
    text.deleteData(from, 1);
    caretAt(text, from);
  }
  const Input = doc.defaultView?.InputEvent ?? doc.defaultView?.Event;
  if (Input) label.dispatchEvent(new Input("input", { bubbles: true }));
}

/**
 * One stay in an entry (the caret coming to its leaving) is one step of Undo,
 * however many times its typing rested and was written meanwhile. The stay's
 * first writing opens a step of its own (`time` null: the transaction's time
 * is the stay's); each later one carries that time, so the document's history
 * keeps it with the first (same node, no time between them).
 */
export function tocEntryEditTransaction(
  state: EditorState,
  pos: number,
  attrs: Record<string, unknown>,
  stayTime: number | null,
): Transaction {
  const tr = stayTime === null ? closeHistory(state.tr) : state.tr.setTime(stayTime);
  return tr.setNodeMarkup(pos, undefined, attrs);
}

/**
 * Dispatches a writing of an entry as `tocEntryEditTransaction` makes it, for
 * the shared document's Undo too (its manager, where the page has one): the
 * stay's first writing ends what it was capturing, each later one is captured
 * with it whatever time the typing rested between them. Returns the stay's
 * time (the first writing's).
 */
export function dispatchTocEntryEdit(
  view: { state: EditorState; dispatch: (tr: Transaction) => void },
  pos: number,
  attrs: Record<string, unknown>,
  stayTime: number | null,
): number {
  const tr = tocEntryEditTransaction(view.state, pos, attrs, stayTime);
  const manager = yUndoPluginKey.getState(view.state)?.undoManager as
    | { stopCapturing: () => void; captureTimeout: number }
    | undefined;
  if (stayTime === null || !manager) {
    manager?.stopCapturing();
    view.dispatch(tr);
    return stayTime ?? tr.time;
  }
  const timeout = manager.captureTimeout;
  manager.captureTimeout = Number.POSITIVE_INFINITY;
  try {
    view.dispatch(tr);
  } finally {
    manager.captureTimeout = timeout;
  }
  return stayTime;
}

/** The entry was left: what is typed next, anywhere, is a step of its own. */
export function endTocEntryStay(state: EditorState): void {
  (yUndoPluginKey.getState(state)?.undoManager as { stopCapturing: () => void } | undefined)?.stopCapturing();
}

let lastTocNotReady = "";

/** Whether `label` is drawn where a reader sees it (it can take the focus). */
function tocEntryShown(label: HTMLElement): boolean {
  try {
    const check = (label as HTMLElement & { checkVisibility?: (options?: { visibilityProperty?: boolean }) => boolean }).checkVisibility;
    if (typeof check === "function") return check.call(label, { visibilityProperty: true });
    return (label.ownerDocument.defaultView?.getComputedStyle(label).visibility ?? "visible") !== "hidden";
  } catch {
    return true;
  }
}

/**
 * Types `keys`, held by the window while the first pages of an import showed
 * this entry (lib/editor/held-keys), into the entry after `offset` characters:
 * the entry takes the focus with its caret there, each key is typed as the
 * keyboard types it (so the entry's own writing of each key runs), and what
 * stands in the entry is written through `write` -- a change of the document
 * made by its author, as typing here is. The caret stays after the last key.
 */
export function typeHeldKeysIntoTocEntry(
  label: HTMLElement,
  offset: number,
  keys: readonly HeldKey[],
  drawn: string,
  write: (text: string) => void,
): number {
  if (!label.isContentEditable) {
    // The page turned editable this moment and the entry is not drawn so yet
    // (it is at the next render): opened now, the keys typed after these have
    // their place at once.
    try {
      label.contentEditable = "plaintext-only";
    } catch {
      label.contentEditable = "true";
    }
    if (label.contentEditable !== "plaintext-only" && label.contentEditable !== "true") label.setAttribute("contenteditable", "true");
  }
  // Not shown yet (the page's first layout holds its sheets hidden): nothing
  // hidden takes the focus. -2: the page is still opening, the caller holds
  // the keys and asks again, and the entry's own time has not begun.
  if (label.isConnected && !tocEntryShown(label)) {
    if (lastTocNotReady !== "hidden") tocIslandTrace("toc-entry-replay not-ready hidden");
    lastTocNotReady = "hidden";
    return -2;
  }
  label.focus({ preventScroll: true });
  placeTocEntryCaret(label, Math.min(offset, (label.textContent ?? "").length));
  // The entry has the keyboard and the caret, or nothing is typed and nothing
  
  // 119, live build of this change: the entry was not drawn typable at the
  // hand-over, twelve keys were counted as typed with its text unchanged, and
  // they and the forty-three after them were nowhere.
  const doc = label.ownerDocument;
  const caretIn = () => {
    const selection = doc.getSelection();
    return doc.activeElement === label && !!selection && selection.rangeCount > 0 && label.contains(selection.anchorNode);
  };
  if (!label.isConnected || !caretIn()) {
    // Why, once for each different reason (asked again every 50 ms).
    const active = doc.activeElement;
    let shown = "?";
    try {
      shown = doc.defaultView?.getComputedStyle(label).visibility ?? "?";
    } catch {
      // no style here
    }
    const why = `toc-entry-replay not-ready connected=${label.isConnected} editable=${label.isContentEditable} active=${active === label ? "entry" : active === doc.body || !active ? "body" : active.tagName.toLowerCase()} shown=${shown} boxes=${label.getClientRects().length}`;
    if (why !== lastTocNotReady) tocIslandTrace(why);
    lastTocNotReady = why;
    return -1;
  }
  lastTocNotReady = "";
  // A key is typed when the entry's text changed with it; the first that
  // changes nothing ends the run here (the keys from it on are the body's).
  let done = 0;
  let typed = 0;
  for (const key of keys) {
    if (key.kind === "text") {
      if (key.text.length > 0) {
        const before = label.textContent ?? "";
        editTocEntryAtCaret(label, { insert: key.text });
        if ((label.textContent ?? "") === before) break;
        typed += key.text.length;
      }
    } else if (key.kind === "backspace") editTocEntryAtCaret(label, { remove: "back" });
    else if (key.kind === "delete") editTocEntryAtCaret(label, { remove: "forward" });
    // Enter, Tab, an arrow or a shortcut held with them: an entry is one line
    // and leaving it would send the keys after it nowhere; the typing stays.
    done += 1;
    // This key is in (typed once, never again); the caret gone from the entry
    // after it (the entry drawn anew under the typing) ends the run.
    if (!caretIn()) break;
  }
  const wrote = writeTocEntryLabel(label, drawn, write);
  tocIslandTrace(`toc-entry-replay keys=${typed} done=${done}/${keys.length} wrote=${wrote}`);
  return done;
}













export function tocRowPressedOffWords(event: Event): HTMLElement | null {
  const press = event as MouseEvent;
  if (event.type !== "mousedown" || press.button !== 0 || press.metaKey || press.ctrlKey || press.shiftKey || press.altKey) return null;
  const target = event.target;
  if (!(target instanceof Element)) return null;
  if (target.closest("[data-toc-entry-text]") || target.closest(`[${TOC_CONTROL_TAB_ATTR}]`)) return null;
  return tocEntryOpenForTyping(target.closest<HTMLElement>(`[${TOC_ROW_ID_ATTR}]`));
}

/** The row's entry, when it is open for typing. */
function tocEntryOpenForTyping(row: Element | null | undefined): HTMLElement | null {
  const label = row?.querySelector<HTMLElement>("[data-toc-entry-text][contenteditable]") ?? null;
  return label && label.getAttribute("contenteditable") !== "false" ? label : null;
}











export function takeTocRowPressOffWords(event: Event): boolean {
  const label = tocRowPressedOffWords(event);
  if (!label) return false;
  event.preventDefault();
  label.focus({ preventScroll: true });
  placeTocEntryCaret(label, (label.textContent ?? "").length);
  tocIslandTrace("toc-row-press entry-end");
  return true;
}

/** A click is a press let go within this many pixels of where it went down
 * (more is a drag: the reader selecting, as everywhere in the document). */
const TOC_CLICK_SLOP_PX = 3;

// The plain press inside a table and outside its rows that is still down: the
// entry whose line is nearest to it, and where it went down.
let tocPressOutsideRows: { label: HTMLElement; x: number; y: number } | null = null;
// The click just taken for an entry (the editor is told not to read it too).
let tocClickOutsideRowsTaken = false;




















export function noteTocPressOutsideRows(event: Event): void {
  tocPressOutsideRows = null;
  tocClickOutsideRowsTaken = false;
  const press = event as MouseEvent;
  if (event.type !== "mousedown" || press.button !== 0 || press.detail > 1 || press.metaKey || press.ctrlKey || press.shiftKey || press.altKey) return;
  const target = event.target;
  if (!(target instanceof Element)) return;
  if (target.closest("[data-toc-entry-text]") || target.closest(`[${TOC_CONTROL_TAB_ATTR}]`) || target.closest(`[${TOC_ROW_ID_ATTR}]`)) return;
  const table = target.closest<HTMLElement>(".note-editor-toc");
  if (!table) return;
  let nearest: HTMLElement | null = null;
  let nearestBy = Infinity;
  for (const candidate of Array.from(table.querySelectorAll<HTMLElement>(`[${TOC_ROW_ID_ATTR}]`))) {
    const label = tocEntryOpenForTyping(candidate);
    if (!label) continue;
    const box = candidate.getBoundingClientRect();
    const by = press.clientY < box.top ? box.top - press.clientY : press.clientY > box.bottom ? press.clientY - box.bottom : 0;
    if (by < nearestBy) {
      nearest = label;
      nearestBy = by;
    }
  }
  if (nearest) tocPressOutsideRows = { label: nearest, x: press.clientX, y: press.clientY };
}

/**
 * The press `noteTocPressOutsideRows` remembered, let go: where it went down
 * (a click) the nearest entry takes the focus -- from wherever the browser
 * had moved it -- with the caret after its last character; moved (a drag) it
 * is the reader's selection and nothing is done. True when taken.
 */
export function takeTocClickOutsideRows(event: Event): boolean {
  const press = tocPressOutsideRows;
  tocPressOutsideRows = null;
  const up = event as MouseEvent;
  if (!press || event.type !== "mouseup" || up.button !== 0 || up.detail > 1) return false;
  if (Math.abs(up.clientX - press.x) > TOC_CLICK_SLOP_PX || Math.abs(up.clientY - press.y) > TOC_CLICK_SLOP_PX) return false;
  const { label } = press;
  if (!label.isConnected || !label.hasAttribute("contenteditable") || label.getAttribute("contenteditable") === "false") return false;
  label.focus({ preventScroll: true });
  placeTocEntryCaret(label, (label.textContent ?? "").length);
  tocClickOutsideRowsTaken = true;
  tocIslandTrace("toc-row-press nearest-entry-end");
  return true;
}

/** The editor's reading of a press: a row's, off its words, is the entry's;
 * a click in the table outside its rows is the nearest entry's, and is not
 * read by the editor as a click on the table (which selects it as a node). */
export const tocRowPressPlugin = () => new Plugin({
  key: new PluginKey("tocRowPressOffWords"),
  props: {
    handleDOMEvents: {
      mousedown: (view, event) => {
        if (!view.editable) return false;
        if (takeTocRowPressOffWords(event)) return true;
        noteTocPressOutsideRows(event);
        return false;
      },
      mouseup: (view, event) => {
        if (view.editable) takeTocClickOutsideRows(event);
        return false;
      },
    },
    handleClick: () => {
      const taken = tocClickOutsideRowsTaken;
      tocClickOutsideRowsTaken = false;
      return taken;
    },
  },
});

/**
 * One entry's text, leader and page number. The table renders every entry on
 * each of its updates; while a long document is laid out it updates on every
 * pass, and the 298-page book's table rendered an entry 58,000 times in 305
 * commits. An entry whose heading, look and page number are what they were is
 * not rendered again (its handlers are stable: they reach the table's latest).
 */
export const TocEntryContent = memo(TocEntryContentImpl, (previous, next) =>
  previous.pageLabel === next.pageLabel &&
  previous.fallback === next.fallback &&
  Boolean(previous.onEditEntry) === Boolean(next.onEditEntry) &&
  (previous.entryEditable !== false) === (next.entryEditable !== false) &&
  previous.onTextInput === next.onTextInput &&
  sameJsonValue(previous.heading, next.heading) &&
  sameJsonValue(previous.settings, next.settings));

function TocEntryContentImpl({
  heading,
  settings,
  fallback,
  pageLabel,
  onEditEntry,
  onTextInput,
  onEntryLeft,
  onEntryHistory,
  entryEditable,
}: TocEntryContentProps) {
  const drawn = heading.text || fallback;
  const opened = Boolean(onEditEntry) && entryEditable !== false;
  // Read by the handlers of a label kept as it was drawn (below): the latest.
  const latest = useRef({ drawn, onEditEntry, id: heading.id, onTextInput, onEntryLeft, onEntryHistory });
  latest.current = { drawn, onEditEntry, id: heading.id, onTextInput, onEntryLeft, onEntryHistory };
  const labelRef = useRef<HTMLSpanElement | null>(null);
  /** The entry is being typed into: it holds words React did not draw. */
  const typing = useRef(false);
  /** What the entry read when the caret came: Escape puts it back. */
  const textAtFocus = useRef<string | null>(null);
  const draft = useRef<IslandDraft | null>(null);
  const keptLabel = useRef<ReactElement | null>(null);
  /** Counts the label's drawings anew after Undo or Redo pressed in it. */
  const drawnAnew = useRef(0);
  const caretBack = useRef(false);
  useLayoutEffect(() => {
    if (!caretBack.current) return;
    caretBack.current = false;
    const anew = labelRef.current;
    if (!anew || !anew.isConnected) return;
    anew.focus({ preventScroll: true });
    placeTocEntryCaret(anew, (anew.textContent ?? "").length);
  });
  const [, drawAgain] = useReducer((count: number) => count + 1, 0);
  // An entry was written to the document only when it was left (blur). Typed
  // into and then never left -- the window closed, the page reloaded, the view
  // taken down with the caret in it -- its words were in no transaction and in
  
  // footer's draft is (lib/editor/island-draft): when the typing rests, when
  // the page is hidden, closed or saved, and when the entry goes. Not with
  // each key: a key would write the whole table's entries again.
  const write = useCallback((): boolean => {
    const label = labelRef.current;
    const { onEditEntry: edit, id, drawn: now } = latest.current;
    if (!label || !edit) return false;
    try {
      return writeTocEntryLabel(label, now, (text) => edit(id, text));
    } catch {
      // The editor went first: nothing left to write into.
      return false;
    }
  }, []);
  useLayoutEffect(() => {
    // Drawn from the document again: what it is drawn with is what it wrote.
    if (!typing.current && labelRef.current) tocEntryWritten.delete(labelRef.current);
  });
  // The entry going with words in it (a composition never committed, or the
  // switch off): written while the editor is still there.
  useLayoutEffect(() => () => {
    if (typing.current) write();
    if (draft.current) latest.current.onEntryLeft?.();
    draft.current?.stop();
    draft.current = null;
  }, [write]);
  const watch = useCallback((label: HTMLElement): IslandDraft =>
    (draft.current ??= watchIslandDraft(label, () => (typing.current ? write() : false),
      { idleWrites: tocEntryWritesAtRest })), [write]);
  const label = (
      <span
        // eslint-disable-next-line react-hooks/refs -- render state of this entry only
        key={drawnAnew.current}
        ref={labelRef}
        className="note-editor-toc__entry-label"
        data-toc-entry-text=""
        contentEditable={opened ? "plaintext-only" : undefined}
        suppressContentEditableWarning
        spellCheck={false}
        onFocus={
          onEditEntry
            ? (event) => {
                textAtFocus.current = event.currentTarget.textContent ?? "";
                watch(event.currentTarget);
              }
            : undefined
        }
        onCompositionStart={onEditEntry ? (event) => watch(event.currentTarget).composing(true) : undefined}
        onCompositionEnd={
          onEditEntry
            ? (event) => {
                typing.current = true;
                watch(event.currentTarget).composing(false);
              }
            : undefined
        }
        onInput={(event) => {
          latest.current.onTextInput?.();
          if (!latest.current.onEditEntry) return;
          typing.current = true;
          watch(event.currentTarget).typed();
        }}
        onKeyDown={
          onEditEntry
            ? (event) => {
                const letter = event.key.toLowerCase();
                if ((event.metaKey || event.ctrlKey) && !event.altKey && (letter === "z" || letter === "y") &&
                    latest.current.onEntryHistory && !event.nativeEvent.isComposing) {
                  // Undo with the caret in the entry is the document's: what
                  // is typed here is written first, then the whole stay is
                  // taken back as one step. The browser's own undo of the
                  // entry's text knows nothing of the document's history (it
                  // took words back that a save still held).
                  event.preventDefault();
                  event.stopPropagation();
                  const redo = letter === "y" || event.shiftKey;
                  if (typing.current) write();
                  draft.current?.stop();
                  draft.current = null;
                  latest.current.onEntryLeft?.();
                  latest.current.onEntryHistory(redo);
                  // Drawn from the document anew, as Undo left it (a label
                  // typed into holds words React did not draw: it is another
                  // element now), the caret put back in it.
                  typing.current = false;
                  drawnAnew.current += 1;
                  caretBack.current = true;
                  drawAgain();
                  return;
                }
                if (event.key === "Enter" || event.key === "Escape") {
                  event.preventDefault();
                  if (event.key === "Escape") {
                    event.currentTarget.textContent = textAtFocus.current ?? latest.current.drawn;
                  }
                  event.currentTarget.blur();
                }
              }
            : undefined
        }
        onBlur={
          onEditEntry
            ? () => {
                write();
                draft.current?.stop();
                draft.current = null;
                latest.current.onEntryLeft?.();
                if (typing.current) {
                  // Drawn from the document again (its text as written).
                  typing.current = false;
                  drawAgain();
                }
              }
            : undefined
        }
      >
        {heading.runs
          ? heading.runs.map((run, index) => (
              <span
                key={index}
                style={{
                  fontStyle: run.italic ? "italic" : undefined,
                  fontWeight: run.bold ? 700 : undefined,
                  textDecoration: run.underline ? "underline" : undefined,
                }}
              >
                {run.text}
              </span>
            ))
          : heading.text || fallback}
      </span>
  );
  // While it is typed into, the label is the one drawn before the typing (the
  // same element: React leaves its text alone). Drawn again when the typing
  // is written, its text was set anew and the caret fell to the entry's start.
  // eslint-disable-next-line react-hooks/refs -- the kept element is render state of this entry only
  const shownLabel = typing.current && keptLabel.current ? keptLabel.current : label;
  // eslint-disable-next-line react-hooks/refs
  keptLabel.current = shownLabel;
  return (
    <>
      {heading.number ? (
        <span className="note-editor-toc__number" data-testid="document-toc-number">
          {heading.number}
        </span>
      ) : null}
      {shownLabel}
      {settings.showPageNumbers && !heading.noPage && !tocLevelOmitsPageNumber(settings, heading.level) ? (
        // The tab and the page number travel together: they never part
        // across a line.
        <span className="note-editor-toc__tail">
          {settings.rightAlignPageNumbers ? (
            <TocLeader leader={settings.tabLeader} />
          ) : (
            <span className="note-editor-toc__separator" aria-hidden>
              {" "}
            </span>
          )}
          <span
            className="note-editor-toc__page-number"
            data-testid="document-toc-page-number"
          >
            {pageLabel}
          </span>
        </span>
      ) : null}
    </>
  );
}

/** Paragraph spacing and line height of a native paragraph's attrs. */
export function nativeParagraphCss(attrs: Record<string, unknown> | undefined): CSSProperties {
  const css: CSSProperties = {};
  if (!attrs) return css;
  const points = (value: unknown) =>
    typeof value === "number" && Number.isFinite(value) && value >= 0 && value <= 1584 ? `${value}pt` : null;
  const before = points(attrs.spaceBefore);
  const after = points(attrs.spaceAfter);
  if (before) css.marginTop = before;
  if (after) css.marginBottom = after;
  if (typeof attrs.lineHeight === "string" && /^\d+(\.\d+)?(pt|px)$/.test(attrs.lineHeight)) {
    css.lineHeight = attrs.lineHeight;
  } else if (typeof attrs.lineHeight === "string" && /^\d+(\.\d+)?$/.test(attrs.lineHeight)) {
    // A multiple ("1.15") is Word's: of the font's single line, not of its
    // size. Handed to layoutTocWordLines, which sets that height; as CSS
    // line-height it drew a row 2.75 pt short (corpus R11-D21: Calibri 11 pt
    // at 1.15 is 15.4 pt in Word, 12.65 pt here), three more rows a page.
    (css as Record<string, string>)["--doc-default-line-height"] = attrs.lineHeight;
  }
  // "Exactly" and "At least" rows state points. Unread, an At least row stood
  // on the document's default multiple (corpus R283-D02: TOC 2 at least 10 pt
  // over 10 pt Arial, 14.4 pt apart in Word, 20 pt here, the table a page over).
  const statedPt = attrs.lineHeightPt;
  if (typeof statedPt === "number" && Number.isFinite(statedPt) && statedPt > 0) {
    if (attrs.lineHeightRule === "exact") css.lineHeight = `${statedPt}pt`;
    else if (attrs.lineHeightRule === "atLeast") {
      (css as Record<string, string>)["--doc-default-line-height"] = "1";
      (css as Record<string, string>)[TOC_LINE_AT_LEAST_VAR] = `${ptToPx(statedPt)}px`;
    }
  }
  return css;
}

/**
 * A native row's runs. A row holding an in-line equation, imported as the
 * one Word field it is (docx reading 605: the equation is an item of the
 * field's result), gives its result's words as the text runs they were
 * before, so the row is drawn as it was.
 */
function nativeRowRuns(node: Record<string, unknown>): Record<string, unknown>[] {
  const content = Array.isArray(node.content) ? (node.content as Record<string, unknown>[]) : [];
  return content.flatMap((item) => {
    const attrs = (item?.attrs ?? {}) as { preservedField?: { result?: unknown }; runStyle?: unknown };
    const result = item?.type === "documentField" ? attrs.preservedField?.result : null;
    if (!Array.isArray(result) || !result.some((part) => part && typeof part === "object" && "math" in part)) return [item];
    return result
      .filter((part): part is { text: string; style?: unknown } => typeof (part as { text?: unknown })?.text === "string")
      .map(({ text, style }) => {
        const look = { ...((attrs.runStyle ?? {}) as object), ...((style ?? {}) as object) } as Record<string, unknown>;
        return {
          type: "text",
          text,
          marks: [
            ...(look.bold === true ? [{ type: "bold" }] : []),
            ...(look.italic === true ? [{ type: "italic" }] : []),
            ...(typeof look.fontFamily === "string" ? [{ type: "fontFamily", attrs: { family: /^[\w-]+$|["',]/.test(look.fontFamily) ? look.fontFamily : `"${look.fontFamily}"` } }] : []),
            ...(typeof look.fontSize === "number" ? [{ type: "fontSize", attrs: { size: `${look.fontSize}px` } }] : []),
          ],
        };
      });
  });
}

/**
 * A native row's left indent and its words' toggles, as Word draws the row:
 * the TOC N paragraph style's indent and its bold, italic, All Caps and
 * Small Caps (corpus R11-D12: TOC 1 bold capitals, TOC 2 small capitals
 * indented 10 pt, TOC 3 italic at 20 pt), which the import resolved onto the
 * row and its runs. The row's font, size and colour stay the table's: its
 * runs wear the Hyperlink character style, which Word does not show in a
 * table of contents (black, not the style's blue).
 */
function nativeRowCss(node: Record<string, unknown>, attrs: Record<string, unknown>): CSSProperties {
  const css: CSSProperties = {};
  const indent = attrs.indentLeftPt;
  const start =
    typeof indent === "number" && Number.isFinite(indent) && indent >= -1584 && indent <= 1584 ? `${indent}pt` : "0pt";
  // A right-to-left row (w:bidi, corpus R297-D05's TOC 1/2) runs from the
  // right margin, its tab, leader and page number to its left: Windows Word
  // draws "تمهيد: لماذا هذا الدليل؟" from 523.5 pt, the dots to 88.6 and "5"
  // at 79 (the right tab at 8 900 twips from the right). Its start indent is
  // the right one; its end indent leaves the tab and the number where they
  // are, as on the left of a left-to-right row.
  if (attrs.dir === "rtl" && !rtlTocRowsOff()) {
    css.direction = "rtl";
    css.paddingRight = start;
    css.paddingLeft = "0pt";
  } else css.paddingLeft = start;
  // The tab after an entry's number goes to the row's first left tab stop,
  // as Word sets it, not to the document's default interval (corpus
  // R281-D02: "1<tab>LIST OF ABBREVIATIONS" under a stop at 480 twips drew
  // its words at 36 pt, Word's at 24 pt). A stop is measured from the
  // margin, the row's tab stops from its indent.
  const stop = nativeRowFirstLeftTabPt(attrs.tabStops);
  const indentPt = typeof indent === "number" && Number.isFinite(indent) ? indent : 0;
  if (stop !== null && stop - indentPt > 0.5) {
    (css as Record<string, string>)["--toc-row-tab-size"] = `${Math.round((stop - indentPt) * 100) / 100}pt`;
  }
  const run = nativeRowRuns(node).find((item) => item && item.type === "text");
  const marks = Array.isArray(run?.marks) ? (run?.marks as Record<string, unknown>[]) : [];
  for (const mark of marks) {
    const value = ((mark?.attrs ?? {}) as Record<string, unknown>).value;
    if (value === false) continue;
    switch (mark?.type) {
      case "bold":
        css.fontWeight = 700;
        break;
      case "italic":
        css.fontStyle = "italic";
        break;
      case "allCaps":
        css.textTransform = "uppercase";
        break;
      case "smallCaps":
        css.fontVariantCaps = "small-caps";
        break;
      default:
        break;
    }
  }
  return css;
}

/** The first left (start) tab stop a native paragraph states, in pt from
 * the margin, or null. Its positions are twips. */
function nativeRowFirstLeftTabPt(raw: unknown): number | null {
  if (!Array.isArray(raw)) return null;
  let best: number | null = null;
  for (const entry of raw) {
    if (!entry || typeof entry !== "object") continue;
    const { pos, align } = entry as { pos?: unknown; align?: unknown };
    if (typeof pos !== "number" || !Number.isFinite(pos) || pos <= 0 || pos > 31680) continue;
    if (align !== undefined && align !== null && align !== "left" && align !== "start") continue;
    if (best === null || pos < best) best = pos;
  }
  return best === null ? null : best / 20;
}

/** The character look of a native paragraph's first run. */
function nativeRunCss(node: Record<string, unknown> | undefined): CSSProperties {
  const css: CSSProperties = {};
  const content = Array.isArray(node?.content) ? (node?.content as Record<string, unknown>[]) : [];
  const run = content.find((item) => item && item.type === "text");
  const marks = Array.isArray(run?.marks) ? (run?.marks as Record<string, unknown>[]) : [];
  for (const mark of marks) {
    const attrs = (mark?.attrs ?? {}) as Record<string, unknown>;
    switch (mark?.type) {
      case "fontFamily":
        if (typeof attrs.family === "string" && attrs.family.length < 200) css.fontFamily = attrs.family;
        break;
      case "fontSize":
        if (typeof attrs.size === "string" && /^\d+(\.\d+)?(px|pt)$/.test(attrs.size)) css.fontSize = attrs.size;
        break;
      case "textColor":
        if (typeof attrs.color === "string" && /^#[0-9a-f]{3,8}$/i.test(attrs.color)) css.color = attrs.color;
        break;
      case "bold":
        // A run's direct "not bold" (`value: false`) is no bold.
        css.fontWeight = attrs.value === false ? 400 : 700;
        break;
      case "italic":
        css.fontStyle = "italic";
        break;
      default:
        break;
    }
  }
  return css;
}

/**
 * The size a native row's words are set in, as Word draws (and so spaces)
 * the row: the TOC N style's size, or the size the row's runs state (Word
 * 16.86: corpus R05-D05's "toc 1" rows are Arial 9 pt, 16.4 pt apart with
 * 6 pt between, where the table's Normal 10 pt set them 17.5 pt apart;
 * R53-D04's rows are Arial 12 pt over a 10 pt Normal). A run of spaces or
 * tabs before the words (R05-D05's leading tab in Calibri 11 pt) and the
 * page number do not count. The family is the row's when it is drawn with
 * Word's own metrics (an Office face or its metric twin): corpus R94-D03's
 * rows state Calibri 10 pt (the theme's minor font) over a Times New Roman
 * Normal, and Word draws them in Calibri, 12.2 pt apart; set in the table's
 * Times they stood 11.5 pt apart and the three pages of contents held more
 * rows than Word's. A family drawn only by a look-alike stays the table's:
 * a family Word's machine lacks (R01-D03's "Khmer UI") is drawn by Word on
 * the table's metrics (its rows stand Calibri 11 pt apart).
 */
function nativeRowFontSizeCss(node: Record<string, unknown>): CSSProperties {
  const words = nativeRowRuns(node).find((item) => {
    if (!item || item.type !== "text" || typeof item.text !== "string" || !item.text.trim()) return false;
    const marks = Array.isArray(item.marks) ? (item.marks as Record<string, unknown>[]) : [];
    return !marks.some((mark) => mark?.type === "tocEntryPage");
  });
  if (!words) return {};
  const look = nativeRunCss({ content: [words] });
  const metric = look.fontFamily ? officeFontSubstitution(look.fontFamily)?.metric : undefined;
  return {
    ...(look.fontSize ? { fontSize: look.fontSize } : {}),
    ...(look.fontFamily && (metric === "exact" || metric === "cloned" || metric === "near") ? { fontFamily: look.fontFamily } : {}),
  };
}

/**
 * The row look of an imported table of figures (its "Table of Figures"
 * paragraphs, kept in the atom's source): the first row's spacing and its
 * words' size, set on Word's single line by layoutTocWordLines as a table of
 * contents row is. Null for a list this editor inserted. Word 16.86, corpus
 * R27-D13: Calibri 10 pt rows at 1.15 with 10 pt before and after stand
 * 24.15 pt apart; set on the CSS line they were 21.5 pt apart and the 37
 * rows ended 29 pt early, taking the next chapter's picture up a page.
 */
/**
 * The field's end in a paragraph of its own, holding nothing: Word draws it
 * as one more (blank) line under the rows (corpus R44-D15's table of
 * contents; R27-D13's table of figures, whose blank end line stands 23.7 pt
 * under its last row in Word 16.86).
 */
function nativeFieldEndCss(native: readonly unknown[]): CSSProperties | null {
  const last = native[native.length - 1] as Record<string, unknown> | null;
  const lastAttrs = (last?.attrs ?? {}) as Record<string, unknown>;
  const lastField = ((lastAttrs.source ?? {}) as { tocField?: { role?: unknown } }).tocField;
  return last &&
    last.type === "paragraph" &&
    lastField?.role === "end" &&
    !(Array.isArray(last.content) && last.content.length > 0)
    ? nativeParagraphCss(lastAttrs)
    : null;
}

/** The blank end line of an imported table of figures, or null. */
export function nativeGeneratedListFieldEndCss(source: unknown): CSSProperties | null {
  if (!source || typeof source !== "object") return null;
  const native = (source as { tocNative?: unknown }).tocNative;
  return Array.isArray(native) && native.length > 0 ? nativeFieldEndCss(native) : null;
}

export function nativeGeneratedListRowCss(source: unknown): CSSProperties | null {
  if (!source || typeof source !== "object") return null;
  const native = (source as { tocNative?: unknown }).tocNative;
  if (!Array.isArray(native)) return null;
  const row = native
    .slice(0, 400)
    .find(
      (node): node is Record<string, unknown> =>
        !!node &&
        typeof node === "object" &&
        (node as Record<string, unknown>).type === "paragraph" &&
        nativeRowLinkTarget(node as Record<string, unknown>) !== null,
    );
  if (!row) return null;
  return { ...nativeParagraphCss((row.attrs ?? {}) as Record<string, unknown>), ...nativeRowFontSizeCss(row) };
}

interface TocNativeLook {
  /** The "TOC Heading" paragraph the table was imported with. */
  readonly title: CSSProperties | null;
  /** Each level's paragraph spacing, from its first imported row. */
  readonly levels: ReadonlyMap<number, CSSProperties>;
  /** The blank paragraph the field ends in, when it has one of its own. */
  readonly fieldEnd: CSSProperties | null;
  /**
   * A table Word cached without a single entry: the lines of its result as
   * Word draws them, blank (corpus R46-D30: the field's begin paragraph, a
   * row holding a space and its end paragraph are three blank lines in Word
   * 16.86, never a "no entries" message). Null when the table has entries.
   */
  readonly blankLines: readonly CSSProperties[] | null;
  /**
   * Each cached row's own look, in row order, while the rows are still the
   * ones Word wrote (the node's entries are the import's): Word draws a row
   * in its own paragraph's style, whatever level its link names (corpus
   * R33-D24: "3.4.1" in the 0 pt "Índice 3" style links to a level-2
   * heading; drawn with the level-2 rows' 12 pt before it stood 11.6 pt low,
   * and every row after it). Null otherwise; the level's look is used.
   */
  readonly rows: readonly CSSProperties[] | null;
}

/** A blank line's font: its words', else its paragraph mark's (Word sizes
 * an empty paragraph by its mark). */
function nativeBlankLineCss(node: Record<string, unknown>, attrs: Record<string, unknown>): CSSProperties {
  const css: CSSProperties = { ...nativeParagraphCss(attrs) };
  const words = nativeRunCss(node);
  const markMarks = Array.isArray(attrs.paragraphMarkMarks)
    ? (attrs.paragraphMarkMarks as Record<string, unknown>[])
    : [];
  const mark = nativeRunCss({ content: [{ type: "text", marks: markMarks }] });
  const family = words.fontFamily ?? mark.fontFamily;
  const size = words.fontSize ?? mark.fontSize;
  if (family) css.fontFamily = family;
  if (size) css.fontSize = size;
  return css;
}

/**
 * The look of a table Word wrote (an imported field result): Word paints its
 * rows in the document's TOC N styles and its title in "TOC Heading", which
 * the import resolved onto the native paragraphs the node's source keeps.
 * The rows take those paragraphs' spacing (their runs wear the hyperlink's
 * character style, which Word does not show in a table of contents); the
 * title takes its paragraph and its words' look. Null for a table this
 * editor inserted.
 */
/** The `#bookmark` a native row's words link to, if any. */
function nativeRowLinkTarget(node: Record<string, unknown>): string | null {
  const content = Array.isArray(node.content) ? (node.content as Record<string, unknown>[]) : [];
  for (const item of content) {
    const marks = Array.isArray(item?.marks) ? (item.marks as Record<string, unknown>[]) : [];
    for (const mark of marks) {
      const href = (mark?.attrs as Record<string, unknown> | undefined)?.href;
      if (mark?.type === "link" && typeof href === "string" && href.startsWith("#")) return href.slice(1);
    }
  }
  return null;
}

function tocRowsByKeyOrder(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsTocRowsByKeyOrder?: boolean }).__docsTocRowsByKeyOrder === true;
}

function nativeTocLook(
  source: unknown,
  entries: unknown = null,
): TocNativeLook | null {
  if (!source || typeof source !== "object") return null;
  const native = (source as { tocNative?: unknown }).tocNative;
  if (!Array.isArray(native) || native.length === 0) return null;
  // A row written in a plain paragraph (no TOC N style, so no tocLevel) is
  // still a row: its link names the entry, and so the entry's level (corpus
  // R44-D15, rows in Normal with 6 pt after). Read as a title, the first row
  // lent its look to nothing and every row fell back to the template look.
  const levelById = new Map<string, number>();
  for (const entry of Array.isArray(entries) ? entries.slice(0, 2000) : []) {
    const { id, level } = (entry ?? {}) as { id?: unknown; level?: unknown };
    if (typeof id === "string" && typeof level === "number" && !levelById.has(id)) levelById.set(id, level);
  }
  let title: CSSProperties | null = null;
  const levels = new Map<number, CSSProperties>();
  const rowLooks: CSSProperties[] = [];
  let sawBegin = false;
  for (const raw of native.slice(0, 400)) {
    if (!raw || typeof raw !== "object") continue;
    const node = raw as Record<string, unknown>;
    const attrs = (node.attrs ?? {}) as Record<string, unknown>;
    const target = nativeRowLinkTarget(node);
    const role = ((attrs.source ?? {}) as { tocField?: { role?: unknown } }).tocField?.role;
    if (role === "begin") sawBegin = true;
    if (sawBegin && node.type === "paragraph" && Array.isArray(node.content) && node.content.length > 0) {
      rowLooks.push({ ...nativeParagraphCss(attrs), ...nativeRowCss(node, attrs), ...nativeRowFontSizeCss(node) });
    }
    const level = attrs.tocLevel ?? (target === null ? undefined : levelById.get(target));
    if (typeof level === "number" && Number.isInteger(level) && level >= 1 && level <= 9) {
      if (!levels.has(level)) {
        levels.set(level, { ...nativeParagraphCss(attrs), ...nativeRowCss(node, attrs), ...nativeRowFontSizeCss(node) });
      }
    } else if (levels.size === 0 && title === null) {
      // The title is set on Word's single line times its multiple by
      // layoutTocWordLines, as the rows are (corpus R12-D12: "Contents" in
      // Calibri Light 16 pt at 1.08 is 20.95 pt in Word; CSS drew 17.3 pt).
      // Its weight is its words' as the import resolved them (a bold run
      // states it): the editor's own title rule is Heading 1's bold, which
      // Word's TOC Heading need not be (corpus R455-D85 / R360-D25: Word
      // draws "Table of contents" in its regular weight; the title read into
      // the table drew bold).
      const paragraph = nativeParagraphCss(attrs);
      title = { fontWeight: 400, ...paragraph, ...nativeRunCss(node) };
    }
  }
  const fieldEnd = nativeFieldEndCss(native);
  // No entry at all (an array, not a table to build from the headings): the
  // field result's own lines, from its begin paragraph on (a "TOC Heading"
  // title above it is the title).
  let blankLines: CSSProperties[] | null = null;
  if (Array.isArray(entries) && entries.length === 0) {
    const nodes = native.slice(0, 400) as (Record<string, unknown> | null)[];
    const begin = nodes.findIndex((node) => {
      const field = (((node?.attrs ?? {}) as Record<string, unknown>).source ?? {}) as {
        tocField?: { role?: unknown };
      };
      return field.tocField?.role === "begin";
    });
    if (begin >= 0) {
      blankLines = nodes
        .slice(begin)
        .filter((node): node is Record<string, unknown> => !!node && node.type === "paragraph")
        .map((node) => nativeBlankLineCss(node, (node.attrs ?? {}) as Record<string, unknown>));
    }
  }
  const cached = (source as { tocCachedEntries?: unknown }).tocCachedEntries;
  // The same entries, whatever order their keys came in: a room reads a
  // node's attributes back with each entry's keys in its own order, and the
  // text comparison then took Word's rows for edited ones (R512-D04: a page
  // opened whole through its room drew the template rows, 400 px; the same
  // page opened from its parts, Word's, 423 px; its later pages fell
  // differently). `window.__docsTocRowsByKeyOrder = true`: as text, as before.
  const untouched =
    Array.isArray(entries) &&
    Array.isArray(cached) &&
    entries.length === rowLooks.length &&
    (tocRowsByKeyOrder() ? JSON.stringify(entries) === JSON.stringify(cached) : sameJsonData(entries, cached));
  return {
    title,
    levels,
    fieldEnd,
    blankLines: blankLines && blankLines.length > 0 ? blankLines : null,
    rows: untouched && rowLooks.length > 0 ? rowLooks : null,
  };
}

type TocSnapshot = {
  doc: ProseMirrorNode;
  headings: TocHeading[];
};

/**
 * A live table's entries, read once per document for every copy of it. A
 * table the pages cut is drawn by one node view per page, and each read the
 * whole document for the same list after every keystroke.
 */
const liveEntriesByDoc = new WeakMap<ProseMirrorNode, Map<string, TocHeading[]>>();

function liveTocEntries(
  doc: ProseMirrorNode,
  levelKey: string,
  normalizeLevel: TocLevelNormalizer,
): TocHeading[] {
  let byLevels = liveEntriesByDoc.get(doc);
  if (!byLevels) {
    byLevels = new Map();
    liveEntriesByDoc.set(doc, byLevels);
  }
  let entries = byLevels.get(levelKey);
  if (!entries) {
    entries = collectTocEntriesFromDoc(doc, normalizeLevel);
    byLevels.set(levelKey, entries);
  }
  return entries;
}

/** The right-to-left headings' entry ids, once per document and level range. */
const rtlIdsByDoc = new WeakMap<ProseMirrorNode, Map<string, Set<string>>>();

function liveTocRightToLeftIds(
  doc: ProseMirrorNode,
  levelKey: string,
  normalizeLevel: TocLevelNormalizer,
): Set<string> {
  let byLevels = rtlIdsByDoc.get(doc);
  if (!byLevels) {
    byLevels = new Map();
    rtlIdsByDoc.set(doc, byLevels);
  }
  let ids = byLevels.get(levelKey);
  if (!ids) {
    ids = collectTocRightToLeftIdsFromDoc(doc, normalizeLevel);
    byLevels.set(levelKey, ids);
  }
  return ids;
}

/** `window.__docsMadeTocRowsDirOff = true` draws the rows of a table made here
 * left to right whatever their headings' direction, as before, for an A/B of
 * one build. */
function madeTocRowsDirOff(): boolean {
  return typeof window !== "undefined" && (window as Window & { __docsMadeTocRowsDirOff?: boolean }).__docsMadeTocRowsDirOff === true;
}

/** A right-to-left row's Modify Style indents: Word's left indent is its
 * starting edge, the right. */
function startEndIndentCss(css: CSSProperties | undefined, rtl: boolean): CSSProperties | undefined {
  if (!css || !rtl || (css.paddingLeft === undefined && css.paddingRight === undefined)) return css;
  const { paddingLeft, paddingRight, ...rest } = css;
  return {
    ...rest,
    ...(paddingLeft !== undefined ? { paddingRight: paddingLeft } : {}),
    ...(paddingRight !== undefined ? { paddingLeft: paddingRight } : {}),
  };
}

/** How long the edits pause before an unlaid table's page numbers are checked. */
const TOC_PAGE_REFRESH_AFTER_EDITS_MS = 600;

function TableOfContentsView(props: NodeViewProps) {
  const t = useTranslations("console-notebooks");
  const { editor, node } = props;
  const settings = normalizeTocSettings(node.attrs);
  // Word's Modify Style on TOC 1..9 (doc.attrs.referenceStyles).
  const referenceStyles = useReferenceStyles(editor);
  // The \o range and TOC Options' style mapping (\t) decide which headings
  // the table lists and at which level; the links resolve with the same.
  const maximumLevel = tocEntryMaximumLevel(settings);
  const levelKey = `${settings.levels}|${JSON.stringify(settings.styleLevels)}`;
  const normalizeConfiguredLevel = useMemo(
    () => tocSourceLevelResolver(settings),
    // The resolver depends only on the range and the mapping.
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [levelKey],
  );
  const cachedHeadings = useMemo(
    () => normalizeTocEntrySnapshot(node.attrs.cachedEntries),
    [node.attrs.cachedEntries],
  );
  const [renderSnapshot, setRenderSnapshot] = useState<TocSnapshot>(() => {
    const doc = editor.state.doc;
    return {
      doc,
      headings: liveTocEntries(doc, levelKey, normalizeConfiguredLevel),
    };
  });
  // The newest document the drawn rows were checked against (see refresh).
  const checkedDocRef = useRef<ProseMirrorNode>(renderSnapshot.doc);
  const drawnSnapshotRef = useRef(renderSnapshot);
  if (drawnSnapshotRef.current !== renderSnapshot) {
    drawnSnapshotRef.current = renderSnapshot;
    checkedDocRef.current = renderSnapshot.doc;
  }
  const allHeadings = (cachedHeadings ?? renderSnapshot.headings).filter(
    (heading) => heading.level <= maximumLevel,
  );
  // A table longer than its page flows on, entry by entry, as Word's does:
  // the page ledger repeats this node on every page the table reaches and
  // gives each copy its rows (atomRowSlices). The title opens the table, so
  // only the copy holding the first entry draws it.
  const slice = rowSliceView(allHeadings, node.attrs);
  const opensTable = slice.position === "whole" || slice.position === "head";
  // An imported table keeps the look Word gave it; one this editor inserted
  // takes the document's Normal (rows) and Heading 1 (title).
  const nativeLook = useMemo(
    () => nativeTocLook(node.attrs.source, node.attrs.cachedEntries),
    [node.attrs.source, node.attrs.cachedEntries],
  );
  // Each cached row's own look while the rows are Word's (by the row, not
  // its level).
  const rowLookByHeading = useMemo(() => {
    const rows = nativeLook?.rows;
    if (!rows || !cachedHeadings || cachedHeadings.length !== rows.length) return null;
    return new Map(cachedHeadings.map((heading, index) => [heading, rows[index]] as const));
  }, [nativeLook, cachedHeadings]);
  // A table made here of right-to-left headings (each heading's `dir`, not
  // its first letter) is right to left, every row and its title, as its
  // Word file says (append_docx_table_of_contents). One direction a table,
  // as Word's: its update writes every row in its TOC N style alone, a
  // heading's or a row's own direction dropped (truth probe toc-rtl-rows,
  
  // left to right. An imported table's rows are the file's (nativeRowCss).
  // The headings are read in the document as it stands when the rows are
  // drawn again (an update of the table, a new snapshot): a heading turned
  // right to left shows once the table is updated, as in Word, and no
  // keystroke pays a walk of the document.
  const rtlIds = useMemo(
    () =>
      nativeLook || madeTocRowsDirOff()
        ? null
        : liveTocRightToLeftIds(editor.state.doc, levelKey, normalizeConfiguredLevel),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [nativeLook, renderSnapshot, cachedHeadings, levelKey, normalizeConfiguredLevel],
  );
  const entryRows = allHeadings.filter((heading) => heading.kind !== "text");
  const tableRtl = !!rtlIds && entryRows.length > 0 && entryRows.every((heading) => rtlIds.has(heading.id));
  const headingStylesAttr = editor.state.doc.attrs?.headingStyles;
  const titleStyle = useMemo<CSSProperties | undefined>(() => {
    if (nativeLook?.title) return nativeLook.title;
    const css = headingStyleCss(normalizeHeadingStyles(headingStylesAttr), 1);
    if (Object.keys(css).length === 0) return undefined;
    return Object.fromEntries(
      Object.entries(css).map(([property, value]) => [
        property.replace(/-([a-z])/g, (_match, letter: string) => letter.toUpperCase()),
        value,
      ]),
    ) as CSSProperties;
  }, [nativeLook, headingStylesAttr]);
  const leadersOn = settings.showPageNumbers && settings.rightAlignPageNumbers;
  const tocGridPitchTwips = generatedListLineGridPitch(editor.state.doc.attrs as Record<string, unknown>);
  const listRef = useRef<HTMLUListElement | null>(null);
  const wordLines = nativeLook !== null;
  let editorRoot: Element | null = null;
  try {
    editorRoot = editor.view.dom;
  } catch {
    editorRoot = null;
  }
  const cachedWordLine = (rowId: string) => (wordLines ? tocWordLineHeightFor(editorRoot, rowId) : undefined);
  const layoutRows = useCallback(() => {
    const list = listRef.current;
    // An imported table's lines are Word's single lines, as its body's are.
    if (wordLines) layoutTocWordLines(list);
    // The numbers' tab stops first: they move the words the leaders follow.
    layoutTocNumbers(list);
    if (leadersOn) layoutTocLeaders(list);
  }, [leadersOn, wordLines]);
  // A render lays the rows out before paint when what they show changed
  // (their words, numbers, page numbers or look) ... A render that changed
  // none of it laid every copy of a long table out again, each a forced
  // layout of the whole document (WebKit, the 296-page book).
  const laidOutAs = useRef<string | null>(null);
  const rowsSignature = `${leadersOn}|${wordLines}|${tocSignature(allHeadings)}`;
  useLayoutEffect(() => {
    if (laidOutAs.current === rowsSignature && listRef.current?.isConnected) return;
    laidOutAs.current = rowsSignature;
    layoutRows();
  });
  // ... and so does a change of the width the rows wrap in, or of the fonts.
  const hasRows = allHeadings.length > 0;
  useEffect(() => {
    const list = listRef.current;
    if (!hasRows || !list) return;
    const relayout = () => layoutRows();
    const observer = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(relayout);
    observer?.observe(list);
    const fonts = typeof document === "undefined" ? null : document.fonts;
    // Any window's face arriving relaid every row out in that event (0.7-1.6 s
    // in WebKit for a long book's table): background work now
    // (lib/background-work), in the next frame unless the person is working
    // in another window.
    const lane = createBackgroundLane({ label: "docs-toc-rows", owner: () => list.closest(".wm-window") ?? list });
    let cancelFrame: (() => void) | null = null;
    const relayoutForFonts = (event: Event) => {
      if (cancelFrame) return;
      // A face is used only for the characters of its unicode-range: a subset
      // for characters none of these rows draws (a Chinese book fetches
      // hundreds while it lays out) changes no row, and laying every copy of
      // the table out again for each was a forced layout of the whole book
      // apiece in WebKit (~5 s of the 296-page book's opening).
      const faces = newFontFacesOf(event) ??
        (event as Event & { fontfaces?: ReadonlyArray<{ unicodeRange?: string }> }).fontfaces;
      const ranges = loadedFaceRanges(faces);
      // The title and field end around the list are laid out with its rows.
      if (ranges && !textDrawsCodePointIn((list.parentElement ?? list).textContent ?? "", ranges)) return;
      cancelFrame = requestLaneFrame(lane, () => {
        cancelFrame = null;
        layoutRows();
      });
    };
    fonts?.addEventListener?.("loadingdone", relayoutForFonts);
    // A sheet the browser skipped has no boxes to lay the rows out by, and its
    // coming back resizes nothing: the leaders stayed collapsed on a table first
    // laid out out of view (corpus R283-D06, every row's number against its words).
    const sheet = list.closest("article[data-page-sheet]");
    const relayoutWhenDrawn = (event: Event) => {
      if (!(event as Event & { skipped?: boolean }).skipped) layoutRows();
    };
    sheet?.addEventListener("contentvisibilityautostatechange", relayoutWhenDrawn);
    return () => {
      observer?.disconnect();
      fonts?.removeEventListener?.("loadingdone", relayoutForFonts);
      sheet?.removeEventListener("contentvisibilityautostatechange", relayoutWhenDrawn);
      cancelFrame?.();
      lane.dispose();
    };
  }, [layoutRows, hasRows]);
  // A row Word wrote holds the number it printed: 4 there is the page that prints 4
  // (corpus R283-D06: pages after a numbered-apart cover showed 2 for 4), where a
  // live row's is the sheet, which prints its own label.
  const rowsAsWritten = cachedHeadings !== null && (node.attrs.source as { adapter?: unknown } | null)?.adapter === "docx";
  const pageLabelOf = (heading: { pageText?: string; pageNumber?: number }) =>
    heading.pageText ??
    (rowsAsWritten ? String(heading.pageNumber ?? 1) : documentPageNumberLabel(renderSnapshot.doc, heading.pageNumber ?? 1));
  const relayoutLeaders = layoutRows;
  const relayoutLeadersRef = useRef(relayoutLeaders);
  relayoutLeadersRef.current = relayoutLeaders;
  const stableRelayoutLeaders = useCallback(() => relayoutLeadersRef.current(), []);

  // Every rendered link is authorized by the exact immutable document that
  // produced its position lookup. Legacy nodes also refresh their live heading
  // list; authored caches retain their labels until an explicit TOC update.
  useEffect(() => {
    const refresh = () => {
      const doc = editor.state.doc;
      const next =
        cachedHeadings === null
          ? liveTocEntries(doc, levelKey, normalizeConfiguredLevel)
          : null;
      setRenderSnapshot((prev) => {
        const sameHeadings =
          next === null || tocSignature(prev.headings) === tocSignature(next);
        if (prev.doc === doc && sameHeadings) return prev;
        // A keystroke elsewhere in the document leaves the rows as drawn:
        // the same entries, printing the same page labels. The table is not
        // drawn again (each render lays every row out before paint, which
        // read every row's width on every keystroke of a 296-page book);
        // the document it was checked against is the one its links resolve
        // in from now on.
        const rows = cachedHeadings ?? prev.headings;
        if (
          sameHeadings &&
          prev.doc.attrs?.wordSpacingAddsUp === doc.attrs?.wordSpacingAddsUp &&
          samePrintedPageLabels(prev.doc, doc, new Set(rows.map((heading) => heading.pageNumber ?? 1)))
        ) {
          checkedDocRef.current = doc;
          return prev;
        }
        return {
          doc,
          headings: next === null || sameHeadings ? prev.headings : next,
        };
      });
    };
    refresh();
    editor.on("update", refresh);
    return () => {
      editor.off("update", refresh);
    };
  }, [cachedHeadings, editor, levelKey, normalizeConfiguredLevel]);

  // A table written where nothing was laid out (the AI's headless host) says
  // page 1 on every row: once this editor has paginated, its page numbers are
  // refreshed once, the way "Update page numbers only" would.
  const updateAttributes = props.updateAttributes;
  useEffect(() => {
    if (cachedHeadings === null) return;
    if (cachedHeadings.some((heading) => (heading.pageNumber ?? 1) !== 1)) return;
    let mounted = true;
    let queued = false;
    let typingTimer: ReturnType<typeof setTimeout> | null = null;
    const refreshPages = () => {
      queued = false;
      if (typingTimer !== null) clearTimeout(typingTimer);
      typingTimer = null;
      // Read-only while the page is still opening (or shared to read): the
      // check runs again once the window may write.
      if (!mounted || editor.isDestroyed || !editor.isEditable) return;
      const refreshed = unlaidTocPageNumbers(
        node.attrs.cachedEntries,
        collectHeadingsFromDoc(editor.state.doc, normalizeConfiguredLevel),
      );
      if (refreshed) updateAttributes({ cachedEntries: withPrintedPageLabels(editor.state.doc, refreshed) });
    };
    // Never from inside a view update: a copy the page ledger adds for the
    // table's next page is rendered (and its effects run) while ProseMirror
    // is still updating the view, where no transaction may be dispatched.
    const scheduleRefresh = () => {
      if (queued) return;
      queued = true;
      queueMicrotask(refreshPages);
    };
    // Neither the pagination that lays the headings out on their pages nor
    // the window's own setEditable(value, false) emits "update" (Docs AI
    
    // after mount and every row still read 1). Listen for the changes that
    // do arrive: a document transaction, and the contenteditable flip.
    // An edit's check waits until the edits pause: it reads every heading
    // of the document, which on a long book was a whole-document walk on
    // every keystroke (and a table the pages cut walked once per copy).
    const scheduleAfterEdits = () => {
      if (queued) return;
      if (typingTimer !== null) clearTimeout(typingTimer);
      typingTimer = setTimeout(() => {
        typingTimer = null;
        scheduleRefresh();
      }, TOC_PAGE_REFRESH_AFTER_EDITS_MS);
    };
    const onTransaction = ({ transaction }: { transaction: { docChanged: boolean } }) => {
      if (transaction.docChanged) scheduleAfterEdits();
    };
    const observer = new MutationObserver(scheduleRefresh);
    if (!editor.isDestroyed) {
      observer.observe(editor.view.dom, { attributes: true, attributeFilter: ["contenteditable"] });
    }
    scheduleRefresh();
    editor.on("update", scheduleAfterEdits);
    editor.on("transaction", onTransaction);
    return () => {
      mounted = false;
      if (typingTimer !== null) clearTimeout(typingTimer);
      observer.disconnect();
      editor.off("update", scheduleAfterEdits);
      editor.off("transaction", onTransaction);
    };
  }, [cachedHeadings, editor, node.attrs.cachedEntries, normalizeConfiguredLevel, updateAttributes]);

  // Typing in an entry (Word: the table of contents is ordinary text until
  // it is updated). The table then keeps its own entries (`cachedEntries`),
  // this one with the typed text; "Update page numbers only" leaves it,
  // "Update entire table" rebuilds it from the headings.
  // Followed, not read once: a reopened page becomes writable after the
  // table first draws (setEditable emits no update), and an entry drawn
  // while the page was still read-only stayed plain text, so a click picked
  // the whole table and the first key typed over it (live Word audit WUA 178).
  const editable = useEditorSurfaceEditable(editor);
  // Word shows the table's tab while the selection is in it: the table
  // selected, or one of its entries being typed into.
  const [entryFocused, setEntryFocused] = useState(false);
  const tabActive = editable && (props.selected || entryFocused);
  /** The entry being typed into that has written, and its first writing's time. */
  const entryStayRef = useRef<{ id: string; time: number } | null>(null);
  const handleEntryEdit = useCallback(
    (anchorId: string, text: string) => {
      const current = (cachedHeadings ?? renderSnapshot.headings).map((heading) =>
        heading.id === anchorId ? { ...heading, text: text.slice(0, 500) } : heading,
      );
      // One stay in an entry is one step of Undo (tocEntryEditTransaction).
      const pos = typeof props.getPos === "function" ? props.getPos() : undefined;
      const at = typeof pos === "number" && !editor.isDestroyed ? editor.state.doc.nodeAt(pos) : null;
      if (typeof pos !== "number" || !at || at.type !== node.type) {
        props.updateAttributes({ cachedEntries: current });
        return;
      }
      const stay = entryStayRef.current?.id === anchorId ? entryStayRef.current : null;
      const time = dispatchTocEntryEdit(editor.view, pos, { ...at.attrs, cachedEntries: current }, stay?.time ?? null);
      entryStayRef.current = { id: anchorId, time };
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [cachedHeadings, renderSnapshot.headings, props.updateAttributes, props.getPos, editor, node.type],
  );
  const stableEntryHistory = useCallback((redo: boolean) => {
    if (editor.isDestroyed) return;
    const commands = editor.commands as unknown as { undo?: () => boolean; redo?: () => boolean };
    if (redo) commands.redo?.();
    else commands.undo?.();
  }, [editor]);
  const stableEntryLeft = useCallback(() => {
    if (!entryStayRef.current) return;
    entryStayRef.current = null;
    if (!editor.isDestroyed) endTocEntryStay(editor.state);
  }, [editor]);

  const handleEntryEditRef = useRef(handleEntryEdit);
  handleEntryEditRef.current = handleEntryEdit;
  const stableEntryEdit = useCallback((anchorId: string, text: string) => handleEntryEditRef.current(anchorId, text), []);

  // In an import's first pages an entry is not opened for typing: it writes to
  // the document only through this view's editor, which goes without a blur
  
  // import-speed 110 K4). The press says where (DocxFirstPagesPreview), the
  // window holds the keys, and the page's table types them into the same
  // entry (below). `window.__docsPreviewIslandsHeldOff`: as before.
  const wrapperRef = useRef<HTMLDivElement | null>(null);
  const [entriesHeld, setEntriesHeld] = useState(false);
  useLayoutEffect(() => {
    const held = previewIslandsHeld() && insideEditablePreviewLayer(wrapperRef.current);
    setEntriesHeld((current) => (current === held ? current : held));
  });
  const getPosRef = useRef(props.getPos);
  getPosRef.current = props.getPos;
  const nodeSizeRef = useRef(node.nodeSize);
  nodeSizeRef.current = node.nodeSize;
  const drawnHeadingsRef = useRef<readonly TocHeading[]>([]);
  drawnHeadingsRef.current = allHeadings;
  const tRef = useRef(t);
  tRef.current = t;
  useEffect(() => {
    if (editor.isDestroyed) return undefined;
    const dom = editor.view.dom;
    const onHeldKeys = (event: Event) => {
      const replay = (event as CustomEvent<HeldIslandReplay | undefined>).detail;
      const wrapper = wrapperRef.current;
      if (!replay || replay.taken || replay.target.kind !== "toc" || !wrapper) return;
      if (insideEditablePreviewLayer(wrapper)) return;
      const id = replay.target.id;
      const row = Array.from(wrapper.querySelectorAll<HTMLElement>(`[${TOC_ROW_ID_ATTR}]`))
        .find((candidate) => candidate.getAttribute(TOC_ROW_ID_ATTR) === id);
      const label = row?.querySelector<HTMLElement>("[data-toc-entry-text]") ?? null;
      const heading = drawnHeadingsRef.current.find((candidate) => candidate.id === id);
      // The page does not take input yet (read-only as it opens): an owner
      // silent here left the keys to be typed at the document's start when it
      // does, not in the entry pressed. The window holds on and asks again.
      if (!editor.isEditable) {
        replay.wait = true;
        replay.opening = true;
        return;
      }
      // This table has no such entry (now, or yet -- its headings may not be
      // read): the window holds on for the entry's time. Past it the keys are
      // kept and shown to insert or copy; they are never typed in the body by
      // themselves (lib/editor/held-keys keepIslandKeys).
      if (!label || !heading) {
        replay.wait = true;
        return;
      }
      const done = typeHeldKeysIntoTocEntry(
        label,
        replay.target.offset,
        replay.keys,
        heading.text || tRef.current("toc.untitled"),
        (text) => stableEntryEdit(id, text),
      );
      // The entry is there and did not take the caret (not drawn typable yet):
      // the window holds on and asks again; nothing is taken and nothing lost.
      if (done < 0) {
        replay.wait = true;
        // Not shown yet: the page's opening, not the entry's time.
        if (done === -2) replay.opening = true;
        return;
      }
      replay.taken = true;
      replay.typed = done;
    };
    dom.addEventListener(HELD_KEYS_ISLAND_EVENT, onHeldKeys);
    return () => dom.removeEventListener(HELD_KEYS_ISLAND_EVENT, onHeldKeys);
  }, [editor, stableEntryEdit]);

  const handleEntryClick = useCallback(
    (anchorId: string) => {
      if (editor.state.doc !== checkedDocRef.current) return;
      const pos = findHeadingPos(
        editor.state.doc,
        anchorId,
        normalizeConfiguredLevel,
      );
      if (pos === null) return;
      // Place the caret at the start of the heading's text and scroll it into
      // view. setTextSelection + scrollIntoView mirrors how the rest of the
      // editor focuses a target block.
      editor
        .chain()
        .focus()
        .setTextSelection(pos + 1)
        .scrollIntoView()
        .run();
    },
    [editor, normalizeConfiguredLevel],
  );

  // The blank paragraph holding the section's end opens no page of its own in
  // Word, though it does not fit (measured in Word: a next-page section whose empty
  // last paragraph falls past the foot prints no page for it; one with words does). Drawn, it sent the last row of a full table of contents to a page alone.
  const endsItsSection = (() => {
    try {
      const pos = typeof props.getPos === "function" ? props.getPos() : undefined;
      if (typeof pos !== "number") return false;
      const after = editor.state.doc.resolve(pos + props.node.nodeSize).nodeAfter;
      return after?.type.name === "sectionBreak" && after.attrs?.breakType !== "continuous";
    } catch {
      return false;
    }
  })();

  return (
    <NodeViewWrapper
      ref={wrapperRef}
      className="note-editor-toc"
      data-testid="document-toc"
      data-show-page-numbers={settings.showPageNumbers ? "true" : "false"}
      data-right-align-page-numbers={
        settings.rightAlignPageNumbers ? "true" : "false"
      }
      data-tab-leader={settings.tabLeader}
      data-toc-format={settings.format}
      {...(tocGridPitchTwips !== null ? { [TOC_GRID_PITCH_ATTR]: String(tocGridPitchTwips / 15) } : {})}
      aria-label={settings.title ?? t("toc.title")}
      contentEditable={false}
      onFocusCapture={(event: { target: EventTarget | null }) => {
        if (event.target instanceof HTMLElement && event.target.closest("[data-toc-entry-text]")) {
          setEntryFocused(true);
        }
      }}
      onBlurCapture={(event: { target: EventTarget | null }) => {
        if (event.target instanceof HTMLElement && event.target.closest("[data-toc-entry-text]")) {
          setEntryFocused(false);
        }
      }}
      {...{ [PAGE_ROW_SLICE_ATTR]: rowSliceStamp(slice.position) }}
    >
      {editable && opensTable ? (
        <TocControlTab editor={editor} getPos={props.getPos} active={tabActive} />
      ) : null}
      {settings.title !== null && opensTable ? (
        // Word's gallery block: the title is a "TOC Heading" paragraph
        // (Heading 1's look) above the field result.
        <p
          className="note-editor-toc__heading"
          data-testid="document-toc-heading"
          contentEditable={false}
          dir={tableRtl ? "rtl" : undefined}
          style={titleStyle}
        >
          {settings.title}
        </p>
      ) : null}
      {allHeadings.length === 0 && nativeLook?.blankLines && opensTable ? (
        <ul
          ref={listRef}
          className="note-editor-toc__list"
          data-testid="document-toc-blank-lines"
          data-spacing-adds-up={renderSnapshot.doc.attrs?.wordSpacingAddsUp === true ? "true" : undefined}
        >
          {nativeLook.blankLines.map((style, index) => (
            <li key={index} className="note-editor-toc__item" style={style}>
              {"\u200b"}
            </li>
          ))}
        </ul>
      ) : allHeadings.length === 0 ? (
        opensTable ? (
          <p className="note-editor-toc__empty" data-testid="document-toc-empty">
            {t("toc.empty")}
          </p>
        ) : null
      ) : (
        <ul
          ref={listRef}
          className="note-editor-toc__list"
          data-testid="document-toc-list"
          data-spacing-adds-up={renderSnapshot.doc.attrs?.wordSpacingAddsUp === true ? "true" : undefined}
        >
          {slice.rows.map(({ row: heading, index }) => heading.kind === "text" ? (
            // A line typed between the rows (no entry): its words at its own
            // indent, no link and no page, as Word prints it.
            <li
              key={heading.id}
              className="note-editor-toc__item note-editor-toc__item--text"
              data-level={heading.level}
              data-toc-text-row=""
              {...{ [PAGE_ROW_ATTR]: index }}
              style={{
                ...(nativeLook?.levels.get(heading.level) ?? {}),
                ...(heading.indentLeftPt !== undefined ? { paddingLeft: `${heading.indentLeftPt}pt`, textIndent: 0 } : {}),
              }}
            >
              <span className="note-editor-toc__text-row">{heading.text}</span>
            </li>
          ) : (
            <li
              key={heading.id}
              className={`note-editor-toc__item note-editor-toc__item--level-${heading.level}`}
              data-level={heading.level}
              dir={tableRtl ? "rtl" : undefined}
              {...{ [PAGE_ROW_ATTR]: index }}
              {...{ [TOC_ROW_ID_ATTR]: heading.id }}
              {...(cachedWordLine(heading.id) !== undefined ? { [TOC_WORD_LINE_ATTR]: "" } : {})}
              data-modified-style={
                referenceStyles?.[`TOC${heading.level}` as ReferenceStyleId]
                  ? "true"
                  : undefined
              }
              data-align={
                referenceStyles?.[`TOC${heading.level}` as ReferenceStyleId]
                  ?.textAlign ?? undefined
              }
              style={{
                ...(rowLookByHeading?.get(heading) ?? nativeLook?.levels.get(heading.level)),
                ...startEndIndentCss(
                  referenceStyleCss(referenceStyles?.[`TOC${heading.level}` as ReferenceStyleId]),
                  tableRtl,
                ),
                // The Word line this row was last laid out with, from the
                // first paint (tocWordLineCache); layoutTocWordLines confirms it.
                ...(cachedWordLine(heading.id) !== undefined ? { lineHeight: `${cachedWordLine(heading.id)}px` } : {}),
              }}
            >
              {settings.hyperlinks && !editable ? (
                <button
                  type="button"
                  className="note-editor-toc__link"
                  data-testid="document-toc-link"
                  data-anchor-id={heading.id}
                  data-toc-tail={leadersOn ? "leader" : undefined}
                  onClick={() => handleEntryClick(heading.id)}
                >
                  <TocEntryContent
                    heading={heading}
                    settings={settings}
                    fallback={t("toc.untitled")}
                    pageLabel={pageLabelOf(heading)}
                  />
                </button>
              ) : (
                // While editing, an entry is text: a click places the caret
                // in it and Ctrl/Cmd+Click follows the link, as in Word.
                <span
                  className="note-editor-toc__link"
                  data-testid={settings.hyperlinks ? "document-toc-link" : "document-toc-label"}
                  data-anchor-id={heading.id}
                  data-toc-tail={leadersOn ? "leader" : undefined}
                  title={
                    settings.hyperlinks
                      ? followLinkHint(t("editor.imageLinkHint"), isMacPlatform())
                      : undefined
                  }
                  onClick={
                    settings.hyperlinks
                      ? (event) => {
                          if (!event.metaKey && !event.ctrlKey) return;
                          event.preventDefault();
                          handleEntryClick(heading.id);
                        }
                      : undefined
                  }
                >
                  <TocEntryContent
                    heading={heading}
                    settings={settings}
                    fallback={t("toc.untitled")}
                    pageLabel={pageLabelOf(heading)}
                    onEditEntry={editable ? stableEntryEdit : undefined}
                    entryEditable={!entriesHeld}
                    onTextInput={stableRelayoutLeaders}
                    onEntryLeft={stableEntryLeft}
                    onEntryHistory={stableEntryHistory}
                  />
                </span>
              )}
            </li>
          ))}
        </ul>
      )}
      {nativeLook?.fieldEnd && allHeadings.length > 0 && (slice.position === "whole" || slice.position === "tail") && !endsItsSection ? (
        <p className="note-editor-toc__field-end" aria-hidden style={nativeLook.fieldEnd}>
          {"\u200b"}
        </p>
      ) : null}
    </NodeViewWrapper>
  );
}

const TableOfContents = Node.create<{
  /** Says a table of contents asked for in a table cell went after the table (referencesButtons). */
  onPlacedAfterTable?: () => void;
}>({
  name: "tableOfContents",
  group: "block",
  atom: true,
  draggable: true,
  selectable: true,

  addOptions() {
    return { onPlacedAfterTable: undefined };
  },

  addAttributes() {
    return {
      levels: {
        default: "1-3",
        parseHTML: (element: HTMLElement) =>
          normalizeTocSettings({
            levels: element.getAttribute("data-toc-levels"),
          }).levels,
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-levels": normalizeTocSettings(attrs).levels,
        }),
      },
      hyperlinks: {
        default: true,
        parseHTML: (element: HTMLElement) =>
          element.getAttribute("data-toc-hyperlinks") !== "false",
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-hyperlinks": normalizeTocSettings(attrs).hyperlinks
            ? "true"
            : "false",
        }),
      },
      showPageNumbers: {
        default: true,
        parseHTML: (element: HTMLElement) =>
          element.getAttribute("data-toc-show-page-numbers") !== "false",
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-show-page-numbers": normalizeTocSettings(attrs)
            .showPageNumbers
            ? "true"
            : "false",
        }),
      },
      rightAlignPageNumbers: {
        default: true,
        parseHTML: (element: HTMLElement) =>
          element.getAttribute("data-toc-right-align-page-numbers") !== "false",
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-right-align-page-numbers": normalizeTocSettings(attrs)
            .rightAlignPageNumbers
            ? "true"
            : "false",
        }),
      },
      tabLeader: {
        default: "dot",
        parseHTML: (element: HTMLElement) =>
          normalizeTocSettings({
            tabLeader: element.getAttribute("data-toc-tab-leader"),
          }).tabLeader,
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-tab-leader": normalizeTocSettings(attrs).tabLeader,
        }),
      },
      format: {
        default: "template",
        parseHTML: (element: HTMLElement) =>
          normalizeTocSettings({
            format: element.getAttribute("data-toc-format"),
          }).format,
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-format": normalizeTocSettings(attrs).format,
        }),
      },
      title: {
        default: null,
        parseHTML: (element: HTMLElement) =>
          normalizeTocSettings({
            title: element.getAttribute("data-toc-title"),
          }).title,
        renderHTML: (attrs: Record<string, unknown>) => {
          const title = normalizeTocSettings(attrs).title;
          return title === null ? {} : { "data-toc-title": title };
        },
      },
      useOutlineLevels: {
        default: true,
        parseHTML: (element: HTMLElement) =>
          element.getAttribute("data-toc-outline-levels") !== "false",
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-outline-levels": normalizeTocSettings(attrs).useOutlineLevels
            ? "true"
            : "false",
        }),
      },
      entryFields: {
        default: false,
        parseHTML: (element: HTMLElement) =>
          element.getAttribute("data-toc-entry-fields") === "true",
        renderHTML: (attrs: Record<string, unknown>) => ({
          "data-toc-entry-fields": normalizeTocSettings(attrs).entryFields
            ? "true"
            : "false",
        }),
      },
      styleLevels: {
        default: [],
        parseHTML: (element: HTMLElement) => {
          const serialized = element.getAttribute("data-toc-style-levels");
          if (serialized === null || serialized.length > 20_000) return [];
          try {
            return normalizeTocSettings({ styleLevels: JSON.parse(serialized) })
              .styleLevels;
          } catch {
            return [];
          }
        },
        renderHTML: (attrs: Record<string, unknown>) => {
          const levels = normalizeTocSettings(attrs).styleLevels;
          return levels.length === 0
            ? {}
            : { "data-toc-style-levels": JSON.stringify(levels) };
        },
      },
      preservedSwitches: {
        default: "",
        parseHTML: (element: HTMLElement) =>
          normalizeTocSettings({
            preservedSwitches: element.getAttribute("data-toc-switches"),
          }).preservedSwitches,
        renderHTML: (attrs: Record<string, unknown>) => {
          const switches = normalizeTocSettings(attrs).preservedSwitches;
          return switches ? { "data-toc-switches": switches } : {};
        },
      },
      cachedEntries: {
        default: null,
        parseHTML: (element: HTMLElement) => {
          const serialized = element.getAttribute("data-toc-entries");
          if (serialized === null || serialized.length > 1_000_000) return null;
          try {
            return normalizeTocEntrySnapshot(JSON.parse(serialized));
          } catch {
            return null;
          }
        },
        renderHTML: (attrs: Record<string, unknown>) => {
          const entries = normalizeTocEntrySnapshot(attrs.cachedEntries);
          return entries === null
            ? {}
            : { "data-toc-entries": JSON.stringify(entries) };
        },
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-type="table-of-contents"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      "div",
      mergeAttributes(HTMLAttributes, { "data-type": "table-of-contents" }),
    ];
  },

  addNodeView() {
    return reactNodeViewWithLivePosition(TableOfContentsView, {
      // A copy whose row range the page ledger changed draws its rows at
      // once: the ledger reads them in the same frame.
      update: updateRowSlicedNodeView,
      // An entry being typed into owns its keys and pointer: ProseMirror
      // must not read them as edits of the document around the table.
      // The content-control tab's buttons and menu own theirs too.
      stopEvent: ({ event }) =>
        event.target instanceof HTMLElement &&
        (event.target.closest("[data-toc-entry-text][contenteditable]") !== null ||
          event.target.closest(`[${TOC_CONTROL_TAB_ATTR}]`) !== null),
    });
  },

  addProseMirrorPlugins() {
    return [tocRowPressPlugin()];
  },

  addKeyboardShortcuts() {
    return {
      // Word's F9 (Update Field) on a table of contents opens its Update
      // Table dialog.
      F9: ({ editor }) => {
        const { selection } = editor.state;
        if (!(selection instanceof NodeSelection)) return false;
        if (selection.node.type.name !== this.name) return false;
        if (!editor.isEditable) return false;
        requestTocControl(editor, { action: "update" });
        return true;
      },
    };
  },
});

export default TableOfContents;
