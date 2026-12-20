/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A slide text box's or shape's run in its script faces (PPTX readings row
 * 1053).
 *
 * A DrawingML run names three faces -- `a:latin`, `a:ea`, `a:cs` -- and each
 * character draws from the slot of its script. The page states them as the
 * run's `fontFamily` (the Latin slot) and `scriptFaces` `{ ea, cs }` (the
 * faces its East Asian and complex-script words draw from): the shape a table
 * cell's `scriptFaces` has (row 833), and the meaning Word's run fonts have in
 * a document (the `fontFamily` / `fontCjkFamily` / `fontCsFamily` marks).
 *
 * ONE rule draws such a run, here and on the server
 * (`run_face_pieces`, apps/api/app/services/file_adapters/pptx/run_script_faces.py):
 * the per-character slot routing Word's fonts use
 * (`resolveFontScriptSlices`), which is the rule the reading before the row
 * cut a mixed run by -- so a run stating script faces draws exactly the
 * pieces that reading stored. The shared cases are
 * `presentation-run-script-faces.cases.json`.
 */

import { resolveFontScriptSlices } from "../components/office-ribbon/officeFontScriptSlots";
import { officeEastAsianSymbols } from "./office-fonts/office-east-asian-faces";

export interface RunScriptFaces {
  /** The face the run's East Asian words draw from (`a:ea`). */
  ea?: string;
  /** The face the run's complex-script words draw from (`a:cs`). */
  cs?: string;
}

const SLOTS = ["ea", "cs"] as const;
const plainFace = (value: unknown): value is string =>
  typeof value === "string" && value.trim() === value && value.length > 0 && value.length <= 200 &&
  !value.startsWith("+") && !/[<>\u0000-\u001f\\"';{}]/.test(value);

/** `value` as a run's `scriptFaces`, or undefined when it states no face. */
export function normalizeRunScriptFaces(value: unknown): RunScriptFaces | undefined {
  if (!value || typeof value !== "object" || Array.isArray(value)) return undefined;
  const out: RunScriptFaces = {};
  for (const slot of SLOTS) {
    const face = (value as Record<string, unknown>)[slot];
    if (plainFace(face)) out[slot] = face;
  }
  return out.ea || out.cs ? out : undefined;
}

export function runScriptFacesEqual(a: RunScriptFaces | undefined, b: RunScriptFaces | undefined): boolean {
  return (a?.ea ?? undefined) === (b?.ea ?? undefined) && (a?.cs ?? undefined) === (b?.cs ?? undefined);
}

/**
 * Which of a run's script faces the theme gives it (PPTX reading row 1346, `scriptFaceRoles`): the slot's heading or
 * body face, or the face the theme lists for the run's language -- neither the run nor a level it inherits names one,
 * and the file states none. A new theme gives the run its own, as `themeFontRole` does the Latin face; a face set by
 * name takes the slot's role away.
 */
export interface RunScriptFaceRoles {
  ea?: "heading" | "body";
  cs?: "heading" | "body";
}

const ROLE = (value: unknown): value is "heading" | "body" => value === "heading" || value === "body";

/** `value` as a run's `scriptFaceRoles`, kept for the slots `faces` states; undefined when none is left. */
export function normalizeRunScriptFaceRoles(value: unknown, faces: RunScriptFaces | undefined): RunScriptFaceRoles | undefined {
  if (!faces || !value || typeof value !== "object" || Array.isArray(value)) return undefined;
  const out: RunScriptFaceRoles = {};
  for (const slot of SLOTS) {
    const role = (value as Record<string, unknown>)[slot];
    if (faces[slot] && ROLE(role)) out[slot] = role;
  }
  return out.ea || out.cs ? out : undefined;
}

export function runScriptFaceRolesEqual(a: RunScriptFaceRoles | undefined, b: RunScriptFaceRoles | undefined): boolean {
  return (a?.ea ?? undefined) === (b?.ea ?? undefined) && (a?.cs ?? undefined) === (b?.cs ?? undefined);
}

/**
 * `roles` without the slots whose face `next` changed from `before`: a face set there is the person's own (the font
 * dialog's Asian text font, Replace Fonts), so it stops following the theme. Undefined when no role is left.
 */
export function scriptFaceRolesKept(
  roles: RunScriptFaceRoles | undefined,
  before: RunScriptFaces | undefined,
  next: RunScriptFaces | undefined,
): RunScriptFaceRoles | undefined {
  if (!roles) return undefined;
  const out: RunScriptFaceRoles = {};
  for (const slot of SLOTS) {
    const role = roles[slot];
    if (role && next?.[slot] && next[slot] === before?.[slot]) out[slot] = role;
  }
  return out.ea || out.cs ? out : undefined;
}

/**
 * The marks PowerPoint draws from a run's East Asian slot whatever its
 * language, beside the East Asian scripts' own characters, and the curly
 * quotation marks, drawn from it in a run of Chinese, Japanese or Korean
 * (Windows' PDFs of rounds 400 to 693; the counts stand at the server's
 * `POWERPOINT_EAST_ASIAN_MARKS`, run_script_faces.py). Any other mark is the
 * Latin slot's.
 */
const EAST_ASIAN_MARK = /[\u00a7\u00a8\u00b0\u00b1\u00b4\u00d7\u00f7]/;
const EAST_ASIAN_QUOTE = /[\u2018\u2019\u201c\u201d]/;
const EAST_ASIAN_LANGUAGE = /^(?:zh|ja|ko)/i;

/** Whether PowerPoint draws a mark of `text`, a run of `language`, from its East Asian slot. */
export function drawsEastAsianMarks(text: string, language?: unknown): boolean {
  return EAST_ASIAN_MARK.test(text) || (typeof language === "string" && EAST_ASIAN_LANGUAGE.test(language.trim()) && EAST_ASIAN_QUOTE.test(text));
}

/**
 * Whether PowerPoint draws `character`, a symbol -- a circled number, a
 * square, a star --, from an East Asian slot that names `eastAsian`: it does
 * where that is an East Asian face that has it, whatever the run's language
 * and whether its Latin face has it or not (the server's
 * `draws_east_asian_symbols`; reading row 1290).
 */
function drawsEastAsianSymbol(character: string, eastAsian: string | undefined): boolean {
  return eastAsian !== undefined && officeEastAsianSymbols(eastAsian).has(character);
}

/** The face `style`'s East Asian words draw from: its script face, else its `fontFamily`. */
export function runEastAsianFace(style: { fontFamily?: string; scriptFaces?: RunScriptFaces } | undefined): string | undefined {
  return style?.scriptFaces?.ea ?? style?.fontFamily;
}

/**
 * THE way a run stating `scriptFaces` is drawn: `[words, face]` pieces, each
 * character from the slot PowerPoint draws it from -- East Asian words and
 * the marks and symbols it draws with them (`drawsEastAsianMarks`,
 * `drawsEastAsianSymbol`) from `scriptFaces.ea`,
 * complex-script words from `scriptFaces.cs`, everything else (and the words
 * of a slot the run does not state) from `fontFamily`.
 * Null for a run stating no script faces: it draws in its one `fontFamily`.
 */
export function presentationRunFacePieces(
  text: string,
  style: { fontFamily?: string; scriptFaces?: RunScriptFaces } | undefined,
): Array<[string, string]> | null {
  const faces = normalizeRunScriptFaces(style?.scriptFaces);
  const latin = style?.fontFamily;
  if (!faces || !latin || !text) return null;
  const pieces: Array<[string, string]> = [];
  const add = (words: string, face: string) => {
    const last = pieces[pieces.length - 1];
    if (last && last[1] === face) last[0] += words;
    else pieces.push([words, face]);
  };
  const language = (style as { proofingLanguage?: unknown } | undefined)?.proofingLanguage;
  const marks = faces.ea !== undefined && drawsEastAsianMarks(text, language);
  const symbols = officeEastAsianSymbols(faces.ea);
  for (const slice of resolveFontScriptSlices([
    { text, primary: latin, eastAsia: faces.ea ?? latin, complexScript: faces.cs ?? null },
  ])) {
    const words = text.slice(slice.from, slice.to);
    const face = slice.value ?? latin;
    if (slice.slot !== "primary" || (!marks && !symbols.size)) {
      add(words, face);
      continue;
    }
    for (const character of words) add(character, symbols.has(character) || (marks && drawsEastAsianMarks(character, language)) ? faces.ea! : face);
  }
  return pieces;
}

/** Whether a run of a text body (its `paragraphs`, else its `runs`) states the face its East Asian words and marks draw from. */
export function textStatesEastAsianFace(body: { paragraphs?: unknown; runs?: unknown }): boolean {
  const rows = Array.isArray(body.paragraphs) && body.paragraphs.length ? (body.paragraphs as unknown[]) : [body];
  return rows.some((row) => {
    const runs = (row as { runs?: unknown } | null)?.runs;
    return Array.isArray(runs) && runs.some((run) => normalizeRunScriptFaces((run as { style?: { scriptFaces?: unknown } } | null)?.style?.scriptFaces)?.ea !== undefined);
  });
}

type RunLike = { readonly text: string; readonly style?: object };
type FacedStyle = { fontFamily?: string; scriptFaces?: RunScriptFaces } & Record<string, unknown>;

/**
 * `runs` with each run stating script faces cut into the pieces it draws,
 * each a run of one `fontFamily` (no `scriptFaces`): what every painter and
 * measurer of a text body takes. The same array when no run states any; a
 * field or an equation stays one piece, in the face of its first character.
 */
export function presentationRunsInDisplayFaces<T extends RunLike>(runs: readonly T[]): readonly T[] {
  if (!runs.some((run) => (run.style as FacedStyle | undefined)?.scriptFaces)) return runs;
  const out: T[] = [];
  for (const run of runs) {
    const style = run.style as FacedStyle | undefined;
    if (!style?.scriptFaces) {
      out.push(run);
      continue;
    }
    const { scriptFaces: _scriptFaces, ...plain } = style;
    const pieces = presentationRunFacePieces(run.text, style);
    if (!pieces) {
      // No Latin face of its own (or no words): not a run of this form, left as it is.
      out.push(run);
      continue;
    }
    if ("field" in run || "math" in run) {
      out.push({ ...run, style: { ...plain, fontFamily: pieces[0][1] } } as T);
      continue;
    }
    for (const [words, face] of pieces) {
      const piece: Record<string, unknown> = { ...plain, fontFamily: face };
      // The theme font the Latin slot follows is not these words'.
      if (face !== plain.fontFamily) delete piece.themeFontRole;
      out.push({ ...run, text: words, style: piece } as T);
    }
  }
  return out;
}

/**
 * A table cell's runs with the marks and symbols PowerPoint draws from its
 * East Asian slot (`EAST_ASIAN_MARK`, `drawsEastAsianSymbol`) each a run in
 * the cell's `scriptFaces.ea` (readings rows 1288 and 1290): what the cell's
 * drawing takes. The quotation marks stay
 * in the Latin face: a cell keeps no run's language. The same array where
 * there is nothing to cut.
 */
export function tableCellRunsInDisplayFaces<T extends RunLike>(runs: readonly T[], scriptFaces: unknown): readonly T[] {
  const face = normalizeRunScriptFaces(scriptFaces)?.ea;
  const taken = (character: string) => EAST_ASIAN_MARK.test(character) || drawsEastAsianSymbol(character, face);
  if (!face || !runs.some((run) => Array.from(run.text).some(taken))) return runs;
  return runs.flatMap((run) => {
    if ("math" in run || "field" in run) return [run];
    const pieces: { text: string; own: boolean }[] = [];
    for (const character of run.text) {
      const own = taken(character);
      const last = pieces[pieces.length - 1];
      if (last && last.own === own) last.text += character;
      else pieces.push({ text: character, own });
    }
    if (!pieces.some((piece) => piece.own)) return [run];
    return pieces.map(({ text, own }) => (own ? ({ ...run, text, style: { ...run.style, fontFamily: face } } as T) : { ...run, text }));
  });
}

/**
 * The face the ribbon's font box shows for `words` of one run style: the face
 * they draw in -- an East Asian run's East Asian face, as before the row and
 * as PowerPoint's box shows the font of the words selected -- and undefined
 * (the box left empty) when they draw in more than one. No words (a caret):
 * the style's `fontFamily`, the face Latin words typed there take. A mark drawn
 * or a symbol drawn from the East Asian slot among other words ("30 °C",
 * "★ Title") does not empty the box: it shows the words' face, as it did
 * before such marks had their own.
 */
export function presentationFontBoxFace(
  style: { fontFamily?: string; scriptFaces?: RunScriptFaces } | undefined,
  words: string,
): string | undefined {
  const language = (style as { proofingLanguage?: unknown } | undefined)?.proofingLanguage;
  const eastAsian = normalizeRunScriptFaces(style?.scriptFaces)?.ea;
  const others = [...words].filter((character) => !drawsEastAsianMarks(character, language) && !drawsEastAsianSymbol(character, eastAsian)).join("");
  const pieces = presentationRunFacePieces(others.trim() ? others : words, style);
  if (!pieces) return style?.fontFamily;
  const faces = new Set(pieces.filter(([text]) => text.trim() !== "").map(([, face]) => face));
  return faces.size === 1 ? [...faces][0] : faces.size === 0 ? style?.fontFamily : undefined;
}
