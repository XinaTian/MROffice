/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import cellPitchFaces from "./excel-windows-cell-pitch-faces.json";
import data from "./excel-windows-faces.json";




















export interface ExcelWindowsFaces {
  /** The face its Latin text is drawn in. */
  latin: string;
  /** The face its Han and kana are drawn in. */
  han: string;
  /** The face its Hangul is drawn in. */
  hangul: string;
}

/** The record's own family class (`<family val>`) and charset (`<charset val>`). */
export interface ExcelFontRecordClass {
  family?: number | null;
  charset?: number | null;
}

/**
 * The class a page carries for a font record whose face Windows lacks
 * (`nativeGrid.font.record`, a cell style's `fontRecord`; the API's
 * font_record_class, reading xlsxFontRecordClass): `{}` when the record states
 * none, which GDI draws in Arial. Undefined for anything else -- a page
 * imported before carries none and keeps drawing the name by its corpus
 * majority.
 */
export function excelFontRecordOf(value: unknown): ExcelFontRecordClass | undefined {
  if (value === null || typeof value !== "object" || Array.isArray(value)) return undefined;
  const out: ExcelFontRecordClass = {};
  for (const key of ["family", "charset"] as const) {
    const entry = (value as Record<string, unknown>)[key];
    if (entry === undefined) continue;
    if (typeof entry !== "number" || !Number.isInteger(entry) || entry < 0 || entry > 255) return undefined;
    out[key] = entry;
  }
  return out;
}

type Table = Record<string, Record<string, ExcelWindowsFaces>>;
const DRAWN: ReadonlyMap<string, string> = new Map(Object.entries((data as { drawn: Record<string, string> }).drawn));
const LACKING: ReadonlySet<string> = new Set((data as { lacking: string[] }).lacking);
/** A face name with a qualifier in brackets after it -- Excel for Mac's theme
 * font names in its UI's language ("Calibri (Corpo)", "Calibri (Cuerpo)",
 * "Calibri Light (Títulos)") -- names no face Windows has: drawn by the
 * record's class, Arial for one that states none (R564-X97's own truth; the
 * API's _QUALIFIED_NAME). */
const QUALIFIED_NAME = /^[^()]*[^() ] \([^()]+\)(_x0000_)?$/;
/** The switch back (`window.__xlsxFallbackFaceWrapRoomOff = true`, look-win
 * 277; the API's MRAI_XLSX_FALLBACK_FACE_WRAP_ROOM_OFF): a qualified name is
 * drawn as its own name again, and a face the hinted table lacks wraps in the
 * padded column (reading 1416's web half), both halves at once. */
export function xlsxFallbackFaceWrapRoomOff(): boolean {
  return (globalThis as { __xlsxFallbackFaceWrapRoomOff?: unknown }).__xlsxFallbackFaceWrapRoomOff === true;
}
function qualifiedName(key: string): boolean {
  return QUALIFIED_NAME.test(key) && !xlsxFallbackFaceWrapRoomOff();
}





function lackingFace(key: string): boolean {
  return LACKING.has(key) || key.includes('"') || qualifiedName(key);
}
const RECORDLESS: ReadonlyMap<string, string> = new Map(Object.entries((data as { recordless?: Record<string, string> }).recordless ?? {}));
const IMPLIED_FAMILY: ReadonlyMap<string, number> = new Map(
  Object.entries((data as { impliedFamily?: Record<string, number> }).impliedFamily ?? {}),
);
const SUBSTITUTES = (data as unknown as { substitutes: { family: Record<string, ExcelWindowsFaces>; charset: Table } }).substitutes;

/** The faces GDI maps a font record Windows lacks to, by its charset and family class. */
export function excelWindowsSubstitute(record: ExcelFontRecordClass = {}): ExcelWindowsFaces {
  const charset = record.charset == null ? undefined : SUBSTITUTES.charset[String(record.charset)];
  // A charset's own pick for the family, else its pick for any family; a
  // charset that names only some families (161 Greek: script 4 and
  // decorative 5) leaves the rest to the family table (probe fresh-co).
  const faces = charset ? charset[String(record.family)] ?? charset["*"] : undefined;
  return faces ?? SUBSTITUTES.family[String(record.family)] ?? SUBSTITUTES.family["*"];
}

/**
 * The faces Windows Excel draws `name` in, where that is not `name` itself;
 * undefined for a face it has (or one the probe did not reach). `name` as the
 * file states it (a trailing space is part of it).
 */
export function excelWindowsDrawnFaces(
  name: string | null | undefined,
  record?: ExcelFontRecordClass,
): ExcelWindowsFaces | undefined {
  if (!name) return undefined;
  const key = name.toLowerCase();
  // A face it lacks, with the record's own class: GDI's pick for that class
  // (a record that states none, `{}`, is Arial's).
  if (lackingFace(key) && record) {
    // A Mac PostScript name stating no class: GDI's pick by the name (lookwin
    // p234-lw: TimesNewRomanPSMT alone is Times New Roman; with family 2, as
    // Excel for Mac writes it, Arial, R462-X17).
    const recordless = record.family == null && record.charset == null ? RECORDLESS.get(key) : undefined;
    if (recordless) return facesOf(recordless);
    // A Times alias or full name (Times New Roman Regular, Tms Rmn, CG Times)
    // is roman to GDI where the record states no family: charset 134 draws
    // it in MingLiU-ExtB, not SimSun; family 2 still Arial (lookwin p315-lw,
    // R485-X67).
    const implied = record.family == null ? IMPLIED_FAMILY.get(key) : undefined;
    return excelWindowsSubstitute(implied == null ? record : { ...record, family: implied });
  }
  const drawn = DRAWN.get(key);
  // A qualified name the probe did not reach, its record not carried: GDI's
  // pick for a record stating no class.
  if (!drawn && qualifiedName(key)) {
    const implied = IMPLIED_FAMILY.get(key);
    return excelWindowsSubstitute(implied == null ? {} : { family: implied });
  }
  if (!drawn) return undefined;
  // Else the face its records in real files land on (明朝: MS PMincho), or
  // the face Windows aliases the name to (Helvetica, Times), with its links.
  return facesOf(drawn);
}

const FACES_BY_LATIN: ReadonlyMap<string, ExcelWindowsFaces> = (() => {
  const out = new Map<string, ExcelWindowsFaces>();
  const add = (faces: ExcelWindowsFaces) => {
    if (!out.has(faces.latin)) out.set(faces.latin, faces);
  };
  for (const faces of Object.values(SUBSTITUTES.family)) add(faces);
  for (const byFamily of Object.values(SUBSTITUTES.charset)) for (const faces of Object.values(byFamily)) add(faces);
  return out;
})();

function facesOf(latin: string): ExcelWindowsFaces {
  return FACES_BY_LATIN.get(latin) ?? { latin, han: SUBSTITUTES.family["*"].han, hangul: SUBSTITUTES.family["*"].hangul };
}

/**
 * The lower-case key Office metric tables (digit widths, row heights, print
 * and wrap advances) are read under for `family`: the face Windows Excel
 * draws it in. A record that says nothing of its class is the Arial a name
 * Windows lacks is drawn in.
 */
export function excelWindowsFaceKey(family: string | null | undefined, record?: ExcelFontRecordClass | null): string {
  const own = (family ?? "").trim();
  const drawn = excelWindowsDrawnFaces(own, record ?? undefined);
  return (drawn?.latin ?? own).toLowerCase();
}

const CELL_PITCH_FACES: ReadonlySet<string> = new Set((cellPitchFaces as { faces: string[] }).faces);

/**
 * Whether `family` is a fixed-pitch East Asian face of GDI's (ＭＳ ゴシック,
 * ＭＳ 明朝, 黑体, 新宋体, 細明體, 楷体, 仿宋, 굴림체, 돋움체, 바탕체, 궁서체):
 * Windows Excel prints each of its full-width characters twice the half-width
 * cell wide, 2 x floor(ppem / 2 + 0.5) printer dots, not at the em as it sets
 * 宋体's or ＭＳ Ｐゴシック's (lookwin p186-lw; the API's
 * excel_windows_cell_pitch, the same table).
 */
export function excelWindowsCellPitch(family: string | null | undefined): boolean {
  return !!family && CELL_PITCH_FACES.has(family.trim().replace(/^["']|["']$/g, "").trim().toLowerCase());
}
