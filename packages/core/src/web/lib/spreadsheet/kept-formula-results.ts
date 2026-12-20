/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { matchingChartValueCache } from "./chart-value-cache";
import { coerceLiteral, ERRORS, isArrayValue, isFormulaError, isKnownFunction, type CellValue, type EngineValue } from "./formula-engine";

export type KeptFormulaResultKind = "number" | "text" | "boolean" | "error";

/** One area a held formula reads: zero-based [top, left, bottom, right] on
 *  `sheet`, and the values the file stores in it ("row:col"; a blank left out). */
export type KeptFormulaInput = Readonly<{
  sheet: string;
  area: readonly [number, number, number, number];
  cells: Readonly<Record<string, readonly [KeptFormulaResultKind, number | string | boolean]>>;
}>;

/** A cell's `keptResult`: the file's cached `<v>` of the formula it names. */
export type KeptFormulaResult = Readonly<{
  /** The cell's formula ("=..."), exactly as its `value` holds it. */
  formula: string;
  kind: KeptFormulaResultKind;
  value: number | string | boolean;
  /** A held result's inputs (kept_formula_results.py `held_result`). */
  inputs?: readonly KeptFormulaInput[];
}>;

/** One area a held array formula reads, zero-based [top, left, bottom, right]
 *  on `sheet` (whole rows and columns too), with the digest of the values the
 *  file stores in it (`keptAreaDigest`) and how many cells hold one. */
export type KeptArrayInput = Readonly<{
  sheet: string;
  area: readonly [number, number, number, number];
  crc: number;
  count: number;
  /** [rows, columns] the area has moved, whole, since the file was read (a row
   *  or column inserted or deleted before it: structural.ts
   *  keptArrayMovedWithLines). The digest names each value by its place in the
   *  file, so it is taken over the places less this. Absent: not moved. */
  shift?: readonly [number, number];
}>;







export function keptArrayInputSpent(area: readonly [number, number, number, number]): { crc: number; count: number } {
  return { crc: 0, count: (area[2] - area[0] + 1) * (area[3] - area[1] + 1) + 1 };
}

/** Whether an input's digest is spent (`keptArrayInputSpent`). */
export function keptArrayInputIsSpent(input: Pick<KeptArrayInput, "area" | "count">): boolean {
  const [top, left, bottom, right] = input.area;
  return input.count > (bottom - top + 1) * (right - left + 1);
}

/** An array anchor's `keptArray`: the file's values over the range of the
 *  legacy array formula it names ("row:col" from the anchor; a cell the file
 *  stores nothing for left out). */
export type KeptArrayResult = Readonly<{
  /** The anchor's formula ("=..."), exactly as its `value` holds it. */
  formula: string;
  /** The anchor's `arrayRef`, as the cell holds it. */
  ref: string;
  height: number;
  width: number;
  cells: Readonly<Record<string, readonly [KeptFormulaResultKind, number | string | boolean]>>;
  inputs: readonly KeptArrayInput[];
}>;







export const MAX_KEPT_ARRAY_CELLS = 200_000;
const MAX_KEPT_ARRAY_ROWS = 1_048_576;
const MAX_KEPT_ARRAY_COLUMNS = 16_384;

/** The most cells a held result's inputs span (the importer's MAX_INPUT_CELLS). */
export const MAX_KEPT_INPUT_CELLS = 4096;
const MAX_KEPT_INPUT_AREAS = 64;

const STRING_LITERAL = /"(?:[^"]|"")*"/g;
// `(?:^|[^…])` instead of a lookbehind (Safari < 16.4 cannot compile one);
// both are only tested, so consuming the character before is the same.
const EXTERNAL_DATA_FUNCTION =
  /(?:^|[^A-Za-z0-9_.])(?:_xlfn\.)?(?:CUBEKPIMEMBER|CUBEMEMBERPROPERTY|CUBEMEMBER|CUBERANKEDMEMBER|CUBESETCOUNT|CUBESET|CUBEVALUE|RTD)\s*\(/i;
// [1]Sheet1!A1, [1]!Name, '[1]Sheet 1'!A1, [Book.xlsx]Sheet!A1,
// '[Book.xlsx]Sheet'!A1 -- never a table's [Column] or [@Column], nor
// [0]!Name (this workbook's own name, P16_56737).
const EXTERNAL_WORKBOOK_REFERENCE =
  /(?:^|[^A-Za-z0-9_.\]])\[[1-9]\d*\][^[\]!(),]*!|'\[[^\]]+\][^']*'!|(?:^|[^A-Za-z0-9_.\]])\[[^[\]]+\.xl[a-z]{1,2}\][^[\]!(),]*!/i;

/** Whether a formula reads data MRAI cannot reach (cube, RTD, another workbook). */
export function formulaReadsExternalData(formula: string): boolean {
  if (typeof formula !== "string" || !formula.trimStart().startsWith("=")) return false;
  const code = formula.replace(STRING_LITERAL, '""');
  return EXTERNAL_DATA_FUNCTION.test(code) || EXTERNAL_WORKBOOK_REFERENCE.test(code);
}

const BINDS_NAMES = /(?:^|[^A-Za-z0-9_.])(?:_xlfn\.)?(?:LET|LAMBDA)\s*\(/i;
const QUOTED_SHEET = /'(?:[^']|'')*'/g;
const BRACKET_TEXT = /\[[^[\]]*\]/g;

/**
 * Whether a formula may hold the file's value as a held result: it calls a
 * function this engine does not have (never IMAGE, which this engine draws),
 * binds no names of its own (LET, LAMBDA) and reads no external data. The
 * importer judges it with the workbook's defined names too (a LAMBDA name is
 * a function); this is the check that the cell still holds such a formula.
 */
export function formulaHoldsCachedResult(formula: string): boolean {
  if (typeof formula !== "string" || !formula.trimStart().startsWith("=") || formulaReadsExternalData(formula)) return false;
  const code = formula.replace(STRING_LITERAL, '""').replace(QUOTED_SHEET, "''").replace(BRACKET_TEXT, "[]");
  if (BINDS_NAMES.test(code)) return false;
  let unknown = false;
  // The call's "(" is looked ahead at, not consumed: a call opening right
  // after another's "(" -- Google Sheets' IFERROR(__xludf.DUMMYFUNCTION(..),
  // 67.28) -- needs it as its own boundary. Consumed, the unknown function
  // was never seen, the engine calculated IFERROR's fallback and a save
  
  for (const match of code.matchAll(/(^|[^\w.!$'\]])([A-Za-z_][\w.]*)(?=\s*\()/g)) {
    const name = match[2]!.replace(/^(?:_xlfn\.|_xlws\.)+/i, "").toUpperCase();
    if (name === "IMAGE") return false;
    if (!isKnownFunction(name)) unknown = true;
  }
  return unknown;
}

function validKeptValue(kind: unknown, value: unknown): boolean {
  if (kind === "number") return typeof value === "number" && Number.isFinite(value);
  if (kind === "boolean") return typeof value === "boolean";
  return (kind === "text" || kind === "error") && typeof value === "string";
}

/** A held result's `inputs` as stored, or null when malformed or too large. */
function readKeptInputs(raw: unknown): KeptFormulaInput[] | null {
  if (!Array.isArray(raw) || raw.length === 0 || raw.length > MAX_KEPT_INPUT_AREAS) return null;
  const out: KeptFormulaInput[] = [];
  let span = 0;
  for (const entry of raw) {
    if (typeof entry !== "object" || entry === null) return null;
    const { sheet, area, cells } = entry as Record<string, unknown>;
    if (typeof sheet !== "string" || !sheet || !Array.isArray(area) || area.length !== 4) return null;
    if (!area.every((n) => Number.isSafeInteger(n) && (n as number) >= 0)) return null;
    const [top, left, bottom, right] = area as number[];
    if (top! > bottom! || left! > right!) return null;
    span += (bottom! - top! + 1) * (right! - left! + 1);
    if (span > MAX_KEPT_INPUT_CELLS || typeof cells !== "object" || cells === null || Array.isArray(cells)) return null;
    const read: Record<string, readonly [KeptFormulaResultKind, number | string | boolean]> = {};
    for (const [key, value] of Object.entries(cells as Record<string, unknown>)) {
      const match = /^(\d+):(\d+)$/.exec(key);
      if (!match || !Array.isArray(value) || value.length !== 2 || !validKeptValue(value[0], value[1])) return null;
      const row = Number(match[1]);
      const col = Number(match[2]);
      if (row < top! || row > bottom! || col < left! || col > right!) return null;
      read[key] = [value[0] as KeptFormulaResultKind, value[1] as number | string | boolean];
    }
    out.push({ sheet, area: [top!, left!, bottom!, right!], cells: read });
  }
  return out;
}

/** Whether `value`, the engine's value of an input cell now, is the one the
 *  file stored there (`stored`; undefined: a blank). A number calculated here
 *  may differ from Excel's in its last bits. */
export function keptInputHolds(
  value: EngineValue,
  stored: readonly [KeptFormulaResultKind, number | string | boolean] | undefined,
): boolean {
  const scalar = isArrayValue(value) ? (value.grid[0]?.[0] ?? null) : value;
  if (stored === undefined) return scalar === null;
  const [kind, expected] = stored;
  if (kind === "number") {
    if (typeof scalar !== "number") return false;
    const a = scalar;
    const b = expected as number;
    return a === b || Math.abs(a - b) <= 1e-12 * Math.max(Math.abs(a), Math.abs(b));
  }
  if (kind === "error") return isFormulaError(scalar) && scalar.code === String(expected).toUpperCase();
  return scalar === expected;
}

/** A cell's stored `keptResult`, or null when it states none (or a malformed one). */
export function readKeptFormulaResult(raw: unknown): KeptFormulaResult | null {
  if (typeof raw !== "object" || raw === null) return null;
  const { formula, kind, value, inputs } = raw as Record<string, unknown>;
  if (typeof formula !== "string" || !formula.startsWith("=")) return null;
  if (!validKeptValue(kind, value)) return null;
  if (inputs === undefined) return { formula, kind: kind as KeptFormulaResultKind, value: value as number | string | boolean };
  const read = readKeptInputs(inputs);
  return read ? { formula, kind: kind as KeptFormulaResultKind, value: value as number | string | boolean, inputs: read } : null;
}

/** Whether a stored result still belongs to its formula as one this engine
 *  cannot calculate: over external data, or held (`formulaHoldsCachedResult`). */
function keptFormulaApplies(formula: string): boolean {
  return formulaReadsExternalData(formula) || formulaHoldsCachedResult(formula);
}

/** The value the engine answers for a kept result. */
export function keptFormulaResultValue(kept: KeptFormulaResult): CellValue {
  if (kept.kind === "error") {
    const error = coerceLiteral(String(kept.value).toUpperCase());
    return typeof error === "object" && error !== null ? error : ERRORS.NA;
  }
  return kept.value;
}

/** An anchor's stored `keptArray`, or null when it states none (or a malformed one). */
export function readKeptArrayResult(raw: unknown): KeptArrayResult | null {
  if (typeof raw !== "object" || raw === null) return null;
  const { formula, ref, height, width, cells, inputs } = raw as Record<string, unknown>;
  if (typeof formula !== "string" || !formula.startsWith("=") || typeof ref !== "string" || !ref) return null;
  if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width)) return null;
  const rows = height as number;
  const cols = width as number;
  if (rows < 1 || cols < 1 || rows > MAX_KEPT_ARRAY_ROWS || cols > MAX_KEPT_ARRAY_COLUMNS) return null;
  if (typeof cells !== "object" || cells === null || Array.isArray(cells)) return null;
  let storedRows = 1;
  let storedCols = 1;
  for (const [key, value] of Object.entries(cells as Record<string, unknown>)) {
    const match = /^(\d+):(\d+)$/.exec(key);
    if (!match || Number(match[1]) >= rows || Number(match[2]) >= cols) return null;
    if (!Array.isArray(value) || value.length !== 2 || !validKeptValue(value[0], value[1])) return null;
    storedRows = Math.max(storedRows, Number(match[1]) + 1);
    storedCols = Math.max(storedCols, Number(match[2]) + 1);
  }
  if (rows * cols > MAX_KEPT_ARRAY_CELLS && storedRows * storedCols > MAX_KEPT_ARRAY_CELLS) return null;
  if (!Array.isArray(inputs) || inputs.length > MAX_KEPT_INPUT_AREAS) return null;
  for (const entry of inputs) {
    if (typeof entry !== "object" || entry === null) return null;
    const { sheet, area, crc, count, shift } = entry as Record<string, unknown>;
    if (typeof sheet !== "string" || !sheet || !Array.isArray(area) || area.length !== 4) return null;
    if (!area.every((n) => Number.isSafeInteger(n) && (n as number) >= 0)) return null;
    if ((area[0] as number) > (area[2] as number) || (area[1] as number) > (area[3] as number)) return null;
    if (shift !== undefined) {
      if (!Array.isArray(shift) || shift.length !== 2 || !shift.every((n) => Number.isSafeInteger(n))) return null;
      if ((shift[0] as number) > (area[0] as number) || (shift[1] as number) > (area[1] as number)) return null;
    }
    if (!Number.isSafeInteger(crc) || (crc as number) < 0 || !Number.isSafeInteger(count) || (count as number) < 0) return null;
  }
  return raw as KeptArrayResult;
}







export function keptArrayResultValue(kept: KeptArrayResult): { __array: true; grid: CellValue[][] } {
  const places: Array<readonly [number, number, CellValue]> = [];
  let rows = 1;
  let cols = 1;
  for (const key of Object.keys(kept.cells)) {
    const [kind, value] = kept.cells[key]!;
    const colon = key.indexOf(":");
    const row = Number(key.slice(0, colon));
    const col = Number(key.slice(colon + 1));
    rows = Math.max(rows, row + 1);
    cols = Math.max(cols, col + 1);
    places.push([row, col, keptFormulaResultValue({ formula: kept.formula, kind, value })]);
  }
  const grid: CellValue[][] = Array.from({ length: rows }, () => Array<CellValue>(cols).fill(null));
  for (const [row, col, value] of places) grid[row]![col] = value;
  return { __array: true, grid };
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

/**
 * The digest of an area's values, the same on both sides (the importer's
 * `area_digest`): CRC-32 (zlib's) of the UTF-8 text of one line per cell
 * holding a value, in row order -- "row:col", a tab, the value, a newline. A
 * number is "n" and its twelve significant digits ("0" for zero, else
 * mantissa "e" exponent: 1.25 is n1.25000000000e0), a text "t" and itself
 * (the empty text is a blank), a logical "b1"/"b0", an error "e" and its
 * code. `add` answers false for a value that has no line (the area then
 * holds something the file could not have stored).
 */
export function keptAreaDigest(): {
  add(row: number, col: number, value: EngineValue): boolean;
  done(): { crc: number; count: number };
} {
  let crc = 0xffffffff;
  let count = 0;
  const byte = (b: number) => { crc = CRC_TABLE[(crc ^ b) & 0xff]! ^ (crc >>> 8); };
  const text = (line: string) => {
    for (let i = 0; i < line.length; i += 1) {
      let code = line.charCodeAt(i);
      if (code >= 0xd800 && code <= 0xdbff && i + 1 < line.length) {
        const low = line.charCodeAt(i + 1);
        if (low >= 0xdc00 && low <= 0xdfff) { code = 0x10000 + ((code - 0xd800) << 10) + (low - 0xdc00); i += 1; }
      }
      if (code < 0x80) byte(code);
      else if (code < 0x800) { byte(0xc0 | (code >> 6)); byte(0x80 | (code & 0x3f)); }
      else if (code < 0x10000) { byte(0xe0 | (code >> 12)); byte(0x80 | ((code >> 6) & 0x3f)); byte(0x80 | (code & 0x3f)); }
      else { byte(0xf0 | (code >> 18)); byte(0x80 | ((code >> 12) & 0x3f)); byte(0x80 | ((code >> 6) & 0x3f)); byte(0x80 | (code & 0x3f)); }
    }
  };
  return {
    add(row, col, value) {
      const scalar = isArrayValue(value) ? (value.grid[0]?.[0] ?? null) : value;
      if (scalar === null || scalar === "") return true;
      let token: string;
      if (typeof scalar === "number") {
        if (!Number.isFinite(scalar)) return false;
        if (scalar === 0) token = "n0";
        else {
          const [mantissa, exponent] = scalar.toExponential(11).split("e");
          token = `n${mantissa}e${Number(exponent)}`;
        }
      } else if (typeof scalar === "string") token = `t${scalar}`;
      else if (typeof scalar === "boolean") token = scalar ? "b1" : "b0";
      else if (isFormulaError(scalar)) token = `e${scalar.code}`;
      else return false;
      text(`${row}:${col}\t${token}\n`);
      count += 1;
      return true;
    },
    done: () => ({ crc: (crc ^ 0xffffffff) >>> 0, count }),
  };
}

/** One serialisable entry: "row:col", formula, kind, value as text; "pending"
 *  marks the file's last value of a formula that reads a sheet not filled in
 *  yet; a held result carries its inputs after a null marker. */
export type KeptFormulaResultEntry =
  | readonly [string, string, KeptFormulaResultKind, string]
  | readonly [string, string, KeptFormulaResultKind, string, "pending"]
  | readonly [string, string, KeptFormulaResultKind, string, null, readonly KeptFormulaInput[]]
  // A held array (`keptArray`): its anchor, formula and the stored record.
  | readonly [string, string, "array", KeptArrayResult];

// A sheet qualifier: 'Quoted name'! or a bare name (or First:Last) before "!".
const SHEET_QUALIFIER = /'((?:[^']|'')+)'!|([^\s'!"(),=+\-*/^&<>:;{}[\]]+(?::[^\s'!"(),=+\-*/^&<>:;{}[\]]+)?)!/g;

/**
 * Whether a formula names one of `sheets` (lowercased names) in a reference:
 * `Name!A1`, `'Na me'!A1`, or either end of a 3-D `First:Last!A1`.
 */
export function formulaReadsSheets(formula: string, sheets: ReadonlySet<string>): boolean {
  if (sheets.size === 0 || typeof formula !== "string" || !formula.includes("!")) return false;
  const code = formula.replace(STRING_LITERAL, '""');
  for (const match of code.matchAll(SHEET_QUALIFIER)) {
    const quoted = match[1] !== undefined;
    const name = (quoted ? match[1].replace(/''/g, "'") : match[2]).toLowerCase();
    // [1]Sheet!A1 and '[Book.xlsx]Sheet'!A1 are another workbook's sheets.
    if (name.startsWith("[") || (!quoted && code[match.index - 1] === "]")) continue;
    if (sheets.has(name)) return true;
    const colon = name.indexOf(":");
    if (colon > 0 && (sheets.has(name.slice(0, colon)) || sheets.has(name.slice(colon + 1)))) return true;
  }
  return false;
}

const KEPT_ERROR_CODES = new Set([
  "#DIV/0!", "#VALUE!", "#NAME?", "#REF!", "#N/A", "#NUM!", "#SPILL!", "#CALC!", "#NULL!",
]);
const NUMBER_LIKE = /^[\s(+\-−]*[$€£¥¥₩]?\s*[\d.,]/u;

/** The result a formula cell's stamps state (`chartValueCache` bound to the
 *  formula, else `display`), as the first paint reads it (stored-formula-results). */
function stampedFormulaResult(
  formula: string,
  cell: { display?: unknown; chartValueCache?: unknown },
): readonly [KeptFormulaResultKind, string] | null {
  if (matchingChartValueCache(cell.chartValueCache, formula)) return ["number", String(cell.chartValueCache.value)];
  const display = cell.display;
  if (typeof display !== "string") return null;
  if (display === "TRUE" || display === "FALSE") return ["boolean", display === "TRUE" ? "true" : "false"];
  if (KEPT_ERROR_CODES.has(display)) return ["error", display];
  if (display.startsWith("#") || NUMBER_LIKE.test(display)) return null;
  return ["text", display];
}












export function keptFormulaResultEntries(
  cells: Readonly<Record<string, { value?: unknown; keptResult?: unknown; keptArray?: unknown; arrayRef?: unknown } | undefined>>,
  covered: ReadonlySet<string>,
  pending?: {
    readonly sheets: ReadonlySet<string>;
    readonly cells: Readonly<Record<string, { value?: unknown; display?: unknown; chartValueCache?: unknown } | undefined>>;
  },
): KeptFormulaResultEntry[] {
  const entries: KeptFormulaResultEntry[] = [];
  if (pending && pending.sheets.size > 0) {
    for (const key in pending.cells) {
      const cell = pending.cells[key];
      const formula = cell?.value;
      if (typeof formula !== "string" || formula.charCodeAt(0) !== 61 || covered.has(key)) continue;
      if (!formulaReadsSheets(formula, pending.sheets)) continue;
      const stamped = stampedFormulaResult(formula, cell!);
      if (stamped) entries.push([key, formula, stamped[0], stamped[1], "pending"]);
    }
  }
  const held = entries.length ? new Set(entries.map((entry) => entry[0])) : null;
  for (const key of Object.keys(cells)) {
    const cell = cells[key];
    if (cell?.keptArray && !covered.has(key) && !held?.has(key)) {
      // The array still as the file has it: the same formula over the same range.
      const array = readKeptArrayResult(cell.keptArray);
      if (array && cell.value === array.formula && cell.arrayRef === array.ref) entries.push([key, array.formula, "array", array]);
    }
    if (!cell?.keptResult || covered.has(key)) continue;
    const kept = readKeptFormulaResult(cell.keptResult);
    if (!kept || cell.value !== kept.formula || !keptFormulaApplies(kept.formula) || held?.has(key)) continue;
    entries.push(kept.inputs
      ? [key, kept.formula, kept.kind, String(kept.value), null, kept.inputs]
      : [key, kept.formula, kept.kind, String(kept.value)]);
  }
  return entries;
}

/** What the engine holds for a kept array: the file's values laid over the
 *  range (`height` x `width`) and the areas whose digests must still hold. */
export type KeptArrayAnswer = Readonly<{
  height: number;
  width: number;
  value: { __array: true; grid: CellValue[][] };
  inputs: readonly KeptArrayInput[];
}>;

/**
 * The engine's `keptFormulaResult` option over `entries`: the kept value of
 * the cell at (row, col) while the sheet's raw cell still holds its formula.
 */
export function keptFormulaResultOption(
  entries: readonly KeptFormulaResultEntry[] | undefined,
  readRaw: (row: number, col: number) => string | null,
): {
  keptFormulaResult?: (row: number, col: number) => CellValue | undefined;
  keptFormulaInputs?: (row: number, col: number) => readonly KeptFormulaInput[] | undefined;
  keptArrayResult?: (row: number, col: number) => KeptArrayAnswer | undefined;
} {
  if (!entries?.length) return {};
  const arrays = new Map<string, KeptArrayAnswer>();
  const byKey = new Map<string, CellValue>();
  const formulas = new Map<string, string>();
  const inputsByKey = new Map<string, readonly KeptFormulaInput[]>();
  for (const entry of entries) {
    if (entry[2] === "array") {
      const array = readKeptArrayResult(entry[3]);
      if (array && array.formula === entry[1]) {
        arrays.set(entry[0], { height: array.height, width: array.width, value: keptArrayResultValue(array), inputs: array.inputs });
        formulas.set(entry[0], entry[1]);
      }
      continue;
    }
    const [key, formula, kind, text, pending, inputs] = entry;
    const kept = readKeptFormulaResult({
      formula,
      kind,
      value: kind === "number" ? Number(text) : kind === "boolean" ? text === "true" : text,
      ...(inputs ? { inputs } : {}),
    });
    if (!kept || (pending !== "pending" && !keptFormulaApplies(formula))) continue;
    byKey.set(key, keptFormulaResultValue(kept));
    formulas.set(key, formula);
    if (kept.inputs) inputsByKey.set(key, kept.inputs);
  }
  if (!byKey.size && !arrays.size) return {};
  const holds = (row: number, col: number) => {
    const key = `${row}:${col}`;
    const formula = formulas.get(key);
    return formula !== undefined && readRaw(row, col) === formula ? key : null;
  };
  return {
    keptFormulaResult: (row: number, col: number) => {
      const key = holds(row, col);
      return key === null ? undefined : byKey.get(key);
    },
    ...(arrays.size
      ? {
          keptArrayResult: (row: number, col: number) => {
            const key = holds(row, col);
            return key === null ? undefined : arrays.get(key);
          },
        }
      : {}),
    ...(inputsByKey.size
      ? {
          keptFormulaInputs: (row: number, col: number) => {
            const key = holds(row, col);
            return key === null ? undefined : inputsByKey.get(key);
          },
        }
      : {}),
  };
}
