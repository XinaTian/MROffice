/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { latexToOmml } from "@mrnote/core/web/lib/document-export/latex-omml.ts";
import { mathTextReplaced } from "@mrnote/core/web/lib/office-math-text-replace.ts";

/**
 * An equation's characters as Find reads them: the text of its math runs,
 * the characters Word stores in the equation (`m:t`) and finds there, in the
 * order the equation is written ("Dose=weight×15mg/kg" for
 * `Dose=weight\times 15 mg/kg`; math-mode spaces draw nothing). Characters
 * of one run of text read together; a structure between them (a fraction's
 * bar, a script, a radical) is a boundary, U+FFFC, so "152" is never found
 * across the numerator `a+15` and the denominator `2`.
 */
export const EQUATION_FIND_BOUNDARY = "￼";

const XML_ENTITIES: Readonly<Record<string, string>> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

function unescapeXml(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi, (full, name: string) => {
    if (name[0] === "#") {
      const code = name[1] === "x" || name[1] === "X" ? Number.parseInt(name.slice(2), 16) : Number(name.slice(1));
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    return XML_ENTITIES[name.toLowerCase()] ?? full;
  });
}

/** What may stand between two `m:t` of one run of text: run wrappers only. */
const SAME_RUN_GAP = /^(?:<\/m:t>|<\/m:r>|<m:r>|<m:rPr>(?:(?!<\/m:rPr>).)*<\/m:rPr>|<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>|<m:t(?:\s[^>]*)?>)*$/s;

const findTextCache = new Map<string, string>();
const FIND_TEXT_CACHE_LIMIT = 512;

/** The characters Find reads in the equation `latex` (see above). */
export function documentEquationFindText(latex: string): string {
  const cached = findTextCache.get(latex);
  if (cached !== undefined) return cached;
  let omml = "";
  try {
    omml = latexToOmml(latex);
  } catch {
    omml = "";
  }
  let text = "";
  let previousEnd = -1;
  for (const match of omml.matchAll(/<m:t(?:\s[^>]*)?>([^<]*)<\/m:t>/g)) {
    const at = match.index ?? 0;
    const value = unescapeXml(match[1] ?? "");
    if (previousEnd >= 0 && text && !SAME_RUN_GAP.test(omml.slice(previousEnd, at))) {
      if (!text.endsWith(EQUATION_FIND_BOUNDARY)) text += EQUATION_FIND_BOUNDARY;
    }
    text += value;
    previousEnd = at + match[0].length;
  }
  if (text.endsWith(EQUATION_FIND_BOUNDARY)) text = text.slice(0, -1);
  if (findTextCache.size >= FIND_TEXT_CACHE_LIMIT) {
    const oldest = findTextCache.keys().next().value;
    if (oldest !== undefined) findTextCache.delete(oldest);
  }
  findTextCache.set(latex, text);
  return text;
}



















type MathAlphabetTable = {
  capital: number;
  small: number;
  digit?: number;
  capitalGreek?: number;
  smallGreek?: number;
  /** Letters Unicode draws outside the alphabet's block (its reserved holes). */
  letterlike?: Readonly<Record<string, number>>;
};

const MATH_ALPHABETS = {
  italic: { capital: 0x1d434, small: 0x1d44e, capitalGreek: 0x1d6e2, smallGreek: 0x1d6fc, letterlike: { h: 0x210e } },
  bold: { capital: 0x1d400, small: 0x1d41a, digit: 0x1d7ce, capitalGreek: 0x1d6a8, smallGreek: 0x1d6c2 },
  boldItalic: { capital: 0x1d468, small: 0x1d482, digit: 0x1d7ce, capitalGreek: 0x1d71c, smallGreek: 0x1d736 },
  script: {
    capital: 0x1d49c,
    small: 0x1d4b6,
    letterlike: {
      B: 0x212c, E: 0x2130, F: 0x2131, H: 0x210b, I: 0x2110, L: 0x2112, M: 0x2133, R: 0x211b,
      e: 0x212f, g: 0x210a, o: 0x2134,
    },
  },
  boldScript: { capital: 0x1d4d0, small: 0x1d4ea },
  fraktur: { capital: 0x1d504, small: 0x1d51e, letterlike: { C: 0x212d, H: 0x210c, I: 0x2111, R: 0x211c, Z: 0x2128 } },
  boldFraktur: { capital: 0x1d56c, small: 0x1d586 },
  doubleStruck: {
    capital: 0x1d538,
    small: 0x1d552,
    digit: 0x1d7d8,
    letterlike: { C: 0x2102, H: 0x210d, N: 0x2115, P: 0x2119, Q: 0x211a, R: 0x211d, Z: 0x2124 },
  },
  sans: { capital: 0x1d5a0, small: 0x1d5ba, digit: 0x1d7e2 },
  sansItalic: { capital: 0x1d608, small: 0x1d622, digit: 0x1d7e2 },
  sansBold: { capital: 0x1d5d4, small: 0x1d5ee, digit: 0x1d7ec, capitalGreek: 0x1d756, smallGreek: 0x1d770 },
  sansBoldItalic: { capital: 0x1d63c, small: 0x1d656, digit: 0x1d7ec, capitalGreek: 0x1d790, smallGreek: 0x1d7aa },
  monospace: { capital: 0x1d670, small: 0x1d68a, digit: 0x1d7f6 },
} satisfies Record<string, MathAlphabetTable>;

export type MathRunAlphabet = keyof typeof MATH_ALPHABETS | "asStored";

/** Each math style Word was seen to draw in an alphabet: `m:scr` value, then `m:sty` ("" none or `i`). */
const STYLE_ALPHABETS: Readonly<Record<string, Readonly<Record<string, MathRunAlphabet>>>> = {
  roman: { "": "italic", b: "bold", bi: "boldItalic" },
  script: { "": "script", p: "script", b: "boldScript", bi: "boldScript" },
  fraktur: { "": "fraktur", p: "fraktur", b: "boldFraktur", bi: "boldFraktur" },
  "double-struck": { "": "doubleStruck", p: "doubleStruck", b: "doubleStruck" },
  "sans-serif": { "": "sansItalic", p: "sans", b: "sansBold", bi: "sansBoldItalic" },
  monospace: { "": "monospace", p: "monospace", b: "monospace" },
};

/** A run's alphabet from its `m:rPr` XML (empty: the default math style). */
export function mathRunAlphabet(runProperties: string): MathRunAlphabet {
  if (/<m:nor\b/.test(runProperties)) return "asStored";
  const script = /<m:scr\s+m:val="([^"]+)"/.exec(runProperties)?.[1] ?? "roman";
  const style = /<m:sty\s+m:val="([^"]+)"/.exec(runProperties)?.[1] ?? "i";
  return STYLE_ALPHABETS[script]?.[style === "i" ? "" : style] ?? "asStored";
}

/** One stored character as the alphabet draws it. */
export function mathShownCharacter(character: string, alphabet: MathRunAlphabet): string {
  if (alphabet === "asStored" || character.length !== 1) return character;
  const table: MathAlphabetTable = MATH_ALPHABETS[alphabet];
  const letterlike = table.letterlike?.[character];
  if (letterlike !== undefined) return String.fromCodePoint(letterlike);
  const code = character.charCodeAt(0);
  if (code >= 0x41 && code <= 0x5a) return String.fromCodePoint(table.capital + code - 0x41);
  if (code >= 0x61 && code <= 0x7a) return String.fromCodePoint(table.small + code - 0x61);
  if (code >= 0x30 && code <= 0x39 && table.digit !== undefined) return String.fromCodePoint(table.digit + code - 0x30);
  if (code >= 0x391 && code <= 0x3a9 && code !== 0x3a2 && table.capitalGreek !== undefined) {
    return String.fromCodePoint(table.capitalGreek + code - 0x391);
  }
  if (code >= 0x3b1 && code <= 0x3c9 && table.smallGreek !== undefined) {
    return String.fromCodePoint(table.smallGreek + code - 0x3b1);
  }
  return character;
}

export type EquationShownText = {
  text: string;
  /** For each UTF-16 unit of `text` (and its end): the find text's offset it stands for. */
  stored: number[];
  /** For each UTF-16 unit of the find text: the alphabet its run draws it in. */
  alphabets: MathRunAlphabet[];
};

const shownTextCache = new Map<string, EquationShownText>();

/**
 * The characters Word's Find reads in the equation `latex`: its find text
 * (`documentEquationFindText`, the same runs and boundaries) with each run's
 * letters as Word draws them (`mathShownCharacter`), and for each UTF-16 unit
 * of it (and its end) the offset in the find text it stands for, so a match
 * found in what is shown is replaced where it is stored; and the alphabet
 * each stored character is drawn in.
 */
export function documentEquationShownText(latex: string): EquationShownText {
  const cached = shownTextCache.get(latex);
  if (cached) return cached;
  const storedText = documentEquationFindText(latex);
  let omml = "";
  try {
    omml = latexToOmml(latex);
  } catch {
    omml = "";
  }
  // The alphabet of each stored character, run by run, in the order the find text reads them.
  const alphabets: MathRunAlphabet[] = [];
  for (const match of omml.matchAll(/<m:t(?:\s[^>]*)?>([^<]*)<\/m:t>/g)) {
    const at = match.index ?? 0;
    const runStart = Math.max(omml.lastIndexOf("<m:r>", at), omml.lastIndexOf("<m:r ", at));
    const properties = runStart >= 0 ? /<m:rPr>((?:(?!<\/m:rPr>).)*)<\/m:rPr>/s.exec(omml.slice(runStart, at))?.[1] ?? "" : "";
    const alphabet = mathRunAlphabet(properties);
    const count = Array.from(unescapeXml(match[1] ?? "")).length;
    for (let character = 0; character < count; character += 1) alphabets.push(alphabet);
  }
  let text = "";
  const stored: number[] = [];
  const storedAlphabets: MathRunAlphabet[] = [];
  let index = 0;
  let run = 0;
  for (const character of storedText) {
    const alphabet = character === EQUATION_FIND_BOUNDARY ? "asStored" : alphabets[run++] ?? "asStored";
    const shown = mathShownCharacter(character, alphabet);
    for (let unit = 0; unit < shown.length; unit += 1) stored.push(index);
    for (let unit = 0; unit < character.length; unit += 1) storedAlphabets.push(alphabet);
    text += shown;
    index += character.length;
  }
  stored.push(index);
  const result = { text, stored, alphabets: storedAlphabets };
  if (shownTextCache.size >= FIND_TEXT_CACHE_LIMIT) {
    const oldest = shownTextCache.keys().next().value;
    if (oldest !== undefined) shownTextCache.delete(oldest);
  }
  shownTextCache.set(latex, result);
  return result;
}

/**
 * The equation `latex` with its found characters `[start, end)` replaced by
 * `replacement`, written in its LaTeX (`mathTextReplaced`, the rule PowerPoint
 * Find & Replace and the AI's equation edits use); null when the LaTeX cannot
 * follow, or when the edited equation would not read exactly the characters
 * the replacement makes (a reordered script, a character LaTeX spells as
 * structure). The caller then leaves the equation as it is: it is never
 * written as plain text in its place.
 */
export function documentEquationTextReplaced(
  latex: string,
  start: number,
  end: number,
  replacement: string,
): string | null {
  const text = documentEquationFindText(latex);
  if (start < 0 || end > text.length || end <= start) return null;
  const edited = mathTextReplaced(text, latex, start, end, replacement, { spacesInsignificant: true });
  if (!edited || edited.latex === latex) return null;
  // A space the replacement holds draws nothing in math mode, as one in the
  // LaTeX does not: the characters compare without spaces.
  const unspaced = (value: string) => value.replace(/ /g, "");
  return unspaced(documentEquationFindText(edited.latex)) === unspaced(edited.text) ? edited.latex : null;
}
