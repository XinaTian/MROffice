/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A LaTeX formula as the words a line of text shows for it: "T地球/T星球",
 * "x² + aₙ", "η". The server's own rendering of a table of contents' row
 * (`app/services/latex_unicode.py`, `latex_to_unicode(latex,
 * unmarked_scripts=True)`), character for character: the editor writes a row
 * from its heading, the server reads the row back, and the words must not
 * change between them. `latex-linear-text.fixture.json` holds formulas with
 * the words both sides give; a change here or there turns its tests red.
 *
 * A formula using anything the rendering cannot show faithfully (a matrix, an
 * unknown command) gives null, never a half-translated line.
 *
 * `tex-unicode.ts` is another rendering, for canvases that raise and lower
 * runs; its words for the same formula differ (`x^(n+1)`, spacing).
 */

type AtomClass = "ord" | "op" | "bin" | "rel" | "open" | "close" | "punct" | "space" | "frac" | "root";
type Context = "display" | "tight" | "script";

/** Every command that is one symbol. */
const SYMBOLS: Readonly<Record<string, string>> = {
  times: "×", div: "÷", cdot: "⋅", ast: "∗", pm: "±", mp: "∓", circ: "∘", bullet: "∙", star: "⋆", oplus: "⊕",
  ominus: "⊖", otimes: "⊗", oslash: "⊘", odot: "⊙", le: "≤", leq: "≤", ge: "≥", geq: "≥", ne: "≠", neq: "≠",
  approx: "≈", equiv: "≡", propto: "∝", sim: "∼", simeq: "≃", cong: "≅", asymp: "≍", ll: "≪", gg: "≫",
  prec: "≺", succ: "≻", in: "∈", notin: "∉", ni: "∋", subset: "⊂", subseteq: "⊆", supset: "⊃", supseteq: "⊇",
  cap: "∩", cup: "∪", setminus: "∖", sqcup: "⊔", sqcap: "⊓", land: "∧", wedge: "∧", lor: "∨", vee: "∨",
  neg: "¬", lnot: "¬", forall: "∀", exists: "∃", nexists: "∄", emptyset: "∅", varnothing: "∅", infty: "∞",
  partial: "∂", nabla: "∇", to: "→", rightarrow: "→", leftarrow: "←", gets: "←", leftrightarrow: "↔",
  uparrow: "↑", downarrow: "↓", Rightarrow: "⇒", Leftarrow: "⇐", Leftrightarrow: "⇔", implies: "⇒", iff: "⇔",
  mapsto: "↦", longrightarrow: "⟶", longleftarrow: "⟵", cdots: "⋯", ldots: "…", dots: "…", dotsc: "…",
  vdots: "⋮", ddots: "⋱", prime: "′", angle: "∠", perp: "⊥", parallel: "∥", mid: "∣", vdash: "⊢", dashv: "⊣",
  models: "⊨", top: "⊤", bot: "⊥", therefore: "∴", because: "∵", hbar: "ħ", ell: "ℓ", Re: "ℜ", Im: "ℑ",
  aleph: "ℵ", wp: "℘", imath: "ı", jmath: "ȷ", langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋",
  lceil: "⌈", rceil: "⌉", vert: "|", Vert: "‖", lbrace: "{", rbrace: "}", backslash: "\\", degree: "°",
  checkmark: "✓", dagger: "†", ddagger: "‡", lvert: "|", rvert: "|", lVert: "‖", rVert: "‖", colon: ":",
  dotsb: "⋯", dotsm: "⋯", dotsi: "⋯", dotso: "…", coloneqq: "≔", eqqcolon: "≕", triangleq: "≜", doteq: "≐",
  preceq: "⪯", succeq: "⪰", sqsubseteq: "⊑", sqsupseteq: "⊒", subsetneq: "⊊", supsetneq: "⊋", nsubseteq: "⊈",
  nsupseteq: "⊉", lesssim: "≲", gtrsim: "≳", leqslant: "⩽", geqslant: "⩾", nless: "≮", ngtr: "≯", nleq: "≰",
  ngeq: "≱", nsim: "≁", ncong: "≇", nmid: "∤", nparallel: "∦", Vdash: "⊩", hookrightarrow: "↪",
  hookleftarrow: "↩", rightharpoonup: "⇀", leftharpoonup: "↼", rightleftharpoons: "⇌", Uparrow: "⇑",
  Downarrow: "⇓", updownarrow: "↕", Updownarrow: "⇕", nearrow: "↗", searrow: "↘", swarrow: "↙", nwarrow: "↖",
  Longrightarrow: "⟹", Longleftarrow: "⟸", Longleftrightarrow: "⟺", longleftrightarrow: "⟷", longmapsto: "⟼",
  leadsto: "⇝", beth: "ℶ", gimel: "ℷ", complement: "∁", mho: "℧", triangle: "△", square: "□", Box: "□",
  blacksquare: "∎", diamond: "⋄", lozenge: "◊", uplus: "⊎", amalg: "⨿", triangleleft: "◁",
  triangleright: "▷", lhd: "⊲", rhd: "⊳", unlhd: "⊴", unrhd: "⊵", daleth: "ℸ", hslash: "ℏ", eth: "ð",
  wr: "≀", dotplus: "∔", boxplus: "⊞", boxminus: "⊟", boxtimes: "⊠", boxdot: "⊡", ltimes: "⋉", rtimes: "⋊",
  leftthreetimes: "⋋", rightthreetimes: "⋌", curlyvee: "⋎", curlywedge: "⋏", circledast: "⊛",
  circledcirc: "⊚", circleddash: "⊝", lessdot: "⋖", gtrdot: "⋗", lll: "⋘", ggg: "⋙", lessapprox: "⪅",
  gtrapprox: "⪆", bowtie: "⋈", pitchfork: "⋔", leftharpoondown: "↽", rightharpoondown: "⇁",
  upharpoonright: "↾", upharpoonleft: "↿", downharpoonright: "⇂", downharpoonleft: "⇃", nprec: "⊀",
  nsucc: "⊁", nsubset: "⊄", nsupset: "⊅", nvdash: "⊬", nvDash: "⊭", rightangle: "∟", measuredangle: "∡",
  sphericalangle: "∢", blacktriangle: "▲", triangledown: "▽", blacktriangledown: "▼", blacklozenge: "◆",
  bigcirc: "○", alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ϵ", varepsilon: "ε", zeta: "ζ",
  eta: "η", theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ",
  omicron: "ο", pi: "π", varpi: "ϖ", rho: "ρ", varrho: "ϱ", sigma: "σ", varsigma: "ς", tau: "τ",
  upsilon: "υ", phi: "ϕ", varphi: "φ", chi: "χ", psi: "ψ", omega: "ω", Gamma: "Γ", Delta: "Δ", Theta: "Θ",
  Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Upsilon: "Υ", Phi: "Φ", Psi: "Ψ", Omega: "Ω", varkappa: "ϰ",
  digamma: "ϝ", dag: "†", ddag: "‡", lt: "<", gt: ">", leftrightharpoons: "⇋", cdotp: "·", AA: "Å",
};
/** The spacing class of a symbol that is not an ordinary one. */
const SYMBOL_CLASSES: Readonly<Record<string, AtomClass>> = {
  times: "bin", div: "bin", cdot: "bin", ast: "bin", pm: "bin", mp: "bin", circ: "bin", bullet: "bin",
  star: "bin", oplus: "bin", ominus: "bin", otimes: "bin", oslash: "bin", odot: "bin", le: "rel", leq: "rel",
  ge: "rel", geq: "rel", ne: "rel", neq: "rel", approx: "rel", equiv: "rel", propto: "rel", sim: "rel",
  simeq: "rel", cong: "rel", asymp: "rel", ll: "rel", gg: "rel", prec: "rel", succ: "rel", in: "rel",
  notin: "rel", ni: "rel", subset: "rel", subseteq: "rel", supset: "rel", supseteq: "rel", cap: "bin",
  cup: "bin", setminus: "bin", sqcup: "bin", sqcap: "bin", land: "bin", wedge: "bin", lor: "bin", vee: "bin",
  to: "rel", rightarrow: "rel", leftarrow: "rel", gets: "rel", leftrightarrow: "rel", uparrow: "rel",
  downarrow: "rel", Rightarrow: "rel", Leftarrow: "rel", Leftrightarrow: "rel", implies: "rel", iff: "rel",
  mapsto: "rel", longrightarrow: "rel", longleftarrow: "rel", perp: "rel", parallel: "rel", mid: "rel",
  vdash: "rel", dashv: "rel", models: "rel", therefore: "rel", because: "rel", langle: "open",
  rangle: "close", lfloor: "open", rfloor: "close", lceil: "open", rceil: "close", lbrace: "open",
  rbrace: "close", lvert: "open", rvert: "close", lVert: "open", rVert: "close", colon: "punct",
  subsetneq: "rel", supsetneq: "rel", lesssim: "rel", gtrsim: "rel", leqslant: "rel", geqslant: "rel",
  rightleftharpoons: "rel", Uparrow: "rel", Downarrow: "rel", updownarrow: "rel", lt: "rel", gt: "rel",
  leftrightharpoons: "rel",
};
/** A symbol typed as itself, with the class its command has. */
const CHAR_CLASSES: Readonly<Record<string, AtomClass>> = {
  "×": "bin", "÷": "bin", "⋅": "bin", "∗": "bin", "±": "bin", "∓": "bin", "∘": "bin", "∙": "bin", "⋆": "bin",
  "⊕": "bin", "⊖": "bin", "⊗": "bin", "⊘": "bin", "⊙": "bin", "≤": "rel", "≥": "rel", "≠": "rel", "≈": "rel",
  "≡": "rel", "∝": "rel", "∼": "rel", "≃": "rel", "≅": "rel", "≍": "rel", "≪": "rel", "≫": "rel", "≺": "rel",
  "≻": "rel", "∈": "rel", "∉": "rel", "∋": "rel", "⊂": "rel", "⊆": "rel", "⊃": "rel", "⊇": "rel", "∩": "bin",
  "∪": "bin", "∖": "bin", "⊔": "bin", "⊓": "bin", "∧": "bin", "∨": "bin", "→": "rel", "←": "rel", "↔": "rel",
  "↑": "rel", "↓": "rel", "⇒": "rel", "⇐": "rel", "⇔": "rel", "↦": "rel", "⟶": "rel", "⟵": "rel", "⊥": "rel",
  "∥": "rel", "∣": "rel", "⊢": "rel", "⊣": "rel", "⊨": "rel", "∴": "rel", "∵": "rel", "⟨": "open",
  "⟩": "close", "⌊": "open", "⌋": "close", "⌈": "open", "⌉": "close", "{": "open", "}": "close",
  "‖": "close", "⊊": "rel", "⊋": "rel", "≲": "rel", "≳": "rel", "⩽": "rel", "⩾": "rel", "⇌": "rel",
  "⇑": "rel", "⇓": "rel", "↕": "rel", "⇋": "rel", "∑": "op", "∏": "op", "∐": "op", "⋃": "op", "⋂": "op",
  "⋁": "op", "⋀": "op", "⨁": "op", "⨂": "op", "⨀": "op", "⨄": "op", "⨆": "op", "∫": "op", "∬": "op",
  "∭": "op", "∮": "op", "∯": "op", "∰": "op", "−": "bin",
};
const NARY: Readonly<Record<string, string>> = {
  sum: "∑", prod: "∏", coprod: "∐", bigcup: "⋃", bigcap: "⋂", bigvee: "⋁", bigwedge: "⋀", bigoplus: "⨁",
  bigotimes: "⨂", bigodot: "⨀", biguplus: "⨄", bigsqcup: "⨆", int: "∫", iint: "∬", iiint: "∭", oint: "∮",
  oiint: "∯", oiiint: "∰",
};
const ACCENTS: Readonly<Record<string, string>> = {
  mathring: "\u030a", hat: "\u0302", widehat: "\u0302", tilde: "\u0303", widetilde: "\u0303", bar: "\u0304",
  vec: "\u20d7", dot: "\u0307", ddot: "\u0308", dddot: "\u20db", check: "\u030c", breve: "\u0306",
  acute: "\u0301", grave: "\u0300",
};
const SUPERSCRIPTS: Readonly<Record<string, string>> = {
  "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹",
  "+": "⁺", "-": "⁻", "−": "⁻", "=": "⁼", "(": "⁽", ")": "⁾", a: "ᵃ", b: "ᵇ", c: "ᶜ", d: "ᵈ", e: "ᵉ", f: "ᶠ",
  g: "ᵍ", h: "ʰ", i: "ⁱ", j: "ʲ", k: "ᵏ", l: "ˡ", m: "ᵐ", n: "ⁿ", o: "ᵒ", p: "ᵖ", r: "ʳ", s: "ˢ", t: "ᵗ",
  u: "ᵘ", v: "ᵛ", w: "ʷ", x: "ˣ", y: "ʸ", z: "ᶻ", A: "ᴬ", B: "ᴮ", D: "ᴰ", E: "ᴱ", G: "ᴳ", H: "ᴴ", I: "ᴵ",
  J: "ᴶ", K: "ᴷ", L: "ᴸ", M: "ᴹ", N: "ᴺ", O: "ᴼ", P: "ᴾ", R: "ᴿ", T: "ᵀ", U: "ᵁ", V: "ⱽ", W: "ᵂ", "α": "ᵅ",
  "β": "ᵝ", "γ": "ᵞ", "δ": "ᵟ", "ε": "ᵋ", "θ": "ᶿ", "ι": "ᶥ", "φ": "ᶲ", "χ": "ᵡ",
};
const SUBSCRIPTS: Readonly<Record<string, string>> = {
  "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄", "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉",
  "+": "₊", "-": "₋", "−": "₋", "=": "₌", "(": "₍", ")": "₎", a: "ₐ", e: "ₑ", h: "ₕ", i: "ᵢ", j: "ⱼ", k: "ₖ",
  l: "ₗ", m: "ₘ", n: "ₙ", o: "ₒ", p: "ₚ", r: "ᵣ", s: "ₛ", t: "ₜ", u: "ᵤ", v: "ᵥ", x: "ₓ", "β": "ᵦ", "γ": "ᵧ",
  "ρ": "ᵨ", "φ": "ᵩ", "χ": "ᵪ",
};
const VULGAR_FRACTIONS: Readonly<Record<string, string>> = {
  "1/2": "½", "1/3": "⅓", "2/3": "⅔", "1/4": "¼", "3/4": "¾", "1/5": "⅕", "2/5": "⅖", "3/5": "⅗", "4/5": "⅘",
  "1/6": "⅙", "5/6": "⅚", "1/7": "⅐", "1/8": "⅛", "3/8": "⅜", "5/8": "⅝", "7/8": "⅞", "1/9": "⅑",
  "1/10": "⅒",
};
const FUNCTIONS = new Set("Pr arccos arcctg arcsin arctan arctg arg bmod ch cos cosec cosh cot cotg coth csc ctg cth deg det dim exp gcd hom ker lg ln log sec sh sin sinh tan tanh tg th".split(" "));

const LIMIT_FUNCTIONS: Readonly<Record<string, string>> = {
  lim: "lim", limsup: "lim sup", liminf: "lim inf", max: "max", min: "min", sup: "sup", inf: "inf",
};
const set = (words: string): ReadonlySet<string> => new Set(words.split(" "));
const REL_CHARS = set("= < > :");
const BIN_CHARS = set("+ - *");
const OPEN_CHARS = set("( [");
const CLOSE_CHARS = set(") ] ! ?");
const PUNCT_CHARS = set(", ;");
const CHAR_TEXT: Readonly<Record<string, string>> = { "-": "−", "'": "′" };
const SPACE_COMMANDS = set("quad qquad enspace enskip thinspace medspace thickspace space nobreakspace");
const IGNORED_COMMANDS = set(
  "displaystyle textstyle scriptstyle scriptscriptstyle limits nolimits nonumber notag negthinspace negmedspace negthickspace",
);
const TEXT_COMMANDS = set("text textrm textnormal textup textsf texttt textit mbox emph textbf");
const PLAIN_STYLE_COMMANDS = set("mathrm mathit mathsf mathtt mathnormal mathup");
const BOLD_STYLE_COMMANDS = set("mathbf boldsymbol bm mathbfup");
const BIG_COMMANDS = set("big Big bigg Bigg bigl bigr Bigl Bigr biggl biggr Biggl Biggr bigm Bigm biggm Biggm");
const KET_COMMANDS: Readonly<Record<string, readonly [string, string]>> = {
  ket: ["|", "⟩"], Ket: ["|", "⟩"], bra: ["⟨", "|"], Bra: ["⟨", "|"], braket: ["⟨", "⟩"], Braket: ["⟨", "⟩"],
};
const LINE_ACCENTS: Readonly<Record<string, string>> = { overline: "̅", underline: "̲" };
/** Superscripts written on the line in plain text: f′, ψ†, z*. */
const INLINE_SUPERSCRIPTS = set("′ ″ ‴ † ‡ * ∗ ⋆");
const DELIMITERS: Readonly<Record<string, string>> = {
  "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", "/": "/", "<": "⟨", ">": "⟩",
};
const DELIMITER_ESCAPES: Readonly<Record<string, string>> = { "{": "{", "}": "}", "|": "‖" };
const DELIMITER_COMMANDS: Readonly<Record<string, string>> = {
  langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉", lbrace: "{", rbrace: "}",
  vert: "|", Vert: "‖", lvert: "|", rvert: "|", lVert: "‖", rVert: "‖",
};
const DELIMITER_CLASSES: Readonly<Record<string, AtomClass>> = {
  "(": "open", "[": "open", "{": "open", "⟨": "open", "⌊": "open", "⌈": "open",
  ")": "close", "]": "close", "}": "close", "⟩": "close", "⌋": "close", "⌉": "close",
};
const BARRED_DELIMITER_CLASSES: Readonly<Record<string, AtomClass>> = {
  lvert: "open", rvert: "close", lVert: "open", rVert: "close",
};

class Unsupported extends Error {}

type TokenKind = "cmd" | "newrow" | "esc" | "lbrace" | "rbrace" | "sup" | "sub" | "amp" | "space" | "char";
interface Token {
  readonly kind: TokenKind;
  readonly value: string;
}
interface Atom {
  text: string;
  cls: AtomClass;
  compound: boolean;
  delimited: boolean;
}
interface Rendered {
  readonly text: string;
  readonly compound: boolean;
  readonly bare: boolean;
}

const own = (table: Readonly<Record<string, string>>, key: string): string | undefined =>
  Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined;
const atom = (text: string, cls: AtomClass = "ord", compound = false, delimited = false): Atom => ({
  text, cls, compound, delimited,
});
const COMBINING = /^\p{M}$/u;
const isCombining = (char: string): boolean => COMBINING.test(char) && !/^[ःऻा]$/.test(char);
const isSpace = (char: string): boolean => /^\s$/u.test(char);
/** CJK ideographs, kana, hangul and full-width forms: prose, never maths. */
const isWide = (char: string): boolean =>
  /^[ᄀ-ᅟ⺀-〾ぁ-㏿㐀-䶿一-鿿ꀀ-꓏ꥠ-꥿가-힣豈-﫿︐-︙︰-﹯！-｠￠-￦\u{1f300}-\u{1f64f}\u{1f900}-\u{1f9ff}\u{20000}-\u{3fffd}]$/u.test(char);
const isPrintable = (char: string): boolean => char === " " || !/^[\p{C}\p{Z}]$/u.test(char);
const singleGrapheme = (text: string): boolean => {
  const chars = Array.from(text);
  return chars.length > 0 && !isCombining(chars[0]) && chars.slice(1).every(isCombining);
};
const NUMBER = /^\d+(?:\.\d+)?$/;

/** `char` shifted from `first` to `target`, or null outside first..last. */
function shifted(char: string, first: string, last: string, target: number): string | null {
  const code = char.codePointAt(0)!;
  return code >= first.codePointAt(0)! && code <= last.codePointAt(0)!
    ? String.fromCodePoint(target + code - first.codePointAt(0)!)
    : null;
}

function boldChar(char: string): string {
  return (
    shifted(char, "A", "Z", 0x1d400) ??
    shifted(char, "a", "z", 0x1d41a) ??
    shifted(char, "0", "9", 0x1d7ce) ??
    (char === "΢" ? null : shifted(char, "Α", "Ω", 0x1d6a8)) ??
    shifted(char, "α", "ω", 0x1d6c2) ??
    char
  );
}

const MATHBB: Readonly<Record<string, string>> = { C: "ℂ", H: "ℍ", N: "ℕ", P: "ℙ", Q: "ℚ", R: "ℝ", Z: "ℤ" };
function mathbbChar(char: string): string {
  const shown =
    own(MATHBB, char) ?? shifted(char, "A", "Z", 0x1d538) ?? shifted(char, "a", "z", 0x1d552) ?? shifted(char, "0", "9", 0x1d7d8);
  if (shown === null) throw new Unsupported();
  return shown;
}

const MATHCAL: Readonly<Record<string, string>> = {
  B: "ℬ", E: "ℰ", F: "ℱ", H: "ℋ", I: "ℐ", L: "ℒ", M: "ℳ", R: "ℛ", e: "ℯ", g: "ℊ", o: "ℴ",
};
function mathcalChar(char: string): string {
  const shown = own(MATHCAL, char) ?? shifted(char, "A", "Z", 0x1d49c) ?? shifted(char, "a", "z", 0x1d4b6);
  if (shown === null) throw new Unsupported();
  return shown;
}

function tokenize(latex: string): Token[] {
  const chars = Array.from(latex);
  const kinds: Readonly<Record<string, TokenKind>> = { "{": "lbrace", "}": "rbrace", "^": "sup", "_": "sub", "&": "amp" };
  const tokens: Token[] = [];
  let index = 0;
  while (index < chars.length) {
    const char = chars[index];
    if (char === "\\") {
      const following = chars[index + 1];
      if (following === undefined) throw new Unsupported();
      if (/^[A-Za-z]$/.test(following)) {
        let end = index + 1;
        while (end < chars.length && /^[A-Za-z]$/.test(chars[end])) end += 1;
        tokens.push({ kind: "cmd", value: chars.slice(index + 1, end).join("") });
        index = end;
        continue;
      }
      tokens.push(following === "\\" ? { kind: "newrow", value: "" } : { kind: "esc", value: following });
      index += 2;
      continue;
    }
    if (Object.prototype.hasOwnProperty.call(kinds, char)) tokens.push({ kind: kinds[char], value: "" });
    else if (isSpace(char)) tokens.push({ kind: "space", value: " " });
    else tokens.push({ kind: "char", value: char });
    index += 1;
  }
  return tokens;
}

/** The nearest class before or after `index` that is no space. */
function neighbour(classes: readonly AtomClass[], index: number, step: 1 | -1): AtomClass | null {
  for (let at = index + step; at >= 0 && at < classes.length; at += step) {
    if (classes[at] !== "space") return classes[at];
  }
  return null;
}

const among = (cls: AtomClass | null, names: string): boolean => names.split(" ").includes(cls ?? "none");

function gap(previous: AtomClass, cls: AtomClass, context: Context): string {
  const opGap =
    (cls === "op" && among(previous, "ord close op frac root")) || (previous === "op" && among(cls, "ord op frac root"));
  if (context === "script") return opGap ? " " : "";
  if (cls === "rel" || previous === "rel") return " ";
  if (cls === "bin" || previous === "bin") return context === "display" ? " " : "";
  if (previous === "punct" || opGap) return " ";
  if (cls === "frac" && among(previous, "ord close root")) return " ";
  if (previous === "root" && among(cls, "ord root")) return " ";
  return "";
}

/** The atoms as text with TeX's spacing classes. */
function join(atoms: readonly Atom[], context: Context): Rendered {
  const classes = atoms.map((item) => item.cls);
  const texts = atoms.map((item) => item.text);
  for (let index = 0; index < classes.length; index += 1) {
    if (
      classes[index] === "bin" &&
      (among(neighbour(classes, index, -1), "none bin rel open punct op") ||
        among(neighbour(classes, index, 1), "none rel close punct"))
    ) {
      classes[index] = "ord";
    }
  }
  for (let index = 0; index < classes.length; index += 1) {
    // a/b followed by a factor reads as a/(b·factor): bracket the fraction.
    if (classes[index] === "frac" && among(neighbour(classes, index, 1), "ord open frac root op")) {
      texts[index] = `(${texts[index]})`;
      classes[index] = "ord";
    }
  }
  let text = "";
  let previous: AtomClass | null = null;
  let depth = 0;
  let compound = false;
  atoms.forEach((item, index) => {
    const cls = classes[index];
    if (cls === "space") {
      text += " ";
      if (depth === 0) compound = true;
      return;
    }
    if (previous !== null) text += gap(previous, cls, context);
    text += texts[index];
    if (cls === "open") depth += 1;
    else if (cls === "close") depth = Math.max(0, depth - 1);
    else if (depth === 0 && (among(cls, "bin rel punct op frac") || item.compound)) compound = true;
    previous = cls;
  });
  const single = classes.filter((cls) => cls !== "space").length === 1;
  const bare =
    !compound && (singleGrapheme(text) || NUMBER.test(text) || (single && atoms.some((item) => item.delimited)));
  return { text, compound, bare };
}

class Parser {
  private at = 0;

  constructor(private readonly tokens: readonly Token[]) {}

  formula(): string {
    const atoms = this.sequence(null, "display");
    if (this.peek()) throw new Unsupported();
    return join(atoms, "display").text;
  }

  private peek(): Token | undefined {
    return this.tokens[this.at];
  }

  private next(): Token {
    const token = this.peek();
    if (!token) throw new Unsupported();
    this.at += 1;
    return token;
  }

  private nextIs(kind: TokenKind, value: string): boolean {
    const token = this.peek();
    return token?.kind === kind && token.value === value;
  }

  private skipSpaces(): void {
    while (this.peek()?.kind === "space") this.at += 1;
  }

  private expect(kind: TokenKind): void {
    if (this.next().kind !== kind) throw new Unsupported();
  }

  private atStop(stop: "}" | "]" | "right" | null): boolean {
    const token = this.peek();
    if (!token) return true;
    if (token.kind === "rbrace") return stop === "}";
    if (token.kind === "char" && token.value === "]") return stop === "]";
    if (token.kind === "cmd" && (token.value === "right" || token.value === "end")) return token.value === stop;
    return false;
  }

  private sequence(stop: "}" | "]" | "right" | null, context: Context): Atom[] {
    const atoms: Atom[] = [];
    for (;;) {
      this.skipSpaces();
      if (this.atStop(stop)) return atoms;
      const scripted = this.scripted(context);
      if (scripted) atoms.push(scripted);
    }
  }

  private scripted(context: Context): Atom | null {
    const base = this.atom(context);
    let sub: string | null = null;
    let sup: string | null = null;
    for (;;) {
      this.skipSpaces();
      const kind = this.peek()?.kind;
      if (kind === "sup" && sup === null) {
        this.at += 1;
        sup = this.argument("script").text;
      } else if (kind === "sub" && sub === null) {
        this.at += 1;
        sub = this.argument("script").text;
      } else break;
    }
    if (sub === null && sup === null) return base;
    const host = base ?? atom("");
    const cls = among(host.cls, "bin rel space") ? "ord" : host.cls;
    const text =
      host.text +
      (sub === null ? "" : this.script(sub, SUBSCRIPTS, false)) +
      (sup === null ? "" : this.script(sup, SUPERSCRIPTS, true));
    return atom(text, cls, host.compound, host.delimited);
  }

  /** The script as raised or lowered characters, or -- a line of words shows
   * no markup -- as it reads after its base (T地球). */
  private script(text: string, table: Readonly<Record<string, string>>, raised: boolean): string {
    if (!text) throw new Unsupported();
    const chars = Array.from(text);
    if (raised) {
      if (chars.every((char) => INLINE_SUPERSCRIPTS.has(char))) return text;
      if (text === "∘") return "°";
    }
    const mapped = chars.map((char) => own(table, char));
    return mapped.every((char) => char !== undefined) ? mapped.join("") : text;
  }

  /** A command's argument: a {group} or the next single atom. */
  private argument(context: Context): Rendered {
    this.skipSpaces();
    const token = this.peek();
    if (!token) throw new Unsupported();
    if (token.kind === "lbrace") {
      this.at += 1;
      const atoms = this.sequence("}", context);
      this.expect("rbrace");
      return join(atoms, context);
    }
    if (["sup", "sub", "rbrace", "amp", "newrow"].includes(token.kind)) throw new Unsupported();
    const single = this.atom(context);
    return join(single ? [single] : [], context);
  }

  private atom(context: Context): Atom | null {
    this.skipSpaces();
    const { kind, value } = this.next();
    if (kind === "lbrace") {
      const atoms = this.sequence("}", context);
      this.expect("rbrace");
      const rendered = join(atoms, context);
      return atom(rendered.text, "ord", rendered.compound, atoms.length === 1 && atoms[0].delimited);
    }
    if (kind === "char") return this.char(value);
    if (kind === "esc") return this.escape(value);
    if (kind === "cmd") return this.command(value, context);
    throw new Unsupported();
  }

  private char(char: string): Atom {
    if (isWide(char) || !isPrintable(char) || char === "#" || char === "%") throw new Unsupported();
    if (char === "~") return atom(" ", "space");
    const cls: AtomClass = REL_CHARS.has(char)
      ? "rel"
      : BIN_CHARS.has(char)
        ? "bin"
        : OPEN_CHARS.has(char)
          ? "open"
          : CLOSE_CHARS.has(char)
            ? "close"
            : PUNCT_CHARS.has(char)
              ? "punct"
              : ((own(CHAR_CLASSES, char) as AtomClass | undefined) ?? "ord");
    return atom(own(CHAR_TEXT, char) ?? char, cls);
  }

  private escape(char: string): Atom | null {
    if (", ; : >".split(" ").includes(char) || char === " ") return atom(" ", "space");
    if (char === "!") return null;
    if (char === "{") return atom("{", "open");
    if (char === "}") return atom("}", "close");
    if (char === "|") return atom("‖");
    if ("$ % & # _".split(" ").includes(char)) return atom(char);
    throw new Unsupported();
  }

  private command(name: string, context: Context): Atom | null {
    if (IGNORED_COMMANDS.has(name)) return null;
    if (SPACE_COMMANDS.has(name)) return atom(" ", "space");
    if (name === "hspace") {
      this.rawGroup();
      return atom(" ", "space");
    }
    const symbol = own(SYMBOLS, name);
    if (symbol !== undefined) return atom(symbol, (own(SYMBOL_CLASSES, name) as AtomClass | undefined) ?? "ord");
    const nary = own(NARY, name);
    if (nary !== undefined) return atom(nary, "op");
    const limit = own(LIMIT_FUNCTIONS, name);
    if (limit !== undefined) return atom(limit, "op");
    if (name === "bmod" || name === "mod") return atom("mod", "bin");
    if (name === "pmod") return atom(` (mod ${this.argument("tight").text})`);
    if (FUNCTIONS.has(name)) return atom(name, "op");
    if (name === "operatorname") {
      this.skipSpaces();
      if (this.nextIs("char", "*")) this.at += 1;
      return atom(this.argument("script").text, "op");
    }
    if (["frac", "dfrac", "tfrac", "cfrac"].includes(name)) return this.fraction(context);
    if (name === "sqrt") return this.root();
    const accent = own(ACCENTS, name);
    if (accent !== undefined) {
      const body = Array.from(this.argument(context).text);
      if (body.length !== 1 || isCombining(body[0]) || isSpace(body[0])) throw new Unsupported();
      return atom(body[0] + accent);
    }
    const line = own(LINE_ACCENTS, name);
    if (line !== undefined) {
      const body = Array.from(this.argument(context).text);
      if (body.length === 0 || body.some(isCombining)) throw new Unsupported();
      return atom(body.map((char) => (isSpace(char) ? char : char + line)).join(""));
    }
    if (name === "not") {
      const negated = this.atom(context);
      if (!negated || !singleGrapheme(negated.text)) throw new Unsupported();
      return atom(`${negated.text}̸`, "rel");
    }
    if (name === "left") return this.delimited(context);
    if (name === "middle") return atom(this.delimiter()[0]);
    if (BIG_COMMANDS.has(name)) {
      const [text, cls] = this.delimiter();
      return text ? atom(text, cls) : null;
    }
    if (Object.prototype.hasOwnProperty.call(KET_COMMANDS, name)) {
      const [opening, closing] = KET_COMMANDS[name];
      return atom(`${opening}${this.argument(context).text}${closing}`, "ord", false, true);
    }
    if (name === "mathbb") return atom(this.letters().map(mathbbChar).join(""));
    if (name === "mathcal" || name === "mathscr") return atom(this.letters().map(mathcalChar).join(""));
    if (BOLD_STYLE_COMMANDS.has(name)) {
      const rendered = this.argument(context);
      return atom(Array.from(rendered.text).map(boldChar).join(""), "ord", rendered.compound);
    }
    if (PLAIN_STYLE_COMMANDS.has(name)) {
      const rendered = this.argument(context);
      return atom(rendered.text, "ord", rendered.compound);
    }
    if (TEXT_COMMANDS.has(name)) {
      const words = this.textGroup();
      const text = name === "textbf" ? Array.from(words).map(boldChar).join("") : words;
      return atom(text, "ord", text.trim().includes(" "));
    }
    throw new Unsupported();
  }

  private fraction(context: Context): Atom {
    const inner: Context = context === "script" ? "script" : "tight";
    const parts = [this.argument(inner), this.argument(inner)];
    if (parts.some((part) => !part.text)) throw new Unsupported();
    const vulgar = own(VULGAR_FRACTIONS, `${parts[0].text}/${parts[1].text}`);
    if (vulgar !== undefined) return atom(vulgar);
    return atom(parts.map((part) => (part.compound ? `(${part.text})` : part.text)).join("/"), "frac");
  }

  private root(): Atom {
    this.skipSpaces();
    let sign = "√";
    if (this.nextIs("char", "[")) {
      this.at += 1;
      const degree = join(this.sequence("]", "script"), "script").text;
      const closing = this.next();
      if (closing.kind !== "char" || closing.value !== "]") throw new Unsupported();
      const raised = Array.from(degree).map((char) => own(SUPERSCRIPTS, char));
      if (degree === "3") sign = "∛";
      else if (degree === "4") sign = "∜";
      else if (degree && raised.every((char) => char !== undefined)) sign = `${raised.join("")}√`;
      else throw new Unsupported();
    }
    const radicand = this.argument("tight");
    if (!radicand.text) throw new Unsupported();
    return radicand.bare ? atom(sign + radicand.text, "root") : atom(`${sign}(${radicand.text})`);
  }

  private delimiter(): readonly [string, AtomClass] {
    this.skipSpaces();
    const { kind, value } = this.next();
    if (kind === "char" && value === ".") return ["", "ord"];
    const table = kind === "char" ? DELIMITERS : kind === "esc" ? DELIMITER_ESCAPES : kind === "cmd" ? DELIMITER_COMMANDS : null;
    const text = table ? own(table, value) : undefined;
    if (text === undefined) throw new Unsupported();
    const barred = kind === "cmd" ? BARRED_DELIMITER_CLASSES[value] : undefined;
    return [text, barred ?? DELIMITER_CLASSES[text] ?? "ord"];
  }

  private delimited(context: Context): Atom {
    const opening = this.delimiter()[0];
    const inner = join(this.sequence("right", context), context).text;
    const right = this.next();
    if (right.kind !== "cmd" || right.value !== "right") throw new Unsupported();
    const closing = this.delimiter()[0];
    return atom(`${opening}${inner}${closing}`, "ord", false, opening !== "" && closing !== "");
  }

  private letters(): string[] {
    this.skipSpaces();
    const token = this.peek();
    if (token?.kind === "char") {
      this.at += 1;
      return [token.value];
    }
    return this.rawGroup().filter((char) => !isSpace(char));
  }

  private rawGroup(): string[] {
    this.skipSpaces();
    this.expect("lbrace");
    const parts: string[] = [];
    for (;;) {
      const { kind, value } = this.next();
      if (kind === "rbrace") return parts;
      if (kind !== "char" && kind !== "space") throw new Unsupported();
      parts.push(value);
    }
  }

  /** `\text{…}`: the words as written, spaces kept, braces nesting. */
  private textGroup(): string {
    this.skipSpaces();
    this.expect("lbrace");
    let text = "";
    let depth = 0;
    for (;;) {
      const { kind, value } = this.next();
      if (kind === "rbrace") {
        if (depth === 0) return text;
        depth -= 1;
      } else if (kind === "lbrace") depth += 1;
      else if (kind === "char" || kind === "space") {
        if (value === "$" || !isPrintable(value)) throw new Unsupported();
        text += value;
      } else if (kind === "esc" && (value === " " || value === "," || value === ";" || value === ":")) text += " ";
      else if (kind === "esc" && "$ % & # _ { }".split(" ").includes(value)) text += value;
      else if (kind === "cmd" && own(SYMBOLS, value) !== undefined) text += own(SYMBOLS, value);
      else if (kind === "cmd" && SPACE_COMMANDS.has(value)) text += " ";
      else throw new Unsupported();
    }
  }
}

/** The words a line of text shows for a formula, or null when it has none. */
export function latexLinearText(latex: unknown): string | null {
  if (typeof latex !== "string" || !latex.trim()) return null;
  try {
    return new Parser(tokenize(latex)).formula().normalize("NFC").replace(/ {2,}/g, " ").trim() || null;
  } catch {
    return null;
  }
}
