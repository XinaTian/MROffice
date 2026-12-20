/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { nativeLayoutIdFromType, nativeLayoutModelLayoutId } from "./presentation-layouts";
import {
  PRESENTATION_OFFICE_MAPPED_COLORS,
  presentationOfficeFooterFrames,
  presentationOfficeFrameTextColor,
  presentationOfficeLayoutFrames,
  presentationOfficeThemeVariant,
  type PresentationOfficeColorMap,
} from "./presentation-office-themes";
import { officeTransformedHex } from "./office-color-transform";
import { sameOfficeTextPaint } from "./office-text-paint";
import { officeThemeFontGalleryEntry } from "./office-theme-fonts";
import {
  OFFICE_FONT_SCHEMES,
  OFFICE_THEMES,
  type OfficeFontScheme,
  type OfficeThemeFontCollection,
} from "./office-theme-catalog";
import { officeFaceIsEastAsian } from "./office-fonts/office-east-asian-faces";
import { isThemeDesignVariantId, type DeckTheme } from "./presentation-theme";

type Rec = Record<string, unknown>;

const record = (value: unknown): Rec | undefined =>
  value && typeof value === "object" && !Array.isArray(value) ? (value as Rec) : undefined;
const hex = (value: unknown): string | undefined =>
  typeof value === "string" && /^#[0-9a-f]{6}$/i.test(value) ? value.toLowerCase() : undefined;

const SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
const TITLE_KINDS = new Set(["title", "ctrTitle"]);

export interface NativeThemeFollow {
  colors: Map<string, string>;
  /** Each colour-scheme slot's old and new value, for a block that names its slots. */
  slots: Map<string, { from: string; to: string }>;
  titleColor?: string;
  bodyColor?: string;
  /** The date, footer and slide number colours of the new theme's layout of the slide's kind (`dt` / `ftr` / `sldNum`). */
  footerColors?: Readonly<Record<string, string>>;
  /** The new theme's heading and body fonts, for a face that follows the theme. */
  fonts: { heading: string; body: string } | null;
  /**
   * The new theme's heading and body font collections -- their East Asian and complex-script faces and the faces they
   * list by script -- for a script face the theme gives a run (`scriptFaceRoles`, PPTX reading row 1346). Absent where
   * the save keeps the file's (an MRAI catalog theme writes its Latin faces alone).
   */
  scriptFonts?: { heading: OfficeThemeFontCollection; body: OfficeThemeFontCollection };
  /**
   * The WordArt the slide's layout gave each placeholder's words under the old
   * master (`layoutStyle.levelOne.textPaint`), by shape: gone with that master.
   */
  layoutPaints?: ReadonlyMap<string, unknown>;
  /** The picked theme, whose layouts state their own title and body colours. */
  themeId?: string;
  variantId?: string;
  /**
   * The new master's colour map: the slot a word bound to Text 1 /
   * Background 1 / Text 2 / Background 2 takes (the deck's layouts, and any
   * map of their own, stay as they are under an Office theme).
   */
  colorMap?: PresentationOfficeColorMap;
  /**
   * The theme picked before this one, whose colours the page's words were
   * repainted in: its title and body colours on the slide, and its colour
   * map. Absent when the deck is still under its file's own theme, which the
   * blocks' readings name.
   */
  was?: NativeThemeFollow;
}

const MAPPED = new Set<string>(PRESENTATION_OFFICE_MAPPED_COLORS);

/** What a theme states of its colours and fonts: its own, or its file's. */
function statedBy(theme: DeckTheme | undefined): { slots?: Rec; major?: string; minor?: string } {
  const value = theme as unknown as Rec | undefined;
  const source = record(record(value?.identity)?.source);
  const scheme = record(value?.fontScheme);
  // A Fonts-gallery pick (`fontSchemeId`) states the faces next, ahead of the file's.
  const picked = officeThemeFontGalleryEntry(value?.fontSchemeId);
  const text = (item: unknown) => (typeof item === "string" && item ? item : undefined);
  return {
    slots: record(value?.colorSlots) ?? record(source?.colorSlots),
    major: text(scheme?.majorLatin) ?? text(picked?.headingLatin) ?? text(source?.majorLatinFont),
    minor: text(scheme?.minorLatin) ?? text(picked?.bodyLatin) ?? text(source?.minorLatinFont),
  };
}

/** Old value -> new value of the given slots. Two slots of one value that part ways say nothing about which a colour was. */
function colorMoves(moves: readonly { from: string; to: string }[]): Map<string, string> {
  const moved = new Map<string, Set<string>>();
  for (const { from, to } of moves) moved.set(from, (moved.get(from) ?? new Set()).add(to));
  return new Map([...moved].filter(([, to]) => to.size === 1).map(([from, to]) => [from, [...to][0]!]));
}

/** One colour-scheme name a block's words may take their colour from, as the new theme draws it. */
interface ColorBinding {
  /** The value its slot had, which the page holds. */
  from: string;
  /** The value it takes now; undefined when the new theme states no such slot. */
  to?: string;
  /** Where it stands: the master's text style is what the theme replaces; `own` is a name the words state, `level` their body's list style's. */
  owner: string;
  /** Whether the name is the Hyperlink / Followed Hyperlink colour. */
  link: boolean;
}









function blockColorBindings(source: Rec, follow: NativeThemeFollow): ColorBinding[] | null {
  const tokens = source.nativeTextThemeTokens;
  if (!Array.isArray(tokens) || !follow.colorMap) return null;
  const map = follow.colorMap;
  return tokens.flatMap((entry) => {
    if (!Array.isArray(entry)) return [];
    const [name, slot, owner, rawMods] = entry as unknown[];
    if (typeof name !== "string" || typeof slot !== "string" || typeof owner !== "string") return [];
    const mods = Array.isArray(rawMods)
      ? rawMods.flatMap((mod) =>
          Array.isArray(mod) && typeof mod[0] === "string" && typeof mod[1] === "number"
            ? [[mod[0], mod[1]] as const]
            : [],
        )
      : [];
    const drawn = (value: string | undefined) =>
      value && mods.length ? (officeTransformedHex(value, mods) ?? undefined) : value;
    // The slot the name took under the theme picked before, else the file's.
    const before = follow.was?.colorMap && MAPPED.has(name) ? follow.was.colorMap[name as keyof PresentationOfficeColorMap] : slot;
    const from = drawn(follow.slots.get(before)?.from);
    if (!from) return [];
    const now = MAPPED.has(name) ? map[name as keyof PresentationOfficeColorMap] : name;
    return [{ from: from.toLowerCase(), to: drawn(follow.slots.get(now)?.to)?.toLowerCase(), owner, link: name === "hlink" || name === "folHlink" }];
  });
}

/**
 * The colour moves for one block read before row 517: the slots its reading says its
 * words may take their colour from (`source.nativeTextThemeSlots`, row 459), or every
 * slot's for a block that does not say.
 */
function blockColorMoves(source: Rec, follow: NativeThemeFollow): Map<string, string> {
  const named = source.nativeTextThemeSlots;
  if (!Array.isArray(named)) return follow.colors;
  return colorMoves(named.flatMap((slot) => {
    const move = typeof slot === "string" ? follow.slots.get(slot) : undefined;
    return move ? [move] : [];
  }));
}

/** The colour map a catalog theme's own master states: the default one. */
const CATALOG_COLOR_MAP: PresentationOfficeColorMap = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };

/** The map a file's dark masters keep under a theme of its own (`theme.colorMap`, readings row 826). */
function nativeColorMap(theme: DeckTheme | undefined): PresentationOfficeColorMap | undefined {
  const value = theme as unknown as Rec | undefined;
  const map = record(value?.colorMap);
  const slots = ["dk1", "lt1", "dk2", "lt2"];
  return record(value?.identity)?.selectionKind === "native" && map && ["bg1", "tx1", "bg2", "tx2"].every((name) => slots.includes(String(map[name])))
    ? (map as unknown as PresentationOfficeColorMap)
    : undefined;
}

/** Whether a theme is a computed look of its file's own (Design > Variants: Soft, Deep, Contrast). */
function nativeDesignVariant(theme: DeckTheme | undefined): boolean {
  const identity = record((theme as unknown as Rec | undefined)?.identity);
  return identity?.selectionKind === "native" && identity.variantId !== "base" && isThemeDesignVariantId(identity.variantId);
}

/**
 * The scheme an MRAI catalog theme, or a computed look of the file's own,
 * writes (`_pptx_theme_patches_primary`): Light 1 its ground, Dark 1 its title
 * colour, Dark 2 its body colour, the accents its six; the file's other slots
 * (Light 2, the hyperlinks) kept. Any other theme: what it states.
 */
function schemeOf(theme: DeckTheme | undefined): Rec | undefined {
  const value = theme as unknown as Rec | undefined;
  const stated = statedBy(theme).slots;
  if (record(value?.identity)?.selectionKind !== "catalog" && !nativeDesignVariant(theme)) return stated;
  const slots: Rec = { ...(stated ?? {}) };
  const set = (slot: string, color: unknown) => {
    const value_ = hex(color);
    if (value_) slots[slot] = value_;
  };
  const map = nativeColorMap(theme);
  if (map) {
    // A dark deck's own map: its ground in the slot it was read from, its
    // titles in Text 1's, and its body on the masters alone.
    const read = record(record(record(value?.identity)?.source)?.baseTheme)?.background;
    set(hex(read) && hex(stated?.[map.bg2]) === hex(read) && hex(stated?.[map.bg1]) !== hex(read) ? map.bg2 : map.bg1, value?.background);
    set(map.tx1, value?.titleColor);
  } else {
    // A computed look of the file's own theme leaves a title or body colour
    // it did not move where the file has it: the deck's body colour may be
    // its master's own (Text 1's black) beside a Dark 2 of another value,
    // and the save writes Dark 2 only for a body colour the look changed
    // (`_pptx_theme_patches_primary`: an untouched field keeps the package's
    // slot). Stated here regardless, Soft -- the ground alone -- drew every
    // word bound to Dark 2 in the body colour, #595959 words black, where the
    
    const base = nativeDesignVariant(theme) ? record(record(record(value?.identity)?.source)?.baseTheme) : undefined;
    const moved = (field: string) => !base || !hex(base[field]) || hex(value?.[field]) !== hex(base[field]);
    set("lt1", value?.background);
    if (moved("titleColor")) set("dk1", value?.titleColor);
    if (moved("bodyTextColor")) set("dk2", value?.bodyTextColor);
  }
  (Array.isArray(value?.accentColors) ? value.accentColors : []).slice(0, 6).forEach((color, index) => set(`accent${index + 1}`, color));
  return slots;
}











function catalogThemeFollow(previous: DeckTheme | undefined, next: DeckTheme | undefined): NativeThemeFollow | null {
  const before = schemeOf(previous), after = schemeOf(next);
  if (!before || !after) return nativeThemeFontFollow(previous, next);
  const slots = new Map<string, { from: string; to: string }>();
  for (const slot of SLOTS) {
    const from = hex(before[slot]), to = hex(after[slot]);
    if (from && to) slots.set(slot, { from, to });
  }
  const fontFollow = nativeThemeFontFollow(previous, next);
  const fonts = fontFollow?.fonts ?? null;
  // A Fonts pick's whole scheme, its script faces with it (`nativeThemeFontFollow`).
  const scriptFonts = fontFollow?.scriptFonts ? { scriptFonts: fontFollow.scriptFonts } : {};
  if ([...slots.values()].every(({ from, to }) => from === to)) return fonts ? { colors: new Map(), slots: new Map(), fonts, ...scriptFonts } : null;
  // The theme's master states its title and body colours itself, whatever name
  // the file's master gave them: a master whose title is Background 1 drew
  // Aperture's titles in its near-black ground, on that ground, and the save
  
  // themes takes them on its first master only; the save settles the rest.
  const source = record(record((next as unknown as Rec).identity)?.source);
  const stated = source && (source.themeCount ?? 1) === 1
    ? { titleColor: hex((next as unknown as Rec).titleColor), bodyColor: hex((next as unknown as Rec).bodyTextColor) }
    : {};
  return { colors: colorMoves([...slots.values()]), slots, ...stated, fonts, ...scriptFonts, colorMap: nativeColorMap(next) ?? CATALOG_COLOR_MAP };
}

/**
 * What a theme picked over the file's own (``previous``) gives the words it
 * repainted; undefined for the theme the deck was read with.
 */
function pickedThemeColors(previous: DeckTheme | undefined): NativeThemeFollow | undefined {
  const value = previous as unknown as Rec | undefined;
  const identity = record(value?.identity);
  const read = record(record(identity?.source)?.colorSlots);
  const current = schemeOf(previous);
  if (!read || !current || SLOTS.every((slot) => hex(read[slot]) === hex(current[slot]))) return undefined;
  const office = identity?.selectionKind === "office" && typeof identity.themeId === "string" && typeof identity.variantId === "string"
    ? { themeId: identity.themeId, variantId: identity.variantId }
    : null;
  const ours = identity?.selectionKind === "catalog" || nativeDesignVariant(previous);
  if (!office && (!ours || (record(identity?.source)?.themeCount ?? 1) !== 1)) return undefined;
  return {
    colors: new Map(), slots: new Map(), fonts: null,
    titleColor: hex(value?.titleColor), bodyColor: hex(value?.bodyTextColor), ...(office ?? {}),
    colorMap: office
      ? presentationOfficeThemeVariant(office.themeId, office.variantId)?.colorMap
      : nativeColorMap(previous) ?? CATALOG_COLOR_MAP,
  };
}

/**
 * An Office theme's heading and body font collections (row 1346): the Fonts pick the theme names, else the font
 * scheme PowerPoint writes with the picked theme and variant (`presentationOfficeThemeVariant(...).scriptFonts`: the
 * Office theme's body is Aptos there, Aptos Narrow in Excel's; Badge's and Crop's list their scripts; a variant of
 * Gallery, Savon or Wood Type has its own), else the theme's scheme in the shared catalog, else the one scheme of
 * Office's whose Latin faces are ``heading`` and ``body`` -- the scheme the save writes. Undefined where none fits.
 */
function officeScriptFonts(next: DeckTheme | undefined, heading: string | undefined, body: string | undefined): NativeThemeFollow["scriptFonts"] {
  if (!heading || !body) return undefined;
  const value = next as unknown as Rec | undefined;
  const identity = record(value?.identity);
  const fits = (scheme: OfficeFontScheme | undefined): scheme is OfficeFontScheme =>
    scheme !== undefined && scheme.major.latin === heading && scheme.minor.latin === body;
  const picked = typeof value?.fontSchemeId === "string" ? OFFICE_FONT_SCHEMES.find((scheme) => scheme.id === value.fontSchemeId) : undefined;
  if (fits(picked)) return { heading: picked.major, body: picked.minor };
  const written = presentationOfficeThemeVariant(identity?.themeId, identity?.variantId)?.scriptFonts;
  if (written && written.major.latin === heading && written.minor.latin === body) return { heading: written.major, body: written.minor };
  const named = typeof identity?.themeId === "string" ? OFFICE_THEMES.find((theme) => theme.id === identity.themeId)?.fonts : undefined;
  const own = named ? OFFICE_FONT_SCHEMES.find((scheme) => scheme.id === named) : undefined;
  if (fits(own)) return { heading: own.major, body: own.minor };
  const alike = OFFICE_FONT_SCHEMES.filter(fits);
  return alike.length === 1 ? { heading: alike[0].major, body: alike[0].minor } : undefined;
}

/** The scripts a run's language draws its East Asian or complex-script face for (the API's `_PPTX_LANGUAGE_FONT_SCRIPTS`). */
const LANGUAGE_FONT_SCRIPTS: Readonly<Record<string, string>> = {
  "zh-cn": "Hans", "zh-sg": "Hans", "zh-hans": "Hans", zh: "Hans",
  "zh-tw": "Hant", "zh-hk": "Hant", "zh-mo": "Hant", "zh-hant": "Hant",
  ja: "Jpan", "ja-jp": "Jpan", ko: "Hang", "ko-kr": "Hang",
  ar: "Arab", he: "Hebr", iw: "Hebr", fa: "Arab", ur: "Arab",
};

/**
 * The face a theme's font collection gives a run's ``slot`` that names none, as the reading resolves it: the
 * collection's own face for the slot -- for an East Asian slot naming a Latin face, the face it lists for the run's
 * language where it lists one (readings row 1290) -- else the face it lists for the language (`themeScriptFontFallback`).
 * Undefined where it gives none.
 */
function themeScriptFace(collection: OfficeThemeFontCollection, slot: "ea" | "cs", languages: readonly unknown[]): string | undefined {
  const scripts: Readonly<Record<string, string | undefined>> = { ...collection.scripts, ...(collection.bidi ?? {}) };
  const script = languages
    .map((language) => (typeof language === "string" ? language.trim().toLowerCase() : ""))
    .map((language) => LANGUAGE_FONT_SCRIPTS[language] ?? LANGUAGE_FONT_SCRIPTS[language.split("-", 1)[0]])
    .find((code) => code !== undefined && typeof scripts[code] === "string" && scripts[code] !== "");
  return themeScriptFaceOf(collection, slot, script);
}

/** As `themeScriptFace`, for the `a:font@script` ``script`` the reading names (a table cell's, row 1347). */
function themeScriptFaceOf(collection: OfficeThemeFontCollection, slot: "ea" | "cs", script: string | undefined): string | undefined {
  const scripts: Readonly<Record<string, string | undefined>> = { ...collection.scripts, ...(collection.bidi ?? {}) };
  const face = script ? scripts[script] : undefined;
  const listed = typeof face === "string" && face !== "" ? face : undefined;
  const own = (slot === "ea" ? collection.ea : collection.cs) ?? "";
  if (own) return slot === "ea" && listed && !officeFaceIsEastAsian(own) ? listed : own;
  return listed;
}

/**
 * A table cell's script faces the theme gives its runs (`scriptFaceRoles`, PPTX reading row 1347), each the new theme's
 * for the slot and the script the reading names (`scriptFaceScripts`: the cell keeps no run's language); null where
 * none moves. A slot whose face is gone has no role.
 */
function tableCellScriptFacesFollowed(cell: Rec, fonts: NativeThemeFollow["scriptFonts"]): Rec | null {
  const roles = record(cell.scriptFaceRoles), faces = record(cell.scriptFaces), scripts = record(cell.scriptFaceScripts);
  if (!fonts || !roles || !faces) return null;
  const next: Rec = { ...faces };
  let moved = false;
  for (const slot of ["ea", "cs"] as const) {
    const role = roles[slot];
    if ((role !== "heading" && role !== "body") || typeof faces[slot] !== "string" || faces[slot] === "") continue;
    const script = typeof scripts?.[slot] === "string" ? (scripts[slot] as string) : undefined;
    const face = themeScriptFaceOf(fonts[role], slot, script);
    if (face && face !== faces[slot]) {
      next[slot] = face;
      moved = true;
    }
  }
  return moved ? { ...cell, scriptFaces: next } : null;
}

/** ``block``'s table cells under the new theme: their script faces the theme gives (row 1347). */
function tableFollowingTheme<B>(block: B, follow: NativeThemeFollow): B {
  const value = record(block);
  if (!value || !Array.isArray(value.rows)) return block;
  const colours = tableCellColourMoves(record(value.source), follow);
  const runColoured = Boolean(follow.colorMap) && value.rows.some((row) =>
    Array.isArray(row) && row.some((cell) => Array.isArray(record(cell)?.nativeRunThemeColors)));
  if (!follow.scriptFonts && !colours && !runColoured) return block;
  let changed = false;
  const rows = value.rows.map((row, rowIndex) => {
    if (!Array.isArray(row)) return row;
    let rowChanged = false;
    const cells = row.map((cell, colIndex) => {
      const own = record(cell);
      const faced = own && follow.scriptFonts ? tableCellScriptFacesFollowed(own, follow.scriptFonts) : null;
      const move = colours?.get(`${rowIndex}:${colIndex}`);
      let next = move ? tableCellColourFollowed(faced ?? own, move) ?? faced : faced;
      // Readings row 1365: the colours its runs take from a scheme name, each as the new theme draws it.
      for (const runMove of runColoured ? cellRunColourMoves(next ?? own, follow) : []) {
        next = tableCellColourFollowed(next ?? own, runMove) ?? next;
      }
      if (!next) return cell;
      rowChanged = true;
      return next;
    });
    if (!rowChanged) return row;
    changed = true;
    return cells;
  });
  return changed ? ({ ...value, rows } as B) : block;
}









function tableCellColourMoves(source: Rec | null | undefined, follow: NativeThemeFollow): Map<string, { from: string; to: string }> | null {
  const receipt = record(source?.nativeTableThemeColorReceipt);
  if (!receipt || receipt.disposition !== "native" || !Array.isArray(receipt.cells) || !follow.colorMap) return null;
  const moves = new Map<string, { from: string; to: string }>();
  for (const entry of receipt.cells) {
    const cell = record(entry), colour = record(cell?.color);
    const move = cell ? schemeAtomMove(colour, hex(colour?.resolved), follow) : null;
    if (move) moves.set(`${cell!.row}:${cell!.col}`, move);
  }
  return moves.size ? moves : null;
}

/** A colour scheme name as the new theme draws it (`blockColorBindings`), from a cell colour atom; null when it does not move. */
function schemeAtomMove(atom: Rec | null | undefined, from: string | undefined, follow: NativeThemeFollow): { from: string; to: string } | null {
  const attributes = record(atom?.attributes);
  const name = attributes?.val;
  if (!atom || atom.kind !== "schemeClr" || typeof name !== "string" || !from) return null;
  const DEFAULT_SLOTS: Record<string, string> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
  const mods = (Array.isArray(atom.transforms) ? atom.transforms : []).flatMap((mod) => {
    if (Array.isArray(mod) && typeof mod[0] === "string" && typeof mod[1] === "number") return [[mod[0], mod[1]]];
    const named = record(mod);
    const kind = named?.kind ?? named?.name;
    const amount = Number(named?.value ?? named?.val ?? record(named?.attributes)?.val);
    return typeof kind === "string" && Number.isFinite(amount) ? [[kind, amount]] : [];
  });
  const [binding] = blockColorBindings({ nativeTextThemeTokens: [[name, DEFAULT_SLOTS[name] ?? name, "own", mods]] }, follow) ?? [];
  // Only a colour the page holds as that name drew it before.
  return binding?.to && binding.from === from && binding.to !== from ? { from, to: binding.to } : null;
}

/** The moves of a cell's run colours a scheme name gives (`nativeRunThemeColors`, readings row 1365). */
function cellRunColourMoves(cell: Rec | null | undefined, follow: NativeThemeFollow): { from: string; to: string }[] {
  const entries = Array.isArray(cell?.nativeRunThemeColors) ? cell.nativeRunThemeColors : [];
  return entries.flatMap((entry) => {
    const item = record(entry);
    const move = schemeAtomMove(record(item?.scheme), hex(item?.color), follow);
    return move ? [move] : [];
  });
}

/** ``cell`` with its words' colour moved (the cell's own and each run's that is the old one); null when none is. */
function tableCellColourFollowed(cell: Rec | null | undefined, move: { from: string; to: string }): Rec | null {
  if (!cell) return null;
  let out: Rec | null = null;
  if (hex(cell.color) === move.from) out = { ...cell, color: move.to };
  if (Array.isArray(cell.runs)) {
    let moved = false;
    const runs = cell.runs.map((run) => {
      const style = record(record(run)?.style);
      if (!style || hex(style.color) !== move.from) return run;
      moved = true;
      return { ...(run as Rec), style: { ...style, color: move.to } };
    });
    if (moved) out = { ...(out ?? cell), runs };
  }
  const mark = record(cell.nativeEndMark), markCell = record(mark?.cell);
  if (markCell && hex(markCell.color) === move.from) {
    out = { ...(out ?? cell), nativeEndMark: { ...mark, cell: { ...markCell, color: move.to } } };
  }
  return out;
}

/** ``style``'s script faces the theme gives it (`scriptFaceRoles`), each the new theme's; undefined where none moves. */
function scriptFacesFollowed(style: Rec, fonts: NativeThemeFollow["scriptFonts"]): Rec | undefined {
  const roles = record(style.scriptFaceRoles), faces = record(style.scriptFaces);
  if (!fonts || !roles || !faces) return undefined;
  const next: Rec = { ...faces };
  let moved = false;
  for (const slot of ["ea", "cs"] as const) {
    const role = roles[slot];
    if ((role !== "heading" && role !== "body") || typeof faces[slot] !== "string") continue;
    const face = themeScriptFace(fonts[role], slot, [style.proofingLanguage, style.alternateLanguage]);
    if (face && face !== faces[slot]) {
      next[slot] = face;
      moved = true;
    }
  }
  return moved ? next : undefined;
}

/** The moves from ``previous`` to an Office (or MRAI catalog) ``next``; null when either says too little. */
export function nativeThemeFollow(previous: DeckTheme | undefined, next: DeckTheme | undefined): NativeThemeFollow | null {
  const follow = themeFollow(previous, next);
  const was = follow && follow.slots.size > 0 ? pickedThemeColors(previous) : undefined;
  return follow && was ? { ...follow, was } : follow;
}

function themeFollow(previous: DeckTheme | undefined, next: DeckTheme | undefined): NativeThemeFollow | null {
  const kind = record((next as unknown as Rec | undefined)?.identity)?.selectionKind;
  if (kind === "catalog") return catalogThemeFollow(previous, next);
  // Design > Variants on the file's own theme, or back to it: the same scheme
  // is written, over the file's own masters and their colour map. The words
  // stayed as they were read, black on Contrast's dark ground, where the file
  
  if (kind === "native" && (nativeDesignVariant(previous) || nativeDesignVariant(next))) return catalogThemeFollow(previous, next);
  if (kind !== "office") return null;
  // The scheme the deck has now: a catalog theme picked before wrote its own.
  const before = { ...statedBy(previous), slots: schemeOf(previous) }, after = statedBy(next);
  if (!before.slots || !after.slots) return null;
  const slots = new Map<string, { from: string; to: string }>();
  for (const slot of SLOTS) {
    const from = hex(before.slots[slot]), to = hex(after.slots[slot]);
    if (from && to) slots.set(slot, { from, to });
  }
  const colors = colorMoves([...slots.values()]);
  const fonts = after.major && after.minor ? { heading: after.major, body: after.minor } : null;
  const scriptFonts = officeScriptFonts(next, after.major, after.minor);
  const identity = record((next as unknown as Rec).identity);
  const picked =
    typeof identity?.themeId === "string" && typeof identity.variantId === "string"
      ? { themeId: identity.themeId, variantId: identity.variantId }
      : null;
  // Design > Variants > Fonts or Effects on the same Office theme and variant:
  // no colour, colour map or master text style changes, so no word changes
  // colour -- PowerPoint repaints nothing, and the file's body text (the
  
  // a Fonts pick wrote 44546A on every run of slide 1's subtitle). Only the
  // fonts follow.
  const previousIdentity = record((previous as unknown as Rec | undefined)?.identity);
  const sameOfficeTheme =
    picked !== null &&
    previousIdentity?.selectionKind === "office" &&
    previousIdentity.themeId === picked.themeId &&
    previousIdentity.variantId === picked.variantId;
  if (sameOfficeTheme && [...slots.values()].every(({ from, to }) => from === to) && slots.size > 0) {
    // ... where the fonts changed at all: the file's own variant picked after an Effects pick moves no face. The deck
    
    // drawn as Calibri, Corbel in the file).
    const refaced = before.major !== after.major || before.minor !== after.minor ||
      (previous as unknown as Rec | undefined)?.fontFamily !== (next as unknown as Rec).fontFamily;
    return { colors: new Map(), slots: new Map(), fonts: refaced ? fonts : null, ...(refaced && scriptFonts ? { scriptFonts } : {}) };
  }
  const colorMap = picked ? presentationOfficeThemeVariant(picked.themeId, picked.variantId)?.colorMap : undefined;
  return {
    colors,
    slots,
    titleColor: hex((next as unknown as Rec).titleColor),
    bodyColor: hex((next as unknown as Rec).bodyTextColor),
    fonts,
    ...(scriptFonts ? { scriptFonts } : {}),
    ...(picked ?? {}),
    ...(colorMap ? { colorMap } : {}),
  };
}

/**
 * The Latin face a deck's own theme font writes as the theme's heading and body
 * font (`_PPTX_THEME_FONT_FACE_BY_EDITOR_KEY` in the API's patchback planner,
 * which writes it into the theme's a:majorFont / a:minorFont).
 */
export const THEME_FONT_FAMILY_LATIN_FACE: Readonly<Record<string, string>> = {
  system: "Arial",
  serif: "Georgia",
  mono: "Courier New",
  rounded: "Arial Rounded MT Bold",
};











export function nativeThemeFontFollow(previous: DeckTheme | undefined, next: DeckTheme | undefined): NativeThemeFollow | null {
  const nextValue = next as unknown as Rec | undefined;
  if (!nextValue) return null;
  if (record(nextValue.fontScheme)) {
    // A font scheme states the faces, ahead of the family key: the file's own
    // (every deck from a file carries its theme's), or Design > Variants >
    // Fonts > Customize Fonts' (`customizedThemeFontScheme`). The save writes
    // it as the theme's heading and body fonts, and the words that follow the
    // theme take the faces it states where they moved. Before, a scheme said
    // nothing here at all: a deck from a file given Times New Roman as its
    // body font kept every body word in Calibri on the page, Times New Roman
    
    const before = statedBy(previous), after = statedBy(next);
    if (!after.major || !after.minor || (before.major === after.major && before.minor === after.minor)) return null;
    return { colors: new Map(), slots: new Map(), fonts: { heading: after.major, body: after.minor } };
  }
  // A Fonts-gallery entry the theme names (a Fonts pick, or an MRAI preset's
  // own: Plum's Times New Roman-Arial) states the heading and body faces ahead
  
  
  const picked = officeThemeFontGalleryEntry(nextValue.fontSchemeId);
  if (picked) {
    const previousValue = previous as unknown as Rec | undefined;
    if (previousValue?.fontSchemeId === picked.id && !record(previousValue.fontScheme)) return null;
    // The save writes the entry's whole scheme (`office_font_scheme`), its East Asian and script faces with it: a
    // face the theme gives (`scriptFaceRoles`, rows 1346 and 1347) takes the entry's.
    const scheme = OFFICE_FONT_SCHEMES.find((entry) => entry.id === picked.id);
    return {
      colors: new Map(),
      slots: new Map(),
      fonts: { heading: picked.headingLatin, body: picked.bodyLatin },
      ...(scheme ? { scriptFonts: { heading: scheme.major, body: scheme.minor } } : {}),
    };
  }
  const key = typeof nextValue.fontFamily === "string" ? nextValue.fontFamily : undefined;
  const before = (previous as unknown as Rec | undefined)?.fontFamily;
  const face = key ? THEME_FONT_FAMILY_LATIN_FACE[key] : undefined;
  if (key === before) {
    // A Fonts pick (or a theme's own) taken off with the family left as it
    // was: the save writes no font, and the words are the file's again. The
    
    // Theme properties > Font back to System, Gill Sans MT on the page and
    // Calibri in the file).
    const previousValue = previous as unknown as Rec | undefined;
    const own = record(record(nextValue.identity)?.source);
    const taken = officeThemeFontGalleryEntry(previousValue?.fontSchemeId) ?? record(previousValue?.fontScheme);
    if (!taken || typeof own?.majorLatinFont !== "string" || typeof own.minorLatinFont !== "string") return null;
    return { colors: new Map(), slots: new Map(), fonts: { heading: own.majorLatinFont, body: own.minorLatinFont } };
  }
  if (!face) return null;
  return { colors: new Map(), slots: new Map(), fonts: { heading: face, body: face } };
}

/**
 * Slide Master > Fonts on a deck opened from a file: the words of that master's
 * slides that follow the theme's heading or body font (`themeFontRole`) are drawn
 * in the master's face at once, as PowerPoint repaints them and as the save writes
 * the family into the master's theme part (`_pptx_master_font_family_theme_patches`).
 * ``family`` null returns the master to the deck theme's font: a Fonts pick's faces,
 * the scheme the file states, else the theme family's face. Null when no face is
 * known.
 */
export function nativeMasterFontFollow(theme: DeckTheme | undefined, family: string | null | undefined): NativeThemeFollow | null {
  const follow = (heading: string, body: string): NativeThemeFollow => ({
    colors: new Map(),
    slots: new Map(),
    fonts: { heading, body },
  });
  if (family) {
    const face = THEME_FONT_FAMILY_LATIN_FACE[family];
    return face ? follow(face, face) : null;
  }
  const value = theme as unknown as Rec | undefined;
  const picked = officeThemeFontGalleryEntry(value?.fontSchemeId);
  if (picked) return follow(picked.headingLatin, picked.bodyLatin);
  const scheme = record(value?.fontScheme);
  if (scheme && typeof scheme.majorLatin === "string" && typeof scheme.minorLatin === "string") {
    return follow(scheme.majorLatin, scheme.minorLatin);
  }
  const face = typeof value?.fontFamily === "string" ? THEME_FONT_FAMILY_LATIN_FACE[value.fontFamily] : undefined;
  return face ? follow(face, face) : null;
}













export function nativeSlideFontsUnderMaster(
  follow: NativeThemeFollow,
  master: { theme?: unknown; themeFonts?: unknown } | null | undefined,
  next?: DeckTheme,
): NativeThemeFollow {
  if (!follow.fonts) return follow;
  const family = record(master?.theme)?.fontFamily;
  const face = typeof family === "string" ? THEME_FONT_FAMILY_LATIN_FACE[family] : undefined;
  if (!face && themeIsTheFilesOwn(next)) {
    // Back to the theme the file came with: nothing is written, and each master has its own theme's fonts again.
    const latin = (slot: "major" | "minor") => record(record(master?.themeFonts)?.[slot])?.latin;
    const heading = latin("major"), body = latin("minor");
    if (typeof heading === "string" && heading && typeof body === "string" && body) return { ...follow, fonts: { heading, body } };
  }
  if (!face || (follow.fonts.heading === face && follow.fonts.body === face)) return follow;
  return { ...follow, fonts: { heading: face, body: face } };
}







export function nativeSlideThemeFollow(follow: NativeThemeFollow, slide: unknown): NativeThemeFollow {
  if (follow.was) {
    const { was, ...rest } = follow;
    return { ...nativeSlideThemeFollow(rest, slide), was: nativeSlideThemeFollow(was, slide) };
  }
  const cascade = record(record(record(slide)?.source)?.layoutCascade);
  if (!cascade || !follow.themeId || !follow.variantId) return follow;
  const placeholders = Array.isArray(cascade.placeholders) ? cascade.placeholders : [];
  const layoutPaints = new Map<string, unknown>();
  for (const value of placeholders) {
    const paint = record(record(record(value)?.layoutStyle)?.levelOne)?.textPaint;
    const shapeId = record(value)?.shapeId;
    if (paint && typeof shapeId === "string") layoutPaints.set(shapeId, paint);
  }
  if (layoutPaints.size > 0) follow = { ...follow, layoutPaints };
  const layoutId = nativeLayoutIdFromType(cascade.layoutType)
    ?? nativeLayoutModelLayoutId({ layoutType: cascade.layoutType ?? null, placeholders } as never);
  const frames = presentationOfficeLayoutFrames(follow.themeId, follow.variantId, layoutId);
  const variant = presentationOfficeThemeVariant(follow.themeId, follow.variantId);
  if (!frames || !variant) return follow;
  const colorOf = (roles: readonly string[]) => {
    const frame = frames.find((item) => roles.includes(item.role));
    return frame ? presentationOfficeFrameTextColor(frame, variant) : null;
  };
  const titleColor = colorOf(["title"]) ?? follow.titleColor;
  const bodyColor = colorOf(["body", "content"]) ?? follow.bodyColor;
  // A date, footer and slide number take their own, not the body's: Facet's are grey and Accent 1 where its body
  
  const footerColors: Record<string, string> = {};
  for (const frame of presentationOfficeFooterFrames(follow.themeId, follow.variantId, layoutId) ?? []) {
    const color = frame.type ? presentationOfficeFrameTextColor(frame, variant) : null;
    if (frame.type && color) footerColors[frame.type] = color;
  }
  const footers = Object.keys(footerColors).length > 0;
  if (titleColor === follow.titleColor && bodyColor === follow.bodyColor && !footers) return follow;
  return { ...follow, titleColor, bodyColor, ...(footers ? { footerColors } : {}) };
}

/**
 * Whether ``theme`` is the one the deck was read with (`identity.origin` "package": Design > Variants back to the
 * file's own look), its colours and faces the source's: the save then writes no theme part.
 */
function themeIsTheFilesOwn(theme: DeckTheme | undefined): boolean {
  const identity = record((theme as unknown as Rec | undefined)?.identity);
  const source = record(identity?.source);
  if (identity?.origin !== "package" || !source) return false;
  const now = statedBy(theme), read = record(source.colorSlots);
  return now.major === source.majorLatinFont && now.minor === source.minorLatinFont &&
    (!read || !now.slots || SLOTS.every((slot) => hex(read[slot]) === hex(now.slots![slot])));
}












export function nativeSlideSchemeUnderMaster(
  follow: NativeThemeFollow,
  master: { colorSlots?: unknown } | null | undefined,
  previous: DeckTheme | undefined,
  next?: DeckTheme,
): NativeThemeFollow {
  const own = record(master?.colorSlots);
  if (!own || follow.slots.size === 0) return follow;
  if (themeIsTheFilesOwn(next)) {
    // Back to the theme the file came with: each master's slides take their own theme's scheme again.
    const back = new Map([...follow.slots].map(([slot, move]) => [slot, { from: move.from, to: hex(own[slot]) ?? move.to }]));
    if ([...back].every(([slot, move]) => move.to === follow.slots.get(slot)!.to)) return follow;
    return { ...follow, slots: back, colors: colorMoves([...back.values()]), titleColor: undefined, bodyColor: undefined };
  }
  const read = record(record(record((previous as unknown as Rec | undefined)?.identity)?.source)?.colorSlots);
  const current = schemeOf(previous);
  // The deck still holds the scheme it was read with: each master its own.
  const untouched = !!read && !!current && SLOTS.every((slot) => hex(read[slot]) === hex(current[slot]));
  if (!untouched) return follow;
  const slots = new Map<string, { from: string; to: string }>();
  let differs = false;
  for (const [slot, move] of follow.slots) {
    const from = hex(own[slot]) ?? move.from;
    if (from !== move.from) differs = true;
    slots.set(slot, { from, to: move.to });
  }
  if (!differs) return follow;
  return { ...follow, slots, colors: colorMoves([...slots.values()]) };
}

/** ``block``'s words under the new theme; the same block when nothing moves. */
export function nativeBlockFollowingTheme<B>(block: B, follow: NativeThemeFollow): B {
  const value = record(block);
  const source = record(value?.source);
  if (!value || !source || !(typeof source.shapeId === "string" || source.inheritedFrom === "layout")) return block;
  if (value.type === "table") return tableFollowingTheme(block, follow);
  if (value.type !== "text" && value.type !== "shape") return block;
  if (source.nativeSmartArtView || value.nativeGroupDisposition === "preserve-only") return block;
  const kind = value.placeholderType ?? source.placeholderType;
  const title = typeof kind === "string" && TITLE_KINDS.has(kind);
  const layoutColor = hex(record(source.layoutStyle)?.color);
  const bindings = blockColorBindings(source, follow);
  const colors = bindings ? null : blockColorMoves(source, follow);
  const themeColorOf = (theme: NativeThemeFollow) =>
    title ? theme.titleColor : (typeof kind === "string" ? theme.footerColors?.[kind] : undefined) ?? theme.bodyColor;
  const themeColor = themeColorOf(follow);
  const earlierColor = follow.was && kind ? themeColorOf(follow.was) : undefined;
  const moved = (color: string, statedHere = false, link = false, inheritsColor = false): string | undefined => {
    if (!bindings) {
      return kind && color === layoutColor ? themeColor ?? colors!.get(color) : colors!.get(color);
    }
    // The most specific name whose old value it is: the master's text style
    // becomes the theme's (its title or body colour on the slide's layout),
    // every other one keeps its name, now drawn by the new theme. A run that
    // states its own colour (its `inheritedKeys` leave `color` out) is bound
    // only by a name its own text body states: an RGB colour (`a:srgbClr
    // 000000`) equal to the master's Text 1 is not Text 1, and PowerPoint's
    
    // runs turned white under Berlin, the file kept them black). Nor is it
    // its body's list style's name (`level`, readings row 1359): a pasted
    // title's `a:prstClr black` runs under a list style that says Text 1
    
    
    // A scheme may give a hyperlink the colour of an accent: a link's words are
    
    // sld270: Accent 1 and Hyperlink both #009ddd, an address drawn in Berlin's
    // Accent 1 where the file drew its Hyperlink).
    const stating = bindings.filter((item) => item.from === color && (!statedHere || item.owner === "own"));
    // A run that leaves its colour to its level (`inheritedKeys` names it:
    // neither its `a:rPr` nor its paragraph's `a:defRPr` states one) takes it
    // from a name the levels state before one its words state -- another
    
    // save-002 sld331 shp3: runs on the master's level 3 drew Facet's Dark 1
    // black where the master's body style, Text 1 at 75% / 25%, drew
    // #404040). A page read before row 1359 names its body's list style
    // `own` too, and that one is the only name such a run has.
    const levels = inheritsColor ? stating.filter((item) => item.owner !== "own") : [];
    const named = levels.length > 0 ? levels : stating;
    const binding = named.find((item) => item.link === link) ?? named[0];
    if (!binding) {
      // The title or body colour the theme picked before gave the words the
      // master's text style names: Facet's green on a title, which its blue
      
      return earlierColor && color === earlierColor && !statedHere && bindings.some((item) => item.owner === "master")
        ? themeColor
        : undefined;
    }
    return binding.owner === "master" && kind ? themeColor ?? binding.to : binding.to;
  };
  const styled = (style: unknown, run = false): Rec | null => {
    const stated = record(style);
    if (!stated) return null;
    let out: Rec | null = null;
    const color = hex(stated.color);
    const inherited = stated.inheritedKeys;
    // A run whose size, weight, slant, face and colour are all its own reads
    
    // its own in bold italic 14 pt, turned white under a dark variant beside
    // words the same black that stayed).
    const statedHere =
      run &&
      (Array.isArray(inherited)
        ? !inherited.includes("color")
        : ["fontSize", "bold", "italic", "color", "fontFamily"].every((key) => stated[key] !== undefined));
    const inheritsColor = run && Array.isArray(inherited) && inherited.includes("color");
    const next = color
      ? moved(color, statedHere, run && ((typeof stated.href === "string" && stated.href !== "") || stated.keptLink !== undefined), inheritsColor)
      : undefined;
    if (color && next && next !== color) out = { ...stated, color: next };
    const role = stated.themeFontRole;
    const font =
      typeof stated.fontFamily === "string" && follow.fonts && (role === "heading" || role === "body")
        ? follow.fonts[role]
        : undefined;
    if (font && font !== stated.fontFamily) out = { ...(out ?? stated), fontFamily: font };
    // A script face the theme gives (row 1346): the new theme's for the slot and the run's language.
    const scripted = scriptFacesFollowed(stated, follow.scriptFonts);
    if (scripted) out = { ...(out ?? stated), scriptFaces: scripted };
    const paint = inheritingPaintMoved(stated.textPaint) ?? (color ? null : ownPaintMoved(stated.textPaint, statedHere));
    if (paint) out = { ...(out ?? stated), textPaint: paint };
    return out;
  };
  // WordArt drawn over the words' own theme colour (Text Effects / Outline
  // left the letters' colour alone: the run keeps its `a:schemeClr`, the
  // paint its drawn value): the new theme repaints it as it repaints the
  
  
  // the file followed the theme). A paint that states its fill (gradient,
  // pattern, Office's statement) is the paint's own.
  const ownPaintMoved = (value: unknown, statedHere: boolean): Rec | null => {
    const paint = record(value);
    // Only by a name the reading gives (row 517): a colour no name states
    // may be one the user picked.
    if (!bindings || !paint || paint.stated !== undefined || paint.fillGradient || paint.fillPattern || paint.fillOpacity !== undefined) return null;
    const from = hex(paint.fill);
    const to = from ? moved(from, statedHere) : undefined;
    return from && to && to !== from ? { ...paint, fill: to } : null;
  };
  // WordArt stated without a fill (Text Effects or Outline on words that
  // inherit their colour, `stated.inheritedFill` the colour they drew): the
  // run states no colour in the file, so the new theme repaints it as it
  // repaints the words' inherited colour.
  const inheritingPaintMoved = (value: unknown): Rec | null => {
    const paint = record(value);
    const said = record(paint?.stated);
    const from = said && said.fill === undefined ? hex(said.inheritedFill) : undefined;
    if (!paint || !said || !from || hex(paint.fill) !== from) return null;
    const to = moved(from);
    return to && to !== from ? { ...paint, fill: to, stated: { ...said, inheritedFill: to } } : null;
  };
  const inRuns = (runs: unknown): unknown[] | null => {
    if (!Array.isArray(runs)) return null;
    let changed = false;
    const items = runs.map((run) => {
      const style = styled(record(run)?.style, true);
      if (!style) return run;
      changed = true;
      return { ...(run as Rec), style };
    });
    return changed ? items : null;
  };
  let out: Rec | null = null;
  const own = styled(value.style);
  if (own) out = { ...value, style: own };
  const layoutPaint = typeof source.shapeId === "string" ? follow.layoutPaints?.get(source.shapeId) : undefined;
  if (follow.themeId && source.nativeTextPictureFill !== undefined) {
    // So does the picture that filled its words (readings row 1265): the picked theme's master gives none.
    const rest = { ...source };
    delete rest.nativeTextPictureFill;
    out = { ...(out ?? value), source: rest };
  }
  if (value.textPaint && layoutPaint && sameOfficeTextPaint(value.textPaint, layoutPaint)) {
    out = { ...(out ?? value) };
    delete out.textPaint;
  } else {
    const boxPaint = inheritingPaintMoved(value.textPaint) ?? ownPaintMoved(value.textPaint, true);
    if (boxPaint) out = { ...(out ?? value), textPaint: boxPaint };
  }
  const runs = inRuns(value.runs);
  if (runs) out = { ...(out ?? value), runs };
  if (Array.isArray(value.paragraphs)) {
    let changed = false;
    const paragraphs = value.paragraphs.map((paragraph) => {
      const items = inRuns(record(paragraph)?.runs);
      if (!items) return paragraph;
      changed = true;
      return { ...(paragraph as Rec), runs: items };
    });
    if (changed) out = { ...(out ?? value), paragraphs };
  }
  return (out ?? value) as B;
}










export function nativeLayoutStyleUnderTheme(
  layoutStyle: Readonly<Record<string, unknown>>,
  block: unknown,
  slide: unknown,
  theme: DeckTheme | undefined,
  master: { theme?: unknown; colorSlots?: unknown; textStyleLevels?: unknown } | null | undefined,
): Record<string, unknown> {
  return layoutStyleUnderMasterSizes(layoutStyleUnderTheme(layoutStyle, block, slide, theme, master), layoutStyle, block, master);
}







function layoutStyleUnderMasterSizes(
  style: Record<string, unknown>,
  read: Readonly<Record<string, unknown>>,
  block: unknown,
  master: { theme?: unknown; textStyleLevels?: unknown } | null | undefined,
): Record<string, unknown> {
  const value = record(block);
  const kind = value?.placeholderType ?? record(value?.source)?.placeholderType;
  const named = kind === "title" || kind === "ctrTitle" ? "title" : kind === "body" || kind === "subTitle" ? "body" : null;
  const set = record(master?.theme);
  const stated = named ? record(record(record(master?.textStyleLevels)?.[named])?.["1"]) : undefined;
  if (!named || !set || !stated) return style;
  const size = named === "title" ? set.titleFontSize : set.bodyFontSize;
  const color = hex(named === "title" ? set.titleColor : set.bodyTextColor);
  return {
    ...style,
    ...(typeof size === "number" && read.fontSize !== undefined && read.fontSize === stated.fontSize ? { fontSize: size } : {}),
    ...(color && hex(read.color) !== undefined && hex(read.color) === hex(stated.color) ? { color } : {}),
  };
}

function layoutStyleUnderTheme(
  layoutStyle: Readonly<Record<string, unknown>>,
  block: unknown,
  slide: unknown,
  theme: DeckTheme | undefined,
  master: { theme?: unknown; colorSlots?: unknown } | null | undefined,
): Record<string, unknown> {
  const value = record(block);
  const source = record(value?.source);
  const read = record(record((theme as unknown as Rec | undefined)?.identity)?.source);
  if (!value || !source) return { ...layoutStyle };
  // The theme the file was imported with, as the deck's theme names it.
  const imported = read
    ? ({ ...record(read.baseTheme), colorSlots: read.colorSlots, identity: { selectionKind: "native", source: read } } as unknown as DeckTheme)
    : undefined;
  // A file read before its own theme settings were kept says nothing of its
  // font: only a theme that states its faces or colours is followed then.
  let follow = imported
    ? nativeThemeFollow(imported, theme) ?? (record(read?.baseTheme) ? nativeThemeFontFollow(imported, theme) : null)
    : null;
  if (follow) {
    follow = nativeSlideFontsUnderMaster(
      nativeSlideSchemeUnderMaster(nativeSlideThemeFollow(follow, slide), master, imported, theme),
      master,
      theme,
    );
  }
  const family = record(master?.theme)?.fontFamily;
  if (!follow?.fonts && typeof family === "string") {
    const fonts = nativeMasterFontFollow(theme, family)?.fonts ?? null;
    if (fonts) follow = follow ? { ...follow, fonts } : { colors: new Map(), slots: new Map(), fonts };
  }
  if (!follow) return { ...layoutStyle };
  const { color, fontFamily, themeFontRole } = layoutStyle;
  const moved = record(
    nativeBlockFollowingTheme(
      { type: "text", placeholderType: value.placeholderType, source: { ...source, layoutStyle }, style: { color, fontFamily, themeFontRole } },
      follow,
    ).style,
  );
  const { textPaint, ...levelOne } = record(layoutStyle.levelOne) ?? {};
  return {
    ...layoutStyle,
    ...(textPaint && follow.themeId ? { levelOne } : {}),
    ...(color !== undefined ? { color: moved?.color ?? color } : {}),
    ...(fontFamily !== undefined ? { fontFamily: moved?.fontFamily ?? fontFamily } : {}),
  };
}
