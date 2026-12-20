/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import groundSource from "./presentation-office-theme-grounds.json";
import source from "./presentation-office-themes.json";
import {
  officeThemeLabel,
  type OfficeThemeFontCollection,
  type OfficeThemeLabel,
} from "./office-theme-catalog";
import { officeTransformedHex } from "./office-color-transform";

/** Variant ids of an Office theme: `v1` is the base variant (the main package). */
export const PRESENTATION_OFFICE_VARIANT_IDS = [
  "v1",
  "v2",
  "v3",
  "v4",
  "v5",
  "v6",
  "v7",
  "v8",
] as const;

export type PresentationOfficeVariantId =
  (typeof PRESENTATION_OFFICE_VARIANT_IDS)[number];

export const PRESENTATION_OFFICE_COLOR_SLOTS = [
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;

export type PresentationOfficeColorSlot =
  (typeof PRESENTATION_OFFICE_COLOR_SLOTS)[number];

export type PresentationOfficeColors = Readonly<
  Record<PresentationOfficeColorSlot, string>
>;

/** One font collection (major = headings, minor = body) of a theme. */
export interface PresentationOfficeThemeFontCollection {
  readonly latin: string;
  /** Per-script faces the browser draws with (`Hans`). */
  readonly scripts: Readonly<Record<string, string>>;
}

export interface PresentationOfficeThemeVariant {
  readonly id: PresentationOfficeVariantId;
  /** MRAI layout id -> frame indices for the layouts this variant places differently. */
  readonly layoutFrames: Readonly<Record<string, readonly number[]>>;
  /** MRAI layout id (and `blank`) -> date / footer / slide number frames where this variant's differ from the base's. */
  readonly footerFrames: Readonly<Record<string, readonly PresentationOfficePlaceholderFrame[]>>;
  /** 1-based position in the theme's variant manager (16:9 entries). */
  readonly index: number;
  readonly colors: PresentationOfficeColors;
  /**
   * The slide ground the master paints, as a colour: its `bgRef` colour
   * through the master's own colour map (the dark themes map `bg1`/`bg2` to
   * the dark slots) and colour transforms.
   */
  readonly background: string;
  /** The master's title text colour (`p:titleStyle`), readable on the ground. */
  readonly titleColor: string;
  /** The master's body text colour (`p:bodyStyle`), readable on the ground. */
  readonly bodyColor: string;
  /**
   * The master's colour map (`p:clrMap`) of the four names it maps: the slot a
   * word coloured Text 1 / Background 1 / Text 2 / Background 2 takes on this
   * variant's slides (Ion, Office's dark variants: `tx1` -> `lt1`).
   */
  readonly colorMap: PresentationOfficeColorMap;
  /** The variant's own fonts: the theme's, but for seven variants of Gallery, Savon and Wood Type. */
  readonly fonts: { readonly major: PresentationOfficeThemeFontCollection; readonly minor: PresentationOfficeThemeFontCollection };
  /**
   * The font scheme PowerPoint writes with the variant, as East Asian and complex-script words draw from it: each
   * collection's Latin, East Asian and complex-script faces and its faces for the Chinese, Japanese and Korean scripts
   * and the bidi ones (the theme's own `a:fontScheme`). A word whose face the theme gives (`scriptFaceRoles`) follows
   * it. Absent where the catalog records none.
   */
  readonly scriptFonts?: { readonly major: OfficeThemeFontCollection; readonly minor: OfficeThemeFontCollection };
}

/** The names a colour map resolves (ECMA-376 19.3.1.6 `p:clrMap`): each to one of the twelve slots. */
export const PRESENTATION_OFFICE_MAPPED_COLORS = ["bg1", "tx1", "bg2", "tx2"] as const;

export type PresentationOfficeMappedColor = (typeof PRESENTATION_OFFICE_MAPPED_COLORS)[number];

export type PresentationOfficeColorMap = Readonly<Record<PresentationOfficeMappedColor, PresentationOfficeColorSlot>>;

const STANDARD_COLOR_MAP: PresentationOfficeColorMap = Object.freeze({ bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" });

/**
 * One placeholder of a theme layout, as the catalog records it: the `p:ph`
 * identity (`type` / `idx`), its frame in EMU on the 16:9 catalog slide
 * (12192000 x 6858000) and the level-1 text facts the layout states through
 * its master. `clr` is a scheme slot (after the layout's colour map) or a
 * `#rrggbb`; `mods` its colour transforms in order.
 */
export interface PresentationOfficePlaceholderFrame {
  readonly role: "title" | "subtitle" | "body" | "content" | "picture";
  readonly type?: string;
  readonly idx?: string;
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
  readonly algn?: "l" | "ctr" | "r" | "just" | "dist";
  readonly anchor?: "t" | "ctr" | "b";
  /** Font size in hundredths of a point (`a:defRPr@sz`). */
  readonly sz?: number;
  readonly b?: boolean;
  readonly cap?: "all" | "small" | "none";
  readonly clr?: string;
  readonly mods?: ReadonlyArray<readonly [string, number]>;
  readonly vert?: boolean;
  /** Text insets [left, top, right, bottom] in EMU where the layout states other than 91440 / 45720 (footer frames). */
  readonly ins?: readonly [number, number, number, number];
  /** The words are in the theme's heading face (`+mj-lt`) rather than its body face (footer frames). */
  readonly majorFace?: boolean;
}

/** The slide every catalog frame was recorded on (all Office themes are 16:9). */
export const PRESENTATION_OFFICE_CATALOG_SLIDE_WIDTH = 12192000;
export const PRESENTATION_OFFICE_CATALOG_SLIDE_HEIGHT = 6858000;

export interface PresentationOfficeTheme {
  readonly id: string;
  readonly label: OfficeThemeLabel;
  readonly fonts: {
    readonly major: PresentationOfficeThemeFontCollection;
    readonly minor: PresentationOfficeThemeFontCollection;
  };
  readonly variants: readonly PresentationOfficeThemeVariant[];
  /** The theme's placeholder frames; `layoutFrames` index into this table. */
  readonly placeholderFrames: readonly PresentationOfficePlaceholderFrame[];
  /** MRAI layout id -> frame indices, in the editor's pour order (base variant). */
  readonly layoutFrames: Readonly<Record<string, readonly number[]>>;
  




  readonly footerFrames: Readonly<Record<string, readonly PresentationOfficePlaceholderFrame[]>>;
}

type RawGround = {
  a: number;
  s: ReadonlyArray<readonly [number, string, ReadonlyArray<readonly [string, number | null]>]>;
  p?: PresentationOfficeGround["path"];
};

/** A gradient ground in the page theme's own words (`theme.backgroundGradient`). */
export interface PresentationOfficeGround {
  from: string;
  to: string;
  angle: number;
  stops?: { color: string; position: number }[];
  path?: { kind: "circle" | "rect" | "shape"; fillToRect?: { l?: number; t?: number; r?: number; b?: number } };
}

/**
 * The gradient `variant`'s master paints the slides with, as a deck saved on
 * the theme reads back; null where the ground is one colour (`background`).
 * Each stop is a colour slot and its transforms, resolved in the variant's
 * colours or in `colors` (a Colors pick's). Generated with the server's twin
 * (`office_variant_ground`) by `apps/api/scripts/generate_office_theme_grounds.py`.
 */
export function presentationOfficeVariantGround(
  themeId: string,
  variant: PresentationOfficeThemeVariant,
  colors?: Readonly<Partial<Record<string, string>>> | null,
): PresentationOfficeGround | null {
  const themes = groundSource.themes as unknown as Record<string, Record<string, RawGround>>;
  const raw = Object.prototype.hasOwnProperty.call(themes, themeId) ? themes[themeId]![variant.id] : undefined;
  if (!raw) return null;
  const slots: Readonly<Record<string, string | undefined>> = { ...variant.colors, ...(colors ?? {}) };
  const stops: { color: string; position: number }[] = [];
  for (const [position, name, mods] of raw.s) {
    const base = name.startsWith("#") ? name : slots[name];
    const color = base && (mods.length ? officeTransformedHex(base, mods) : base);
    if (!color) return null;
    stops.push({ color: color.toLowerCase(), position });
  }
  const first = stops[0]!, last = stops[stops.length - 1]!;
  return {
    from: first.color,
    to: last.color,
    angle: raw.a,
    ...(stops.length > 2 || first.position !== 0 || last.position !== 1 ? { stops } : {}),
    ...(raw.p ? { path: { ...raw.p, ...(raw.p.fillToRect ? { fillToRect: { ...raw.p.fillToRect } } : {}) } } : {}),
  };
}

/** `c`: the 12 slot colours, `k`: ground / title / body, as packed hex digits. */
interface CatalogVariantSource {
  c: string;
  k: string;
  /** Position in `layoutIds` -> frame indices, for the layouts that differ from the base variant's. */
  l?: Record<string, number[]>;
  /** The master's colour map of bg1/tx1/bg2/tx2 as four slots; absent = lt1/dk1/lt2/dk2. */
  m?: string[];
  /** Position in `footerLayoutIds` -> `[dt, ftr, sldNum]` footer frame (`fg`) indices, -1 for none, for the layouts that differ from the base variant's. */
  o?: Record<string, number[]>;
  /** The variant's fonts (as the theme's `fonts`) where they are not the theme's. */
  f?: [string, string, string, string];
  /** The variant's script faces (as the theme's `x`) where its fonts are not the theme's. */
  x?: [CatalogScriptFaces, CatalogScriptFaces];
}

/**
 * A font collection's East Asian (`e`) and complex-script (`c`) faces, its faces for the Chinese, Japanese and
 * Korean scripts (`s`) and the bidi ones (`b`), as PowerPoint's theme states them; empty ones left out.
 */
interface CatalogScriptFaces {
  e?: string;
  c?: string;
  s?: Record<string, string>;
  b?: Record<string, string>;
}

/**
 * `[type, idx, x, y, cx, cy, sz, algn, anchor, cap, b, vert, clr, mods]`,
 * trailing zeros cut; 0 = not stated (`b`: 1 true, 2 false).
 */
type CatalogFrameSource = ReadonlyArray<unknown>;

interface CatalogThemeSource {
  id: string;
  label: OfficeThemeLabel;
  /** `[major latin, minor latin, major Hans, minor Hans]`. */
  fonts: [string, string, string, string];
  /** `[major, minor]` script faces of the theme's font scheme. */
  x?: [CatalogScriptFaces, CatalogScriptFaces];
  frames: CatalogFrameSource[];
  /** Frame indices of each layout of `layoutIds` (base variant). */
  layouts: number[][];
  /** `[dt, ftr, sldNum]` footer frame (`fg`) indices of each layout of `footerLayoutIds`, -1 for none (base variant). */
  footers?: number[][];
  /** Footer styles: `[clr, mods, sz (0 = 1200), algn (0 = the type's own), anchor (0 = ctr), cap, b, ins, face]`, trailing 0 cut. */
  fs?: unknown[][];
  /** Footer frames: `[x, y, cx, cy, style index]`. */
  fg?: unknown[][];
  variants: CatalogVariantSource[];
}

interface CatalogSource {
  defaultThemeId: string;
  order: string[];
  layoutIds: string[];
  footerLayoutIds?: string[];
  themes: CatalogThemeSource[];
}

const catalog = source as unknown as CatalogSource;

const FRAME_ROLE_BY_TYPE: Readonly<
  Record<string, PresentationOfficePlaceholderFrame["role"]>
> = {
  title: "title",
  ctrTitle: "title",
  subTitle: "subtitle",
  body: "body",
  pic: "picture",
};

function frameIndices(raw: unknown): readonly number[] | null {
  return Array.isArray(raw) &&
    raw.every((index) => Number.isInteger(index) && index >= 0)
    ? Object.freeze([...(raw as number[])])
    : null;
}

function freezeFrame(
  raw: CatalogFrameSource,
): PresentationOfficePlaceholderFrame | null {
  const emu = (value: unknown) =>
    typeof value === "number" && Number.isInteger(value) ? value : null;
  const [rawType, rawIdx, , , , , sz, algn, anchor, cap, bold, vert, clr, mods] = raw;
  const x = emu(raw[2]);
  const y = emu(raw[3]);
  const cx = emu(raw[4]);
  const cy = emu(raw[5]);
  if (x === null || y === null || cx === null || cy === null || cx <= 0 || cy <= 0) {
    return null;
  }
  const type = typeof rawType === "string" ? rawType : undefined;
  const frame: {
    -readonly [K in keyof PresentationOfficePlaceholderFrame]: PresentationOfficePlaceholderFrame[K];
  } = { role: FRAME_ROLE_BY_TYPE[type ?? ""] ?? "content", x, y, cx, cy };
  if (type) frame.type = type;
  if (typeof rawIdx === "string") frame.idx = rawIdx;
  if (["l", "ctr", "r", "just", "dist"].includes(String(algn))) {
    frame.algn = algn as PresentationOfficePlaceholderFrame["algn"];
  }
  if (["t", "ctr", "b"].includes(String(anchor))) {
    frame.anchor = anchor as PresentationOfficePlaceholderFrame["anchor"];
  }
  if (typeof sz === "number" && sz > 0) frame.sz = sz;
  if (bold === 1 || bold === 2) frame.b = bold === 1;
  if (["all", "small", "none"].includes(String(cap))) {
    frame.cap = cap as PresentationOfficePlaceholderFrame["cap"];
  }
  if (typeof clr === "string") frame.clr = clr;
  if (Array.isArray(mods)) {
    frame.mods = Object.freeze(
      mods.flatMap((entry) =>
        Array.isArray(entry) &&
        typeof entry[0] === "string" &&
        typeof entry[1] === "number"
          ? [Object.freeze([entry[0], entry[1]] as const)]
          : [],
      ),
    );
  }
  if (vert === 1) frame.vert = true;
  return Object.freeze(frame);
}

const PACKED_COLORS_RE = /^[0-9a-f]{72}$/;
const PACKED_CANVAS_RE = /^[0-9a-f]{18}$/;

function colorMapOf(raw: unknown): PresentationOfficeColorMap | null {
  if (raw === undefined) return STANDARD_COLOR_MAP;
  if (
    !Array.isArray(raw) ||
    raw.length !== 4 ||
    !raw.every((slot) => (PRESENTATION_OFFICE_COLOR_SLOTS as readonly string[]).includes(slot))
  ) {
    return null;
  }
  const [bg1, tx1, bg2, tx2] = raw as PresentationOfficeColorSlot[];
  return Object.freeze({ bg1: bg1!, tx1: tx1!, bg2: bg2!, tx2: tx2! });
}

const FOOTER_TYPES = ["dt", "ftr", "sldNum"] as const;
const FOOTER_DEFAULT_ALGN = { dt: "l", ftr: "ctr", sldNum: "r" } as const;

/** One `fg` record of a theme as a frame of footer `type` (K2; tools/web_compact.py `_FooterTables`). */
function footerFrame(
  theme: CatalogThemeSource,
  index: unknown,
  type: (typeof FOOTER_TYPES)[number],
): PresentationOfficePlaceholderFrame | null {
  if (typeof index !== "number" || index < 0) return null;
  const record = theme.fg?.[index];
  if (!Array.isArray(record)) return null;
  const [x, y, cx, cy, styleIndex] = record;
  const style = typeof styleIndex === "number" ? (theme.fs?.[styleIndex] ?? []) : [];
  const [clr, mods, sz, algn, anchor, cap, bold, ins, face] = style;
  const frame = freezeFrame([type, 0, x, y, cx, cy, sz || 1200, algn || FOOTER_DEFAULT_ALGN[type], anchor || "ctr", cap ?? 0, bold ?? 0, 0, clr ?? 0, mods ?? 0]);
  if (!frame) return null;
  const extra: { ins?: readonly [number, number, number, number]; majorFace?: boolean } = {};
  if (Array.isArray(ins) && ins.length === 4 && ins.every((value) => typeof value === "number" && value >= 0)) {
    extra.ins = Object.freeze([ins[0], ins[1], ins[2], ins[3]] as [number, number, number, number]);
  }
  if (face === 1) extra.majorFace = true;
  return Object.keys(extra).length ? Object.freeze({ ...frame, ...extra }) : frame;
}

/** A layout's `[dt, ftr, sldNum]` record as its frames, in that order; null when one is unreadable. */
function footerFramesOf(theme: CatalogThemeSource, raw: unknown): readonly PresentationOfficePlaceholderFrame[] | null {
  if (!Array.isArray(raw) || raw.length !== 3) return null;
  const frames: PresentationOfficePlaceholderFrame[] = [];
  for (const [slot, index] of raw.entries()) {
    if (index === -1) continue;
    const frame = footerFrame(theme, index, FOOTER_TYPES[slot]!);
    if (!frame) return null;
    frames.push(frame);
  }
  return Object.freeze(frames);
}

function freezeVariant(
  raw: CatalogVariantSource,
  index: number,
  theme: CatalogThemeSource,
): PresentationOfficeThemeVariant | null {
  if (index < 1 || index > 8) return null;
  if (!PACKED_COLORS_RE.test(raw.c) || !PACKED_CANVAS_RE.test(raw.k)) return null;
  const colors = {} as Record<PresentationOfficeColorSlot, string>;
  PRESENTATION_OFFICE_COLOR_SLOTS.forEach((slot, position) => {
    colors[slot] = `#${raw.c.slice(position * 6, position * 6 + 6)}`;
  });
  const layoutFrames: Record<string, readonly number[]> = {};
  for (const [position, indices] of Object.entries(raw.l ?? {})) {
    const layoutId = catalog.layoutIds[Number(position)];
    const frozen = frameIndices(indices);
    if (layoutId && frozen) layoutFrames[layoutId] = frozen;
  }
  const footerFrames: Record<string, readonly PresentationOfficePlaceholderFrame[]> = {};
  for (const [position, slots] of Object.entries(raw.o ?? {})) {
    const layoutId = catalog.footerLayoutIds?.[Number(position)];
    const frames = footerFramesOf(theme, slots);
    if (layoutId && frames) footerFrames[layoutId] = frames;
  }
  const colorMap = colorMapOf(raw.m);
  if (!colorMap) return null;
  return Object.freeze({
    id: `v${index}` as PresentationOfficeVariantId,
    index,
    layoutFrames: Object.freeze(layoutFrames),
    footerFrames: Object.freeze(footerFrames),
    colorMap,
    fonts: freezeFonts(raw.f ?? theme.fonts),
    ...scriptFontsOf(raw.f ?? theme.fonts, raw.f ? raw.x : theme.x),
    colors: Object.freeze(colors),
    background: `#${raw.k.slice(0, 6)}`,
    titleColor: `#${raw.k.slice(6, 12)}`,
    bodyColor: `#${raw.k.slice(12, 18)}`,
  });
}

function freezeCollection(
  latin: string,
  hans: string,
): PresentationOfficeThemeFontCollection {
  const scripts: Record<string, string> = {};
  if (hans) scripts.Hans = hans;
  return Object.freeze({ latin, scripts: Object.freeze(scripts) });
}

function scriptFacesOf(latin: string, raw: CatalogScriptFaces | undefined): OfficeThemeFontCollection | null {
  if (!raw || typeof raw !== "object") return null;
  const faces = (value: unknown): Readonly<Record<string, string>> =>
    Object.freeze(
      Object.fromEntries(
        Object.entries(value && typeof value === "object" ? value : {}).filter(
          (entry): entry is [string, string] => typeof entry[1] === "string" && entry[1] !== "",
        ),
      ),
    );
  return Object.freeze({
    latin,
    ea: typeof raw.e === "string" ? raw.e : "",
    cs: typeof raw.c === "string" ? raw.c : "",
    scripts: faces(raw.s),
    bidi: faces(raw.b),
  });
}

function scriptFontsOf(
  [major, minor]: CatalogThemeSource["fonts"],
  raw: CatalogThemeSource["x"],
): { scriptFonts?: PresentationOfficeThemeVariant["scriptFonts"] } {
  const heading = scriptFacesOf(major, raw?.[0]), body = scriptFacesOf(minor, raw?.[1]);
  return heading && body ? { scriptFonts: Object.freeze({ major: heading, minor: body }) } : {};
}

function freezeFonts([major, minor, majorHans, minorHans]: CatalogThemeSource["fonts"]): PresentationOfficeThemeVariant["fonts"] {
  return Object.freeze({ major: freezeCollection(major, majorHans), minor: freezeCollection(minor, minorHans) });
}

function freezeTheme(raw: CatalogThemeSource): PresentationOfficeTheme | null {
  const variants = raw.variants
    .map((variant, position) => freezeVariant(variant, position + 1, raw))
    .filter((variant): variant is PresentationOfficeThemeVariant => !!variant);
  // Variants are positional (v1 first): one unreadable record would shift the rest.
  if (!variants.length || variants.length !== raw.variants.length) return null;
  const layoutFrames: Record<string, readonly number[]> = {};
  raw.layouts.forEach((indices, position) => {
    const layoutId = catalog.layoutIds[position];
    const frozen = frameIndices(indices);
    if (layoutId && frozen) layoutFrames[layoutId] = frozen;
  });
  const footerFrames: Record<string, readonly PresentationOfficePlaceholderFrame[]> = {};
  (raw.footers ?? []).forEach((slots, position) => {
    const layoutId = catalog.footerLayoutIds?.[position];
    const frames = footerFramesOf(raw, slots);
    if (layoutId && frames) footerFrames[layoutId] = frames;
  });
  return Object.freeze({
    id: raw.id,
    label: raw.label,
    fonts: freezeFonts(raw.fonts),
    variants: Object.freeze(variants),
    placeholderFrames: Object.freeze(
      raw.frames.map(
        (frame) =>
          freezeFrame(frame) ??
          // A malformed record keeps its index (so the maps stay valid) as a
          // frame the layout cannot use.
          Object.freeze({ role: "content" as const, x: 0, y: 0, cx: 0, cy: 0 }),
      ),
    ),
    layoutFrames: Object.freeze(layoutFrames),
    footerFrames: Object.freeze(footerFrames),
  });
}

const THEME_BY_ID = new Map<string, PresentationOfficeTheme>();
for (const raw of catalog.themes) {
  const theme = freezeTheme(raw);
  if (theme) THEME_BY_ID.set(theme.id, theme);
}

/** The Office themes in the gallery's order (the catalog's `order`). */
export const PRESENTATION_OFFICE_THEMES: readonly PresentationOfficeTheme[] =
  Object.freeze(
    catalog.order.flatMap((id) => {
      const theme = THEME_BY_ID.get(id);
      return theme ? [theme] : [];
    }),
  );

/** The ids of {@link PRESENTATION_OFFICE_THEMES}, in gallery order. */
export const PRESENTATION_OFFICE_THEME_IDS: readonly string[] = Object.freeze(
  PRESENTATION_OFFICE_THEMES.map((theme) => theme.id),
);

/**
 * The width of each Office theme's second line style (`a:lnStyleLst`, EMU):
 * the outline a NEW shape takes, since PowerPoint's own shape style is
 * `a:lnRef idx="2"` (the same in every variant of a theme). Read from the
 * server's theme catalog; `presentation-theme.test.ts` holds the two equal.
 */
export const PRESENTATION_OFFICE_THEME_SHAPE_LINE_EMU: Readonly<
  Record<string, number>
> = Object.freeze({
  office: 19050,
  "office-2013": 12700,
  atlas: 15875,
  badge: 12700,
  berlin: 12700,
  celestial: 19050,
  circuit: 15875,
  crop: 34925,
  dividend: 22225,
  droplet: 15875,
  facet: 19050,
  frame: 10795,
  gallery: 15875,
  integral: 15875,
  ion: 19050,
  "ion-boardroom": 19050,
  madison: 15875,
  "main-event": 19050,
  mesh: 19050,
  organic: 15875,
  parcel: 12700,
  quotable: 15875,
  savon: 12700,
  "vapor-trail": 12700,
  wisp: 15875,
  "wood-type": 12700,
});

/** The catalog's default theme for a new deck ("office"). */
export const PRESENTATION_OFFICE_THEME_DEFAULT_ID: string =
  catalog.defaultThemeId;

const VARIANT_ID_SET: ReadonlySet<string> = new Set(
  PRESENTATION_OFFICE_VARIANT_IDS,
);

export function isOfficeThemeVariantId(
  value: unknown,
): value is PresentationOfficeVariantId {
  return typeof value === "string" && VARIANT_ID_SET.has(value);
}

/** One Office theme by id, or undefined for anything the catalog lacks. */
export function presentationOfficeTheme(
  id: unknown,
): PresentationOfficeTheme | undefined {
  return typeof id === "string" && PRESENTATION_OFFICE_THEME_IDS.includes(id)
    ? THEME_BY_ID.get(id)
    : undefined;
}

/** One variant (`v1`..`v8`) of an Office theme, or undefined. */
export function presentationOfficeThemeVariant(
  id: unknown,
  variantId: unknown,
): PresentationOfficeThemeVariant | undefined {
  if (!isOfficeThemeVariantId(variantId)) return undefined;
  return presentationOfficeTheme(id)?.variants.find(
    (variant) => variant.id === variantId,
  );
}

/** Office's own name for the theme in `locale`, else English. */
export function presentationOfficeThemeLabel(
  theme: PresentationOfficeTheme,
  locale: string | undefined,
): string {
  return officeThemeLabel(theme.label, locale);
}

/** The face a Chinese (Simplified) run of the collection resolves to. */
export function presentationOfficeThemeHansFace(
  collection: PresentationOfficeThemeFontCollection,
): string | undefined {
  const face = collection.scripts.Hans?.trim();
  return face ? face : undefined;
}

/**
 * The placeholder frames of one MRAI layout under an Office theme variant, in
 * the editor's pour order (LAYOUT_DEFINITIONS order), or undefined when the
 * theme, variant or layout is unknown. `blank` has none.
 */
export function presentationOfficeLayoutFrames(
  themeId: unknown,
  variantId: unknown,
  layoutId: unknown,
): readonly PresentationOfficePlaceholderFrame[] | undefined {
  const theme = presentationOfficeTheme(themeId);
  const variant = presentationOfficeThemeVariant(themeId, variantId);
  if (!theme || !variant || typeof layoutId !== "string") return undefined;
  const indices = variant.layoutFrames[layoutId] ?? theme.layoutFrames[layoutId];
  if (!indices) return undefined;
  const frames = indices.map((index) => theme.placeholderFrames[index]);
  return frames.every((frame) => frame && frame.cx > 0 && frame.cy > 0)
    ? frames
    : undefined;
}

/**
 * The date, footer and slide number frames of one MRAI layout (or `blank`)
 * under an Office theme variant, in that order: where PowerPoint draws a
 * slide's own Header & Footer fields, which state nothing themselves (K2;
 * truth new-deck-defaults). Undefined when the theme, variant or layout is
 * unknown; empty for a layout without such placeholders.
 */
export function presentationOfficeFooterFrames(
  themeId: unknown,
  variantId: unknown,
  layoutId: unknown,
): readonly PresentationOfficePlaceholderFrame[] | undefined {
  const theme = presentationOfficeTheme(themeId);
  const variant = presentationOfficeThemeVariant(themeId, variantId);
  if (!theme || !variant || typeof layoutId !== "string") return undefined;
  return variant.footerFrames[layoutId] ?? theme.footerFrames[layoutId];
}

/**
 * The `#rrggbb` a frame's text colour resolves to under a variant: its slot
 * through the variant's colours (or its own srgb) and its transforms; null
 * when the frame states no colour or a transform is not modelled.
 */
export function presentationOfficeFrameTextColor(
  frame: PresentationOfficePlaceholderFrame,
  variant: PresentationOfficeThemeVariant,
): string | null {
  if (!frame.clr) return null;
  const base = frame.clr.startsWith("#")
    ? frame.clr
    : (variant.colors as Record<string, string>)[frame.clr];
  if (!base) return null;
  return officeTransformedHex(base, frame.mods ?? []);
}
