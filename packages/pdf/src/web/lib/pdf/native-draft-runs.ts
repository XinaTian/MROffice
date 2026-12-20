/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type {
  PdfNativeDeviceColor,
  PdfNativeTextFontOption,
  PdfNativeTextPropertyDraft,
  PdfNativeTextPropertyProof,
} from "./engine/native/list-text-fidelity";
import { pdfNativeTextMatrixIsSlanted } from "./native-synthetic-style";
import type { PdfTextStyleRun } from "@mrnote/core/web/lib/pdf/text-style-runs.ts";

function hexOf(color: PdfNativeDeviceColor | undefined): string | undefined {
  if (!color) return undefined;
  const byte = (value: number) => Math.round(Math.max(0, Math.min(1, value)) * 255).toString(16).padStart(2, "0");
  if (color.kind === "gray") return `#${byte(color.components[0]).repeat(3)}`;
  if (color.kind === "rgb") return `#${color.components.map(byte).join("")}`;
  const [c, m, y, k] = color.components;
  return `#${[c, m, y].map((value) => byte((1 - value) * (1 - k))).join("")}`;
}

export function pdfNativeDraftTextRuns(input: {
  readonly text: string;
  readonly draft: PdfNativeTextPropertyDraft;
  readonly fonts: readonly PdfNativeTextFontOption[];
  /** The box's own size, a fraction of the page's height. */
  readonly boxFontSize: number;
}): PdfTextStyleRun[] | null {
  const segments = (input.draft.segments ?? []).filter((segment) =>
    segment.end > segment.start && segment.start >= 0 && segment.end <= input.text.length);
  if (segments.length === 0) return null;
  const face = (name: string | undefined) => input.fonts.find((font) => font.resourceName === name);
  const lineFace = face(input.draft.fontResourceName);
  const runs: PdfTextStyleRun[] = [];
  const plain = (text: string) => ({
    text,
    ...(lineFace?.bold || input.draft.syntheticBold ? { bold: true } : {}),
    ...(lineFace?.italic ? { italic: true } : {}),
  });
  let at = 0;
  for (const segment of [...segments].sort((left, right) => left.start - right.start)) {
    if (segment.start < at) return null;
    if (segment.start > at) runs.push(plain(input.text.slice(at, segment.start)));
    const own = face(segment.fontResourceName) ?? lineFace;
    const bold = Boolean(own?.bold || (segment.syntheticBold ?? input.draft.syntheticBold));
    const italic = Boolean(own?.italic || segment.slanted);
    const color = hexOf(segment.color);
    const size = segment.fontSize && input.draft.fontSize > 0
      ? input.boxFontSize * segment.fontSize / input.draft.fontSize : undefined;
    runs.push({
      text: input.text.slice(segment.start, segment.end),
      ...(bold ? { bold: true } : {}),
      ...(italic ? { italic: true } : {}),
      ...(color ? { color } : {}),
      ...(size && Math.abs(size - input.boxFontSize) > 1e-9 ? { fontSize: size } : {}),
      ...(segment.textRise ? { script: segment.textRise > 0 ? "superscript" as const : "subscript" as const } : {}),
    });
    at = segment.end;
  }
  if (at < input.text.length) runs.push(plain(input.text.slice(at)));
  return runs;
}

/** What a line's box is given of the box it becomes (its layout draft). */
export interface PdfNativeHandedOverBoxFields {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly angle: number;
  readonly fontSize: number;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly color: string;
  readonly align: "left" | "center" | "right";
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
}










export function pdfNativeHandedOverBoxLayout<T extends PdfNativeHandedOverBoxFields>(input: {
  readonly layout: T;
  readonly text: string;
  readonly draft: PdfNativeTextPropertyDraft | null;
  readonly proof: Pick<PdfNativeTextPropertyProof, "original" | "fonts"> | null;
  readonly shown: Readonly<{ x: number; y: number; width: number; height: number; angle: number }> | null;
}): T {
  const { layout, draft, proof, shown, text } = input;
  const framed: T = shown && shown.width > 0 && shown.height > 0
    ? { ...layout, x: shown.x, y: shown.y, width: shown.width, height: shown.height, angle: shown.angle }
    : layout;
  if (!draft) return framed;
  const original = proof?.original ?? null;
  const face = proof?.fonts.find((font) => font.resourceName === draft.fontResourceName);
  const size = original && original.fontSize > 0 && draft.fontSize > 0 ? draft.fontSize / original.fontSize : 1;
  const color = original && hexOf(draft.color) !== hexOf(original.color) ? hexOf(draft.color) : undefined;
  return {
    ...framed,
    fontSize: framed.fontSize * size,
    bold: draft.syntheticBold ?? (framed.bold || Boolean(face?.bold)),
    italic: framed.italic || Boolean(face?.italic) ||
      Boolean(draft.textMatrixLinear && pdfNativeTextMatrixIsSlanted(draft.textMatrixLinear)),
    ...(color ? { color } : {}),
    align: draft.alignment === "center" || draft.alignment === "right" ? draft.alignment : framed.align,
    ...pdfNativeDraftBoxRules(draft, text),
  };
}

/** The rules a line's draft gives the whole of its text, as a box's own. (On
 * part of it a rule is the line's writer's: these runs carry none.) A box
 * resized before it was left has a layout draft of its own, which states no
 * rule: the underline pressed on the words went with the resize. */
export function pdfNativeDraftBoxRules(draft: PdfNativeTextPropertyDraft | null, text: string):
  { underline?: true; strikethrough?: true } {
  const ruled = (style: "underline" | "strikethrough") =>
    Boolean(draft?.addTextRules?.includes(style) || draft?.textRuleParts?.some((part) =>
      part.style === style && part.on && part.start <= 0 && part.end >= text.trimEnd().length));
  return { ...(ruled("underline") ? { underline: true as const } : {}),
    ...(ruled("strikethrough") ? { strikethrough: true as const } : {}) };
}
