/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { PresentationTextBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { resolveSlideMaster, type SlideMaster } from "@mrnote/core/web/lib/presentation-master.ts";
import { nativeLayoutStyleUnderTheme } from "@mrnote/core/web/lib/presentation-native-theme-follow.ts";
import { presentationBlockText3d, presentationBlockWithText3d } from "@mrnote/core/web/lib/presentation-run-text-paint.ts";
import {
  presentationEditableText,
  selectedTextRange,
  textBlockWithFormattingCleared,
  type LiveTextSelection,
} from "@mrnote/core/web/lib/presentation-text-buttons.ts";
import type { DeckTheme } from "@mrnote/core/web/lib/presentation-theme.ts";

export interface PresentationDeckLook {
  readonly slide: unknown;
  readonly theme: DeckTheme | undefined;
  readonly masters: readonly SlideMaster[] | null | undefined;
}

/** `block` with its list levels' colour and fonts as the deck's theme and the slide's master give them now. */
function withLevelStylesUnderTheme(block: PresentationTextBlock, deck: PresentationDeckLook): PresentationTextBlock {
  const ladder = block.source?.nativeLevelStyles;
  if (!Array.isArray(ladder)) return block;
  const master = resolveSlideMaster(deck.slide as Parameters<typeof resolveSlideMaster>[0], deck.masters as SlideMaster[] | undefined);
  const themed = ladder.map((level) =>
    level && typeof level === "object"
      ? nativeLayoutStyleUnderTheme(level as Record<string, unknown>, block, deck.slide, deck.theme, master)
      : level,
  );
  return { ...block, source: { ...block.source, nativeLevelStyles: themed } };
}

type FacedRun = { readonly text: string; readonly style?: Record<string, unknown> };
type FacedRows = { readonly runs?: readonly FacedRun[]; readonly paragraphs?: readonly { readonly text?: string; readonly runs?: readonly FacedRun[] }[] };

/** Each character's script faces that its run left to its level, the rows one line break apart. */
function levelScriptFaces(block: FacedRows): unknown[] {
  const rows = block.paragraphs?.length ? block.paragraphs : [{ runs: block.runs }];
  return rows.flatMap((row, index) => [
    ...(index ? [undefined] : []),
    ...((row as { text?: string }).text !== undefined && !row.runs ? Array.from({ length: (row as { text: string }).text.length }) : []),
    ...(row.runs ?? []).flatMap((run) => {
      const keys = run.style?.inheritedKeys;
      // With which of them the theme gives (reading row 1346), which goes back with them.
      const faces =
        run.style?.scriptFaces && Array.isArray(keys) && keys.includes("fontFamily")
          ? { scriptFaces: run.style.scriptFaces, ...(run.style.scriptFaceRoles ? { scriptFaceRoles: run.style.scriptFaceRoles } : {}) }
          : undefined;
      return Array.from({ length: run.text.length }, () => faces);
    }),
  ]);
}

/** `cleared` with the script faces `before` left to its level, where the clearing took them. */
function blockWithLevelScriptFaces(cleared: PresentationTextBlock, before: PresentationTextBlock): PresentationTextBlock {
  const held = levelScriptFaces(before as unknown as FacedRows);
  if (!held.some(Boolean)) return { ...cleared };
  const faced = (runs: readonly FacedRun[], start: number) => {
    let at = start;
    return runs.map((run) => {
      const stretch = held.slice(at, (at += run.text.length));
      // A run the clearing joined of several (Latin among them, which the faces do not draw): the one set they left.
      const faces = stretch.find(Boolean);
      return faces && !run.style?.scriptFaces && stretch.every((other) => !other || JSON.stringify(other) === JSON.stringify(faces))
        ? { ...run, style: { ...run.style, ...(faces as Record<string, unknown>) } }
        : run;
    });
  };
  const now = cleared as unknown as FacedRows;
  let start = 0;
  const paragraphs = now.paragraphs?.map((row) => {
    const next = row.runs ? { ...row, runs: faced(row.runs, start) } : row;
    start += (row.runs ? row.runs.reduce((length, run) => length + run.text.length, 0) : row.text?.length ?? 0) + 1;
    return next;
  });
  return {
    ...cleared,
    ...(now.runs ? { runs: faced(now.runs, 0) } : {}),
    ...(paragraphs ? { paragraphs } : {}),
  } as unknown as PresentationTextBlock;
}

/** The box after Clear All Formatting on `selection` (null: all of it); null when nothing changes. */
export function presentationTextBlockCleared(
  block: PresentationTextBlock,
  selection: LiveTextSelection,
  deck: PresentationDeckLook,
): PresentationTextBlock | null {
  const cleared = textBlockWithFormattingCleared(withLevelStylesUnderTheme(block, deck), selection);
  if (!cleared) return null;
  // The levels the page holds are the ones its file was read with.
  const next = blockWithLevelScriptFaces(cleared, block);
  if (block.source === undefined) delete next.source;
  else next.source = block.source;
  const text = presentationEditableText(block) ?? "";
  const [from, to] = selectedTextRange(block.id, text, selection);
  const text3d = from > 0 || to < text.length ? presentationBlockText3d(block) : undefined;
  return text3d ? presentationBlockWithText3d(next, text3d) : next;
}
