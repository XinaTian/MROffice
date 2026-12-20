/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Text Effects > Reflection on words that are not warped, drawn behind them
 * line by line (`lib/office-text-reflection-copy`). Placed inside the words'
 * element, as `OfficeTextShadowCopyMarker` is; `paints` are the text paints of
 * the box and its runs, and a box whose words reflect nowhere mounts nothing.
 */

import { useEffect, useRef, type ReactElement } from "react";

import { attachOfficeTextReflectionCopy } from "../../lib/office-text-reflection-copy";
import { normalizeOfficeTextWarp } from "../../lib/office-text-warp";
import { officeTextCopyPlace } from "./officeTextCopyPlace";

type PaintedRuns = readonly { readonly style?: { readonly textPaint?: unknown } | null }[] | null;

/** The text paints a box draws its words in: its own, and those its runs state. */
export function textPaintsOf(block: unknown): unknown[] {
  const { textPaint, runs, paragraphs } = block as { textPaint?: unknown; runs?: PaintedRuns; paragraphs?: readonly { readonly runs?: PaintedRuns }[] | null };
  return [textPaint, ...[runs, ...(paragraphs ?? []).map((paragraph) => paragraph?.runs)].flatMap((list) => (list ?? []).map((run) => run?.style?.textPaint))].filter(Boolean);
}

export function OfficeTextReflectionCopyMarker({ paints, warp }: { paints: readonly unknown[]; warp?: unknown }): ReactElement | null {
  const ref = useRef<HTMLSpanElement | null>(null);
  const reflected = normalizeOfficeTextWarp(warp)
    ? []
    : paints.filter((paint) => Boolean((paint as { reflection?: unknown } | null | undefined)?.reflection));
  const key = JSON.stringify(reflected);
  useEffect(() => {
    if (!reflected.length) return;
    const place = officeTextCopyPlace(ref.current);
    return place ? attachOfficeTextReflectionCopy(place) : undefined;
    // `key` stands for every paint the copy is drawn from; the words are read from the page.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key]);
  if (!reflected.length) return null;
  return <span ref={ref} data-office-text-reflection-copy-marker="" hidden />;
}
