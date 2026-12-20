"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A perspective text shadow (scaled or skewed: Text Effects > Shadow >
 * Perspective) on words that are not warped, drawn behind them by the shared
 * shadow copy (`lib/office-text-shadow-copy`). Placed inside the words'
 * element, as `OfficeTextWarpMarker` is; a warped box's shadow is the warp
 * painter's, and a shadow that is only moved stays the paint's `drop-shadow`.
 */

import { useEffect, useRef, type ReactElement } from "react";

import { normalizeOfficeTextWarp } from "../../lib/office-text-warp";
import { attachOfficeTextShadowCopy, officeTextShadowTransformed } from "../../lib/office-text-shadow-copy";
import type { TextWarpShadow } from "../../lib/office-text-warp-render";
import { officeTextCopyPlace } from "./officeTextCopyPlace";

export function OfficeTextShadowCopyMarker({
  shadow,
  warp,
  eachLine = false,
}: {
  shadow: TextWarpShadow | null | undefined;
  warp?: unknown;
  /** PowerPoint's: a copy under each line of words, not one of them all. */
  eachLine?: boolean;
}): ReactElement | null {
  const ref = useRef<HTMLSpanElement | null>(null);
  const drawn = officeTextShadowTransformed(shadow) && !normalizeOfficeTextWarp(warp) ? shadow : null;
  const key = JSON.stringify(drawn);
  useEffect(() => {
    if (!drawn) return;
    const place = officeTextCopyPlace(ref.current);
    return place ? attachOfficeTextShadowCopy({ ...place, shadow: drawn, eachLine }) : undefined;
    // `key` stands for every input the copy is built from.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key]);
  if (!drawn) return null;
  return <span ref={ref} data-office-text-shadow-copy-marker="" hidden />;
}
