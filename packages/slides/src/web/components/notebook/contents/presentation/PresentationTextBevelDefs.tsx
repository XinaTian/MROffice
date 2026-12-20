/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The filter a box's bevelled or inner-shadowed words are drawn through
 * (`office-text-bevel`), defined beside them.
 *
 * A filter draws nothing past its region, and words may run out of their box
 * (a title taller than its frame, a line that does not wrap): the region is
 * the box and as much round it as its words reach, measured once they are
 * laid out, with the box again on every side until then.
 */
import { useLayoutEffect, useRef, useState, type CSSProperties, type ReactElement } from "react";

import { renderPrimitive } from "@mrnote/core/web/components/office-ribbon/OfficeShapeEffectsFrame.tsx";
import { officeTextBevelNamed } from "@mrnote/core/web/lib/office-text-bevel.ts";

/** Room past the words for their contour and a glyph's own overhang, CSS px. */
const OVERHANG_PX = 16;

interface Reach {
  readonly x: number;
  readonly y: number;
}

/** How far the words of `host` run past it, as shares of its size, in whole tenths. */
export function wordsReach(host: Element): Reach | null {
  const box = host.getBoundingClientRect();
  if (!(box.width > 0) || !(box.height > 0)) return null;
  const range = host.ownerDocument.createRange();
  range.selectNodeContents(host);
  const words = range.getBoundingClientRect();
  const laid = host instanceof HTMLElement && host.offsetWidth > 0 ? { width: host.offsetWidth, height: host.offsetHeight || box.height } : box;
  const share = (before: number, after: number, size: number, own: number) => Math.ceil((Math.max(0, before, after) / size + OVERHANG_PX / own) * 10) / 10;
  return {
    x: share(box.left - words.left, words.right - box.right, box.width, laid.width),
    y: share(box.top - words.top, words.bottom - box.bottom, box.height, laid.height),
  };
}

/** `css`: what the words are drawn in, which names the filter. */
export function PresentationTextBevelDefs({ css }: { css: CSSProperties | null | undefined }): ReactElement | null {
  const bevel = officeTextBevelNamed(css);
  const id = bevel?.filterId;
  const ref = useRef<SVGSVGElement | null>(null);
  const [reach, setReach] = useState<Reach>({ x: 1, y: 1 });
  // After every drawing of the box: its words may have changed.
  useLayoutEffect(() => {
    let host = ref.current?.parentElement ?? null;
    while (host && !(id && host.style.filter.includes(id))) host = host.parentElement;
    const next = host ? wordsReach(host) : null;
    if (next && (next.x !== reach.x || next.y !== reach.y)) setReach(next);
  });
  if (!bevel || !id) return null;
  const percent = (share: number) => `${Math.round(share * 100)}%`;
  return (
    <svg ref={ref} width="0" height="0" aria-hidden focusable="false" style={{ position: "absolute", overflow: "hidden" }}>
      <defs>
        <filter
          id={id}
          x={percent(-reach.x)}
          y={percent(-reach.y)}
          width={percent(1 + 2 * reach.x)}
          height={percent(1 + 2 * reach.y)}
          colorInterpolationFilters="sRGB"
          data-testid="presentation-text-bevel"
        >
          {bevel.paint.primitives.map((primitive, index) => renderPrimitive(primitive, index))}
        </filter>
      </defs>
    </svg>
  );
}
