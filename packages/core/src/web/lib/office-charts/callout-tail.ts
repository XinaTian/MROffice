/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The two sides of a callout's tail, from the box to the tip and back, as the
 * preset draws them (`wedgeRectCallout`): off the side the tip stands off,
 * between 7/12 and 10/12 of it toward the tip, or 2/12 and 5/12. A tip inside
 * the box has no tail.
 */
export function calloutTail(
  box: { x: number; y: number; width: number; height: number },
  tip: readonly [number, number],
): [number, number][] {
  const at: [number, number] = [tip[0], tip[1]];
  const dx = tip[0] - (box.x + box.width / 2);
  const dy = tip[1] - (box.y + box.height / 2);
  if (!(box.width > 0 && box.height > 0) || (Math.abs(dx) <= box.width / 2 && Math.abs(dy) <= box.height / 2)) return [at, at, at];
  const upright = Math.abs(dy) > Math.abs((dx * box.height) / box.width);
  const [from, to] = (upright ? dx : dy) > 0 ? [7 / 12, 10 / 12] : [2 / 12, 5 / 12];
  const off = (share: number): [number, number] =>
    upright
      ? [box.x + box.width * share, dy > 0 ? box.y + box.height : box.y]
      : [dx > 0 ? box.x + box.width : box.x, box.y + box.height * share];
  return [off(from), at, off(to)];
}
