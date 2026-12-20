/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** The frames a transition of `leadMs` holds the slide's timeline back, at `frameMs` a frame. */
export function captureTransitionLeadMs(leadMs: number, frameMs: number): number {
  if (!(leadMs > 0) || !(frameMs > 0)) return 0;
  // A transition that ends on a frame's time ends on that frame.
  const frames = Math.ceil(leadMs / frameMs - 1e-6);
  return (frames + 1) * frameMs;
}
