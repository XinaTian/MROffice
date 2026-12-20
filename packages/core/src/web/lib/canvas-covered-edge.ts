/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const CANVAS_COVERED_CHANGED_EVENT = "mrnote:canvas-covered-changed";

let coveredLeft = 0;
/** Each floating piece's reach: the sidebar card, and the pages drawer
 * beside it while it is open. The canvas is covered as far as the furthest. */
const reaches = new Map<string, number>();

/** How the piece that covers goes to its new reach: what gives it room goes the same way, so the two edges go as one. */
export interface CanvasCoveredMotion {
  readonly duration: number;
  readonly easing: string;
}
let coveredMotion: CanvasCoveredMotion | null = null;

/**
 * The sidebar's reach from the window's left edge, in screen pixels; null when it goes. `motion` is how the piece
 * itself moves there, when it says so with the change (read by who hears the event, canvasCoveredMotion).
 *
 * A reach within half a pixel of the one told is the same reach: the sidebar says where it will rest as it starts
 * to move and measures itself there when it has (NotebookSidebar), and a measure a fraction off what was said must
 * not be heard as a second move (the slide the first one started is dropped for it).
 */
export function publishCanvasCoveredLeft(
  px: number | null,
  source: "sidebar" | "drawer" | "inbox" = "sidebar",
  motion: CanvasCoveredMotion | null = null,
): void {
  if (typeof document === "undefined") return;
  if (px === null) reaches.delete(source);
  else reaches.set(source, Math.max(0, px));
  const next = Math.max(0, ...reaches.values());
  if (Math.abs(next - coveredLeft) < 0.5) return;
  coveredLeft = next;
  coveredMotion = motion;
  window.dispatchEvent(new Event(CANVAS_COVERED_CHANGED_EVENT));
}

/** How the piece whose reach changed last is moving there; null when it did not say (its hearer's own time and ease). */
export function canvasCoveredMotion(): CanvasCoveredMotion | null {
  return coveredMotion;
}

/**
 * How much of this viewport's left edge is covered, in screen pixels: the
 * sidebar's reach past the viewport's own left edge, never more than half
 * the viewport (a narrow window keeps somewhere to put things).
 */
export function canvasCoveredLeft(viewport: Element | null | undefined): number {
  if (!viewport || coveredLeft <= 0) return 0;
  const reach = coveredLeft - viewport.getBoundingClientRect().left;
  return Math.max(0, Math.min(reach, viewport.clientWidth / 2));
}

/**
 * The sidebar card's own reach over this viewport, without the pages drawer
 * that may lie over the canvas beside it: what something centred on the
 * canvas keeps clear of (the empty canvas's home card), where clearing the
 * drawer too would squeeze it.
 */
export function canvasSidebarCoveredLeft(
  viewport: Element | null | undefined,
): number {
  const sidebar = reaches.get("sidebar") ?? 0;
  if (!viewport || sidebar <= 0) return 0;
  const reach = sidebar - viewport.getBoundingClientRect().left;
  return Math.max(0, Math.min(reach, viewport.clientWidth / 2));
}









export function canvasCoveredBottom(viewport: Element | null | undefined): number {
  const value = Number.parseFloat(viewport?.getAttribute("data-covered-bottom") || "0");
  return Number.isFinite(value) && value > 0 ? value : 0;
}

export function canvasCoveredTop(viewport: Element | null | undefined): number {
  const value = Number.parseFloat(viewport?.getAttribute("data-covered-top") || "0");
  return Number.isFinite(value) && value > 0 ? value : 0;
}
