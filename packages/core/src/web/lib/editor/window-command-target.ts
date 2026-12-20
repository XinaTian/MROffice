/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
const FRAME_SELECTOR = ".wm-window";
const FOCUSED_FRAME_CLASS = "wm-window--focused";

const surfaces = new Set<Element>();

/** A document surface that takes window-wide commands: registered while it is mounted (the returned call ends it). */
export function registerCommandSurface(surface: Element): () => void {
  surfaces.add(surface);
  return () => {
    surfaces.delete(surface);
  };
}

/** The window a surface is in: its window frame, else its editor's wrapper, else the page. */
function frameOf(surface: Element): Element {
  return surface.closest(FRAME_SELECTOR) ?? surface.closest(".note-editor-wrapper") ?? surface.ownerDocument.body ?? surface;
}

function openerOf(event: Event): Element | null {
  const detail = (event as CustomEvent<unknown>).detail;
  if (!detail || typeof detail !== "object") return null;
  const opener = (detail as { opener?: unknown }).opener;
  return opener instanceof Element && opener.isConnected ? opener : null;
}

/** Whether the window-wide command `event` is for `surface` (see above). */
export function windowCommandIsFor(event: Event, surface: Element | null | undefined): boolean {
  if (!surface || !surface.isConnected) return false;
  const frame = frameOf(surface);
  const opener = openerOf(event);
  if (opener) {
    if (frame.contains(opener)) return true;
    // Sent from another document's window: not this one's.
    const openerFrame = opener.closest(FRAME_SELECTOR);
    if (openerFrame && openerFrame !== frame) return false;
    // A menu portalled out of every window: the window in front decides.
  }
  const doc = surface.ownerDocument;
  const frames = doc.querySelectorAll(`${FRAME_SELECTOR}.${FOCUSED_FRAME_CLASS}`);
  if (frames.length > 0) return [...frames].some((focused) => focused === frame);
  const active = doc.activeElement;
  if (active && active !== doc.body && active !== doc.documentElement) {
    if (frame.contains(active)) return true;
    // The keyboard in another document's window.
    const activeFrame = active.closest(FRAME_SELECTOR);
    if (activeFrame && activeFrame !== frame) return false;
  }
  // One document open in the page: its surface, or a layer of its window (the headers' and footers').
  const open = [...surfaces].filter((element) => element.isConnected && element.ownerDocument === doc);
  return open.length === 1 && (open[0] === surface || frameOf(open[0]) === frame);
}

/** `listener`, called only for the commands that are for the surface `surfaceOf()` gives at the time. */
export function forOwnWindow<E extends Event>(surfaceOf: () => Element | null | undefined, listener: (event: E) => void): (event: E) => void {
  return (event: E) => {
    if (windowCommandIsFor(event, surfaceOf())) listener(event);
  };
}
