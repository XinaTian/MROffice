/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** Where a copy of the words stands: the words' element, what holds it, and the text box its insets are of. */
export interface OfficeTextCopyPlace {
  readonly source: HTMLElement;
  readonly host: HTMLElement;
  readonly frame: HTMLElement;
  readonly insetsFromPadding: true;
}

export function officeTextCopyPlace(marker: HTMLElement | null): OfficeTextCopyPlace | null {
  // The nearest ancestor that has a box (a `display: contents` wrapper --
  // a WordArt paint scope -- is part of its parent's box).
  let source = marker?.parentElement ?? null;
  while (source && source.ownerDocument.defaultView?.getComputedStyle(source).display === "contents") {
    source = source.parentElement;
  }
  const host = source?.parentElement;
  if (!source || !host) return null;
  // The text box is the frame when the words are shrink-wrapped inside its
  // padding (the show, the thumbnails), the words' element otherwise.
  const hostStyle = host.ownerDocument.defaultView?.getComputedStyle(host);
  const hostInner =
    host.clientHeight -
    (Number.parseFloat(hostStyle?.paddingTop ?? "") || 0) -
    (Number.parseFloat(hostStyle?.paddingBottom ?? "") || 0);
  const shrinkWrapped = hostInner > source.offsetHeight + 1;
  return { source, host, frame: shrinkWrapped ? host : source, insetsFromPadding: true };
}
