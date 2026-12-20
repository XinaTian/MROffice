/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether a page left open across a release still works with the server.
 *
 * A new build alone is no reason to interrupt anyone: the page keeps working
 * and loads the new build at its next page change (WebBuildFreshnessGuard).
 * Only a change that breaks open pages asks them to reload now: raise
 * WEB_CLIENT_PROTOCOL when a build's pages need what an older server does not
 * have, and WEB_MIN_CLIENT_PROTOCOL (never above WEB_CLIENT_PROTOCOL) when
 * this build's server or its collaborators refuse what an older page sends --
 * a save, room or editor schema it no longer accepts. /web-build.json
 * publishes both; a page whose protocol is below the server's minimum shows
 * the reload notice. A save refused on an old build shows it as well, without
 * waiting for anyone to raise a number (lib/web-build.ts).
 */
// 2 (TRIAGE 51): the page reads a shape label the room created with the
// shape (an empty one flagged in its keyed list is no text). A server whose
// rooms create such labels (page_causal_crdt.py, MRAI_SHAPE_LABELS_FROM_CREATION)
// refuses the save of an older page's deck that holds one; raise the minimum
// to 2 with or before switching that on in production.


// reload at its next check (WebBuildFreshnessGuard's notice, its button
// handing the editors' drafts over first); nothing it sends is refused until
// the switch is on. Every desktop build in release (Classic 0.1.8 on) holds
// protocol 2, and the cloud shell loads the site's own build.
// 3 (PPTX reading row 1053): the page keeps a slide run's `scriptFaces` (the
// faces its East Asian / complex-script words draw from beside `fontFamily`,
// its Latin slot's). An older page drops the key from every run it sends
// back; the server takes it back from the stored page
// (`run_script_faces.restore_dropped_script_faces`), and the minimum is raised
// with it so an open older page is asked to reload instead of drawing those
// words in the Latin face until then.

// it does not know (a newer build's), keeps it there and sends it with its
// saves (document-page-causal-model withRoomOnlyDocumentAttributes); a page
// of protocol 3 and below refuses such a room outright, so the first edit of
// a page by a build that knew one more attribute closed it to every older
// open tab (documentDates, 83d11221b2d). The minimum stays 3 for now: this
// build writes no attribute a protocol 3 page does not know
// (collaborationDocumentAttrs ROOM_STATED_DOCUMENT_ATTRS;
// document-attributes-min-client.test.ts holds it to the frozen list).

// at least 7 days, together with MRAI_DOCX_DOCUMENT_DATES=1 on the API and a
// frozen list taken from the first protocol 4 build -- from then a new
// document attribute needs no switch and no minimum.

// picture standing in a list item's line -- types beside it, formats a range
// holding it, toggles a list on its line, drags it within or into a list line
// (documentShapeExtension's list filter and objectMove's drop no longer refuse
// it; window.__docsListItemInlineShapesOff restores the refusal). A page of
// protocol 4 and below refuses such an edit without a word. Nothing an older
// page sends changes, so the minimum stays as it is: a page whose structure
// holds one comes only from reading generation 579, which the API reads only


// WEB_MIN_CLIENT_PROTOCOL to 5 in the same release.

// build 2641fe6cfd4f): every page still allowed open carries a document
// attribute it does not know, so none is held back any more
// (ROOM_STATED_DOCUMENT_ATTRS is empty; the frozen list is 7631cbe3d29's).
// Protocol 5's own minimum waits for its seven days (above).

// `listDefinition` (bulletListExtension, document-canonical-null-attributes;


// attribute on bulletList, and a page opened from one before the first
// release holding 64f290d2b97 is still let in by minimum 4 (or 5): its
// y-prosemirror binding and its saves drop a node attribute it does not
// know -- protocol 4 keeps only unknown document attributes -- so a list it
// edits loses its definition and every later save reads the list as changed.
// Nothing an older page sends changes while reading 572 is off (the API
// states no bullet list definition then), so the minimum stays as it is. To


// WEB_MIN_CLIENT_PROTOCOL to 6 in the same release.

// `trackObjectInsertion` (documentCoverPage among OBJECT_INSERTION_NODE_KINDS:
// a cover put in with Track Changes on is one tracked insertion, Reject takes
// it out, Accept keeps it). A page of protocol 6 and below has no such
// attribute on documentCoverPage: its binding and its saves drop it, so a
// cover inserted with Track Changes on would lose its revision there. Nothing
// an older page sends changes while docx reading 591 is off
// (settings.docx_tracked_cover_insertions, default off: the API neither reads
// nor writes a cover's insertion), so the minimum stays as it is. To switch

// least 7 days, raise WEB_MIN_CLIENT_PROTOCOL to 7 in the same release (after
// the minimum 6 of reading 572).

// the page knows workbook readings 1430 and 1431. 1430 (gdi-digit-widths,

// the digit width Windows GDI measured (lib/spreadsheet/office-digit-gdi-
// widths.json), in the grid, the row/column commands, the Column Width
// dialog, AutoFit and CELL("width"). 1431 (function-name-space-intersects,

// intersection of a name and a range, as Excel does (#NAME? where the name is
// a function's), not as a call. A page of protocol 7 and below knows neither:
// opened on a page holding 1430 it sizes a column in the proportional digit
// and the server turns those pixels back by the GDI digit, so the width
// written to the file is not the characters typed (20 becomes about 18); on
// a page holding 1431 it calculates `name (range)` as a call and shows, and
// writes back, a value the page's own reading does not give. Nothing an older
// page sends changes while both readings are off (MRAI_XLSX_GDI_DIGIT_WIDTHS
// and MRAI_XLSX_FUNCTION_NAME_SPACE_INTERSECTS are read only as "1", and
// production sets neither: no import records either reading), so the

// protocol 8 has been live for at least 7 days, and after the minimum 7 of
// reading 591, raise WEB_MIN_CLIENT_PROTOCOL to 8 in the same release that
// turns both readings' code defaults on.
export const WEB_CLIENT_PROTOCOL = 8;
export const WEB_MIN_CLIENT_PROTOCOL = 4;
