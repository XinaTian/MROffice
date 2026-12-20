/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** Dispatched (detail `{ pageId }`) a few seconds before a write verdict kept
 * while it cannot be read ends (page-writable PAGE_VERDICT_KEPT_MS): what is
 * typed and not on the server yet is put on the device now, before the window
 * takes no more. */
export const PAGE_VERDICT_ENDING_EVENT = "mrn:page-verdict-ending";
