/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface PdfOwnVersionReask {
  readonly key: string;
  readonly since: number;
  /** When the reader was last told the version is being read in. */
  readonly saidAt: number;
  refetched: boolean;
  over: boolean;
  /** The reader pressed on a page since this asking began. */
  readonly superseded: () => boolean;
}

/** The version is asked for from the server again (its ticket may have
 * failed), and the line is let go with a word, this long after the press. */
export const PDF_OWN_VERSION_REFETCH_MS = 15_000;
export const PDF_OWN_VERSION_GIVE_UP_MS = 30_000;
const SAID_AGAIN_MS = 60_000;

export type PdfOwnVersionReaskStep =
  | Readonly<{ step: "start"; say: boolean }>
  | Readonly<{ step: "wait" | "refetch" | "give-up" }>;

/** What a refusal of the line `key` at `now` asks for; `reask` is the asking
 * under way, if any. */
export function pdfOwnVersionReaskStep(reask: PdfOwnVersionReask | null, key: string, now: number): PdfOwnVersionReaskStep {
  if (!reask || reask.key !== key || reask.over || reask.superseded()) {
    return { step: "start", say: !(reask?.key === key && now - reask.saidAt < SAID_AGAIN_MS) };
  }
  const waited = now - reask.since;
  if (waited >= PDF_OWN_VERSION_GIVE_UP_MS) return { step: "give-up" };
  return { step: waited >= PDF_OWN_VERSION_REFETCH_MS && !reask.refetched ? "refetch" : "wait" };
}
