/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export function powerPointTextShadowScale(sizePt: number): number {
  return Number.isFinite(sizePt) && sizePt > 0 ? 0.975 * (sizePt / 72) ** 0.702 : 1;
}
