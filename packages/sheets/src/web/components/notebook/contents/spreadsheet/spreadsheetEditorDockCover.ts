/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  NO_OFFICE_TASK_PANE_COVER,
  officeTaskPaneCoverOf,
  type OfficeTaskPaneCover,
} from "@mrnote/core/web/components/office-ribbon/officeTaskPaneOverlay.ts";

















export const EDITOR_EXTENSIONS_HOST_SELECTOR = ".mr-editor-extensions-host";
export const FLOATING_EDITOR_DOCK_RAIL_SELECTOR =
  ':scope > [data-testid="editor-extensions-dock"]:not([data-rail-in-titlebar]) [role="toolbar"]';

/** What the floating dock rail covers of `viewport` now (CSS px). */
export function measureEditorDockRailCover(
  viewport: HTMLElement,
): OfficeTaskPaneCover {
  const host = viewport.closest(EDITOR_EXTENSIONS_HOST_SELECTOR);
  if (!host) return NO_OFFICE_TASK_PANE_COVER;
  const rail = host.querySelector<HTMLElement>(FLOATING_EDITOR_DOCK_RAIL_SELECTOR);
  if (!rail || rail.getClientRects().length === 0) return NO_OFFICE_TASK_PANE_COVER;
  const rect = viewport.getBoundingClientRect();
  const scale = viewport.offsetWidth > 0 ? rect.width / viewport.offsetWidth : 1;
  return officeTaskPaneCoverOf(
    rect,
    [{ edge: "right", box: rail.getBoundingClientRect() }],
    scale,
  );
}

/** Each edge covered as far as the farther-reaching of the two. */
export function widestCover(
  a: OfficeTaskPaneCover,
  b: OfficeTaskPaneCover,
): OfficeTaskPaneCover {
  if (b.left <= a.left && b.right <= a.right) return a;
  return { left: Math.max(a.left, b.left), right: Math.max(a.right, b.right) };
}
