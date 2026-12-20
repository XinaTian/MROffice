"use client";
/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useState, type RefObject } from "react";
import WindowNotice from "@mrnote/core/web/components/notebook/WindowNotice.tsx";
import windowNoticeStyles from "@mrnote/core/web/components/notebook/DocumentIssueNotice.module.css";
import { RotateCw } from "@mrnote/core/web/components/office-ribbon/icons/houseIcons.tsx";
import { useTranslations } from "@mrnote/core/host/next-intl.tsx";
import { SpreadsheetFontRepair } from "@mrnote/sheets/web/components/notebook/contents/spreadsheet/SpreadsheetFontRepair.tsx";
import type { OfficeFontFace } from "@mrnote/core/web/components/office-ribbon/officeFontFace.ts";
import { notifyDocumentDisplayFontBindings, type DocumentDisplayFontNeed } from "@mrnote/core/web/components/console/editor/native-document/documentDisplayFonts.ts";
import { documentFontPlanRecoveryOff } from "./printReadiness";

const RETRY_CONTROL = '[data-testid="document-display-font-retry"]';
const CLIPS = /hidden|clip|auto|scroll/;

export function DocumentDisplayFontRepair({pageId, version, needs, enabled, ready = true, onRetry, failure}: {
  pageId: string; version: number; needs: readonly DocumentDisplayFontNeed[]; enabled: boolean; ready?: boolean; onRetry?: () => void; failure?: string;
}) {
  const t = useTranslations("console-notebooks");
  const scopeKey = `${pageId}:${version}`;
  const apply = useCallback((face: OfficeFontFace, sourceScope: string) => {
    if (!enabled || !ready || sourceScope !== scopeKey || !face.asset) return false;
    notifyDocumentDisplayFontBindings(pageId);
    return true;
  }, [enabled, ready, pageId, scopeKey]);
  if (!needs.length) return null;
  if (!ready && onRetry) {
    const label = t("document.displayFont.retry");
    return <button type="button" className="office-ribbon-control" data-testid="document-display-font-retry"
      data-font-failure={failure} disabled={!enabled && documentFontPlanRecoveryOff()}
      onClick={() => {if (enabled || !documentFontPlanRecoveryOff()) onRetry();}}
      aria-label={label} title={t("document.displayFont.retryHint")}
      style={{width:28,minWidth:28,padding:4}}><RotateCw size={16} aria-hidden="true"/></button>;
  }
  return <SpreadsheetFontRepair pageId={pageId} scopeKey={scopeKey} needs={needs} partialStyles disabled={!enabled || !ready}
    disabledReason={t("document.displayFont.disabledReason")}
    onApply={apply} testId="document-display-font-repair" copy={{
      action: t("document.displayFont.action"),
      title: t("document.displayFont.title"),
      description: t("document.displayFont.description"),
      apply: t("document.displayFont.apply"),
      failure: t("document.displayFont.failure"),
    }}/>;
}





function retryControlReachable(anchor: HTMLElement): boolean {
  const scope = anchor.closest(".wm-window") ?? anchor.ownerDocument;
  const control = scope.querySelector<HTMLButtonElement>(RETRY_CONTROL);
  if (!control || control.disabled) return false;
  const visible = (control as HTMLElement & { checkVisibility?: (options?: object) => boolean })
    .checkVisibility?.({ visibilityProperty: true, opacityProperty: true });
  if (visible === false) return false;
  const box = control.getBoundingClientRect();
  if (box.width < 1 || box.height < 1) return false;
  const view = control.ownerDocument.defaultView;
  let left = 0, top = 0, right = view?.innerWidth ?? 0, bottom = view?.innerHeight ?? 0;
  for (let node = control.parentElement; node && view; node = node.parentElement) {
    const style = view.getComputedStyle(node);
    if (!CLIPS.test(style.overflowX) && !CLIPS.test(style.overflowY)) continue;
    const clip = node.getBoundingClientRect();
    left = Math.max(left, clip.left); top = Math.max(top, clip.top);
    right = Math.min(right, clip.right); bottom = Math.min(bottom, clip.bottom);
  }
  const x = box.left + box.width / 2, y = box.top + box.height / 2;
  return x > left && x < right && y > top && y < bottom;
}

/** The same retry, in the window's notice area, when the plan is still
 * unavailable after its automatic retries and the title bar's control
 * cannot be reached at this width (or is not drawn). */
export function DocumentDisplayFontRetryNotice({pageId, anchor, onRetry}: {
  pageId: string; anchor: RefObject<HTMLElement | null>; onRetry?: () => void;
}) {
  const t = useTranslations("console-notebooks");
  const [reachable, setReachable] = useState(true);
  const watching = Boolean(onRetry) && !documentFontPlanRecoveryOff();
  useEffect(() => {
    if (!watching) return;
    const view = anchor.current?.ownerDocument.defaultView;
    const check = () => { const node = anchor.current; if (node?.isConnected) setReachable(retryControlReachable(node)); };
    check();
    // The window's width, the ribbon's tab and the title bar's other
    // controls all move it; a second is soon enough for a notice.
    const timer = view?.setInterval(check, 1000);
    view?.addEventListener("resize", check);
    return () => { if (timer !== undefined) view?.clearInterval(timer); view?.removeEventListener("resize", check); };
  }, [anchor, watching]);
  if (!watching || reachable || !onRetry) return null;
  const label = t("document.displayFont.retry");
  return (
    <WindowNotice passive title={t("document.displayFont.retryHint")} label={label}
      scopeKey={`${pageId}:display-font-retry`} autoOpen testId="document-display-font-retry-notice">
      <button type="button" className={windowNoticeStyles.action} data-testid="document-display-font-retry-notice-action"
        onClick={onRetry}>{label}</button>
    </WindowNotice>
  );
}
