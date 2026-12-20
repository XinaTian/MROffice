"use client";














/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useRef, useState } from "react";
import { useTranslations } from "../../../host/next-intl";

import WindowNotice from "./WindowNotice";
import windowNoticeStyles from "./DocumentIssueNotice.module.css";
import ConfirmDialog from "../ui/ConfirmDialog";
import { ToastAction } from "../ui/toast";
import { toast } from "../../hooks/use-toast";
import { markAutoRecoverDiscard, undoAutoRecoverDiscard, type AutoRecoverCopy } from "../../lib/autorecover-store";
import { pageInterfaceLocale } from "../../lib/i18n/content-locale";

export interface RecoveredCopyAction {
  /** The action's test id is `${testIdPrefix}-recovered-copy-${id}`. */
  readonly id: string;
  readonly label: string;
  readonly disabled?: boolean;
  /** Asked first: the dialog's words, for this copy. */
  readonly confirm?: (copy: AutoRecoverCopy, time: string) => {
    readonly title: string;
    readonly body: string;
    readonly confirmLabel: string;
  };
  readonly run: (copy: AutoRecoverCopy) => void;
}

export function recoveredCopyTime(copy: Pick<AutoRecoverCopy, "savedAt">): string {
  return new Date(copy.savedAt).toLocaleString(pageInterfaceLocale());
}

export default function RecoveredCopiesNotice({
  pageId,
  copies,
  testIdPrefix,
  actions,
  title,
  description,
  listTestId,
  undoableDiscard,
}: {
  pageId: string;
  copies: readonly AutoRecoverCopy[];
  testIdPrefix: string;
  /** In the order shown; the first is the recommended one. */
  actions: readonly RecoveredCopyAction[];
  /** The notice's title, when the copies are not an earlier opening's. */
  title?: string;
  /** The notice's body, when the editor's choices differ from Restore / Delete. */
  description?: string;
  /** The list's own test id (the Docs window's tests name it). */
  listTestId?: string;
  /**
   * Opt-in: the action with this id discards the copy undoably. The copy
   * leaves the list at once and the action runs only when the undo offered
   * for it (`seconds`, at least 10; held while the pointer rests on it) is
   * over; until then the copy is marked as discarded in this browser
   * (markAutoRecoverDiscard), so a tab closed meanwhile leaves it, listed
   * again at the next opening. Without it, every action runs at once (as before).
   */
  undoableDiscard?: { readonly actionId: string; readonly seconds?: number };
}) {
  const t = useTranslations("console-notebooks");
  const [asking, setAsking] = useState<{ copy: AutoRecoverCopy; action: RecoveredCopyAction } | null>(null);
  const [discarding, setDiscarding] = useState<ReadonlySet<string>>(() => new Set());
  const discardingRef = useRef(new Map<string, { undone: boolean; dismiss: () => void }>());
  const runAction = (copy: AutoRecoverCopy, action: RecoveredCopyAction) => {
    if (!undoableDiscard || action.id !== undoableDiscard.actionId) {
      action.run(copy);
      return;
    }
    const ms = Math.max(10, undoableDiscard.seconds ?? 10) * 1000;
    markAutoRecoverDiscard(pageId, copy.slot, Date.now() + ms);
    setDiscarding((current) => new Set(current).add(copy.slot));
    const state = { undone: false, dismiss: () => undefined as void };
    discardingRef.current.set(copy.slot, state);
    const undo = () => {
      state.undone = true;
      undoAutoRecoverDiscard(pageId, copy.slot);
      discardingRef.current.delete(copy.slot);
      setDiscarding((current) => {
        const next = new Set(current);
        next.delete(copy.slot);
        return next;
      });
    };
    const shown = toast({
      title: t("pages.recoveredCopy.discarded", { time: recoveredCopyTime(copy) }),
      description: t("pages.recoveredCopy.discardedBody"),
      duration: ms,
      action: (
        <ToastAction altText={t("pages.recoveredCopy.undo")} data-testid={`${testIdPrefix}-recovered-copy-undo`} onClick={undo}>
          {t("pages.recoveredCopy.undo")}
        </ToastAction>
      ),
      onOpenChange: (open: boolean) => {
        if (open || state.undone) return;
        discardingRef.current.delete(copy.slot);
        action.run(copy);
      },
    });
    state.dismiss = shown.dismiss;
  };
  const shownCopies = copies.filter((copy) => !discarding.has(copy.slot));
  if (shownCopies.length === 0) return null;
  const words = asking?.action.confirm?.(asking.copy, recoveredCopyTime(asking.copy)) ?? null;
  return (
    <WindowNotice
      title={title ?? t("pages.recoveredCopy.title")}
      label={title ?? t("pages.recoveredCopy.title")}
      description={description ?? t("pages.recoveredCopy.body")}
      scopeKey={`${pageId}:recovered-copy:${shownCopies.map((copy) => copy.slot).join(",")}`}
      autoOpen
      passive
      testId={`${testIdPrefix}-recovered-copy-notice`}
    >
      <ul className={windowNoticeStyles.list} {...(listTestId ? { "data-testid": listTestId } : {})}>
        {shownCopies.map((copy) => (
          <li key={copy.slot} data-testid={`${testIdPrefix}-recovered-copy`} data-slot={copy.slot} className={windowNoticeStyles.issue}>
            <p>{t("pages.recoveredCopy.savedAt", { time: recoveredCopyTime(copy) })}</p>
            {actions.map((action) => (
              <button
                key={action.id}
                type="button"
                className={windowNoticeStyles.action}
                data-testid={`${testIdPrefix}-recovered-copy-${action.id}`}
                disabled={action.disabled}
                onClick={() => (action.confirm ? setAsking({ copy, action }) : runAction(copy, action))}
              >
                {action.label}
              </button>
            ))}
          </li>
        ))}
      </ul>
      {asking && words ? (
        <ConfirmDialog
          open
          title={words.title}
          body={words.body}
          confirmLabel={words.confirmLabel}
          confirmVariant="destructive"
          autoFocusConfirm={false}
          onConfirm={() => {
            const { copy, action } = asking;
            setAsking(null);
            runAction(copy, action);
          }}
          onCancel={() => setAsking(null)}
        />
      ) : null}
    </WindowNotice>
  );
}
