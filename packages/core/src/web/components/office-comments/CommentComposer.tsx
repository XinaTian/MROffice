"use client";









/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useState } from "react";
import type { KeyboardEvent, ReactNode, RefObject } from "react";

import { Send, X } from "../office-ribbon/icons/houseIcons";

import { MentionTextarea, type CommentMentionsController } from "./CommentMentions";
import styles from "./OfficeCommentsPane.module.css";

/** The host's resolved classes (a pane's classNames over the shared ones); absent, the shared ones. */
export interface CommentComposerClasses {
  replyActions?: string;
  sendButton?: string;
  closeComposerButton?: string;
}

export interface CommentComposerProps {
  value: string;
  onChange: (value: string) => void;
  onSubmit: () => void;
  /** Esc and the box's ×; absent, Esc leaves the box (its draft kept) and no × is drawn. */
  onCancel?: () => void;
  cancelLabel?: string;
  mentions?: CommentMentionsController | null;
  placeholder: string;
  /** Cannot be written in now; the reason is the box's title and the send button's. */
  locked?: boolean;
  lockedReason?: string;
  sendLabel: string;
  /** The box's test id (and the send button's: `submitTestId`). */
  testId: string;
  submitTestId: string;
  maxLength?: number;
  inputRef?: RefObject<HTMLTextAreaElement | null>;
  /** Above the box (a notice about the anchor, a lock). */
  banner?: ReactNode;
  keyShortcuts?: string;
  /** The send button's control identity, for hosts that register it. */
  submitControl?: { controlId?: string; occurrenceId?: string; surface?: string };
  autoFocus?: boolean;
  /** Lets a host see keys first; return true when it handled one. */
  onKeyDownFirst?: (event: KeyboardEvent<HTMLTextAreaElement>) => boolean;
  /** Drawn on its own (not inside a thread's reply area): the box brings its own wrapper, with this test id. */
  standalone?: boolean;
  rootTestId?: string;
  classes?: CommentComposerClasses;
  /** Plain Enter posts (the 消息 / AI convention); by default Office's Ctrl/⌘+Enter posts and Enter is a new line
   *  (Word, Excel, PowerPoint: "Post comment or press Ctrl+Enter"; Enter alone does not post). */
  enterPosts?: boolean;
}

/** `window.__docsComposerKeepsLockedOff = true`: a box locked while typed into is disabled at once, as before (A/B). */
function composerKeepsLockedOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsComposerKeepsLockedOff?: boolean }).__docsComposerKeepsLockedOff === true;
}

export function CommentComposer({
  value,
  onChange,
  onSubmit,
  onCancel,
  cancelLabel,
  mentions = null,
  placeholder,
  locked = false,
  lockedReason,
  sendLabel,
  testId,
  submitTestId,
  maxLength,
  inputRef,
  banner,
  keyShortcuts,
  submitControl,
  autoFocus,
  onKeyDownFirst,
  standalone = false,
  rootTestId,
  classes,
  enterPosts = false,
}: CommentComposerProps) {
  const [composing, setComposing] = useState(false);
  // Locked while the box is being typed into (the document paused a moment:
  // its editor not editable while it is split into parts or read again), the
  // box stays the typist's: disabled, it lost the keyboard to the page, whose
  // hold took what was typed next and wrote it into the body at the caret
  
  // "editing paused, 10 characters kept"). Posting waits for the lock to go;
  // the words stay in the box. Unfocused, a locked box is disabled as before.
  const [focused, setFocused] = useState(false);
  const typingKept = locked && focused && !composerKeepsLockedOff();
  const handleKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (onKeyDownFirst?.(event)) return;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      if (onCancel) onCancel();
      else event.currentTarget.blur();
      return;
    }
    if (event.key !== "Enter" || event.altKey || event.shiftKey) return;
    const native = event.nativeEvent as globalThis.KeyboardEvent & { isComposing?: boolean; keyCode?: number };
    if (composing || native.isComposing || native.keyCode === 229) return;
    if (event.ctrlKey || event.metaKey || enterPosts) {
      event.preventDefault();
      if (!locked && value.trim()) onSubmit();
    }
  };
  const box = (
    <>
      {banner}
      <MentionTextarea
        mentions={mentions}
        ref={inputRef}
        rows={1}
        maxLength={maxLength}
        value={value}
        disabled={locked && !typingKept}
        title={locked ? lockedReason : undefined}
        placeholder={placeholder}
        aria-label={placeholder}
        aria-keyshortcuts={keyShortcuts ?? (enterPosts ? "Enter Control+Enter Meta+Enter Escape" : "Control+Enter Meta+Enter Escape")}
        autoFocus={autoFocus}
        data-testid={testId}
        onChange={(event) => onChange(event.target.value)}
        onKeyDown={handleKeyDown}
        onFocus={() => setFocused(true)}
        onBlur={() => setFocused(false)}
        onCompositionStart={() => setComposing(true)}
        onCompositionEnd={() => setComposing(false)}
      />
      <div className={classes?.replyActions ?? styles.replyActions}>
        <button
          type="button"
          className={classes?.sendButton ?? styles.sendButton}
          disabled={locked || !value.trim()}
          title={locked ? lockedReason : sendLabel}
          aria-label={sendLabel}
          // The words keep the focus while Post is pressed: in Safari a pressed button takes none, the box lost its
          // focus and its height under the pointer, and the click never came.
          onMouseDown={(event) => event.preventDefault()}
          onClick={onSubmit}
          data-control-id={submitControl?.controlId}
          data-control-occurrence-id={submitControl?.occurrenceId}
          data-control-surface={submitControl?.surface}
          data-testid={submitTestId}
        >
          <Send size={17} />
        </button>
        {onCancel && cancelLabel ? (
          <button
            type="button"
            className={classes?.closeComposerButton ?? styles.closeComposerButton}
            aria-label={cancelLabel}
            title={cancelLabel}
            onMouseDown={(event) => event.preventDefault()}
            onClick={onCancel}
            data-testid={`${testId}-cancel`}
          >
            <X size={18} />
          </button>
        ) : null}
      </div>
    </>
  );
  if (!standalone) return box;
  return (
    <div className={styles.standaloneComposer} data-testid={rootTestId ?? `${testId}-box`}>
      {box}
    </div>
  );
}
