"use client";



















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  type KeyboardEvent as ReactKeyboardEvent,
  useCallback,
  useEffect,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { keptNewCommentLayerStore } from "./newCommentLayerKept";
import { guardNewCommentStrayKeys } from "./newCommentStrayKeys";
import { useTranslations } from "../../../../host/next-intl";
import type { Editor } from "@tiptap/react";
import { TextSelection, type Transaction } from "@tiptap/pm/state";
import { ySyncPluginKey } from "@tiptap/y-tiptap";

import { CommentComposer } from "../../office-comments/CommentComposer";
import { useCommentMentions } from "../../office-comments/CommentMentions";
import { useSelfCollabIdentity } from "../../../lib/collab/self-identity";
import { documentWordRangeAt } from "../../../lib/document-word-at";

import {
  commentDraftAnchorAt,
  commentDraftAnchorFromRefsExact,
  commentDraftAnchorIntact,
  commentDraftAnchorRefs,
  mapCommentDraftAnchor,
  type CommentDraftAnchor,
  type CommentDraftAnchorRefs,
} from "./native-document/commentDraftAnchor";
import { commentsWritable } from "./native-document/commentOnlyLane";
import { getCommentThreads } from "./native-document/commentExtension";
import { COMMENT_REACTION_PROVIDER, materializeCommentIds, sanitizeCommentActorId } from "./native-document/comments";

/** `window.__docsNewCommentStandingBoxFocusOff = true`: the box takes the keyboard on any opening once a focus was ever
 * asked for one (also the pane's standing box), as before. */
function standingBoxFocusOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentStandingBoxFocusOff?: boolean }).__docsNewCommentStandingBoxFocusOff === true;
}

/** A Ctrl+Enter the page cannot take yet is waited for this long, then said as not posted. */
export const NEW_COMMENT_POST_WAIT_MS = 30_000;

export type NewCommentLayerState = Readonly<{
  open: boolean;
  draft: string;
  /** The text the comment is on (positions of the editor's document now), null while it is not found there. */
  anchor: CommentDraftAnchor | null;
  /** The editor whose document `anchor`'s positions are of: in another one
   * (the view put in anew) they name other text, and only `refs` finds it. */
  anchorOf: Editor | null;
  /** The same, named by its blocks: what finds it again in a view put in anew. */
  refs: CommentDraftAnchorRefs | null;
  /** The comment was started on a text (New Comment); false: it goes on the selection at posting. */
  anchored: boolean;
  /** The author's caret in that text (from its start) when the comment was started. */
  caret: number | null;
  /** Ctrl+Enter given while the page could not be written: since when. */
  waitingSince: number | null;
  /** That wait ran out: not posted, the text kept. */
  late: boolean;
  /** The text the comment was started on is gone. */
  anchorChanged: boolean;
  /** Changes with each request for the keyboard. */
  focusTick: number;
  /** The box was opened for the author to type in (New Comment), or the author has entered it since; false: opened
   * without the keyboard (the pane's standing box on a page with no comment), which never takes the keyboard by itself. */
  takesKeyboard: boolean;
}>;

const CLOSED: NewCommentLayerState = {
  open: false, draft: "", anchor: null, anchorOf: null, refs: null, anchored: false, caret: null,
  waitingSince: null, late: false, anchorChanged: false, focusTick: 0, takesKeyboard: false,
};

export type NewCommentLayerStore = {
  read: () => NewCommentLayerState;
  subscribe: (listener: () => void) => () => void;
  set: (patch: Partial<NewCommentLayerState>) => void;
  /** New Comment: the box opens on the selection or the word at the caret of `editor`, as Word anchors it then. */
  open: (editor: Editor | null, options?: { focus?: boolean; anchor?: boolean }) => void;
  /** The pane closed by its reader: the box goes, its text stays for the next opening. */
  hide: () => void;
  /** The pane's place for the box (null: no pane). */
  slot: HTMLElement | null;
  setSlot: (slot: HTMLElement | null) => void;
  /** The pane's hearing of a comment posted (its thread's id). */
  onPosted: ((threadId: string | null) => void) | null;
  /** The toolbar's New Comment request last answered: a pane mounted again does not answer it twice. */
  lastRequestId: number;
};

export function createNewCommentLayerStore(): NewCommentLayerStore {
  let state = CLOSED;
  const listeners = new Set<() => void>();
  const store: NewCommentLayerStore = {
    read: () => state,
    subscribe: (listener) => {
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    set: (patch) => {
      state = { ...state, ...patch };
      for (const listener of [...listeners]) listener();
    },
    open: (editor, options) => {
      const anchor = options?.anchor === false || !editor || editor.isDestroyed ? null : commentDraftAnchorAt(editor.state);
      const taken = options?.anchor !== false && editor && !editor.isDestroyed;
      store.set({
        open: true,
        ...(taken ? {
          anchor,
          anchorOf: editor,
          refs: anchor ? commentDraftAnchorRefs(editor.state.doc, anchor) : null,
          anchored: anchor !== null,
          caret: anchor ? Math.max(0, Math.min(editor.state.selection.head - anchor.from, anchor.to - anchor.from)) : null,
          anchorChanged: false, waitingSince: null, late: false,
        } : {}),
        focusTick: options?.focus === false ? state.focusTick : state.focusTick + 1,
        takesKeyboard: options?.focus === false ? state.open && state.takesKeyboard : true,
      });
    },
    hide: () => {
      store.lastRequestId = 0;
      store.set({ open: false, waitingSince: null, late: false });
    },
    lastRequestId: 0,
    slot: null,
    setSlot: (slot) => {
      if (store.slot === slot) return;
      store.slot = slot;
      for (const listener of [...listeners]) listener();
    },
    onPosted: null,
  };
  return store;
}











export function newCommentLayerStoreFor(windowId: string | null | undefined, pageId: string | null | undefined): NewCommentLayerStore {
  const off = typeof window !== "undefined" &&
    (window as Window & { __docsNewCommentLayerKeptOff?: boolean }).__docsNewCommentLayerKeptOff === true;
  if (off || !windowId || !pageId) return createNewCommentLayerStore();
  return keptNewCommentLayerStore(windowId, pageId, createNewCommentLayerStore);
}

function targetMissing(editor: Editor): boolean {
  const selection = editor.state.selection;
  if (!selection.empty) return false;
  return documentWordRangeAt(selection.$from) === null;
}

// Posted or put away, the box gives the keyboard back to the page, the caret

// three words typed after posting were nowhere).
function caretBackToPage(editor: Editor | null, anchor: CommentDraftAnchor | null, caret: number | null): void {
  if (!editor || !anchor) return;
  const at = anchor.from + (caret ?? anchor.to - anchor.from);
  window.setTimeout(() => {
    if (editor.isDestroyed || !editor.isEditable) return;
    const { state, view } = editor;
    const pos = Math.max(0, Math.min(at, state.doc.content.size));
    try {
      view.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(pos))).setMeta("addToHistory", false));
      view.focus();
    } catch {
      // a view not ready to take it: the keyboard stays where it is
    }
  }, 0);
}

type Props = {
  store: NewCommentLayerStore;
  /** The page's editor while its document is shown and whole enough to comment; null under the loading card. */
  editor: Editor | null;
  pageId: string | null;
  /** The name stamped on what this reader writes. */
  author?: string | null;
};

// Nothing of the box is mounted (nor its hooks run: the mentions, the
// reader's identity) while no comment is being written; from its opening to
// the comment posted or put away it is one component, so one textarea.
export default function DocumentNewCommentLayer(props: Props) {
  const open = useSyncExternalStore(props.store.subscribe, () => props.store.read().open, () => false);
  return open ? <OpenNewCommentLayer {...props} /> : null;
}

function OpenNewCommentLayer({ store, editor, pageId, author }: Props) {
  const t = useTranslations("console-notebooks");
  const state = useSyncExternalStore(store.subscribe, store.read, store.read);
  const selfIdentity = useSelfCollabIdentity();
  const actor = selfIdentity.id
    ? { id: selfIdentity.id, name: selfIdentity.name || author || t("comments.anonymous") }
    : null;
  const actorId = sanitizeCommentActorId(actor?.id);
  const mentions = useCommentMentions({ pageId, self: actor });
  const inputRef = useRef<HTMLTextAreaElement | null>(null);
  const boxRef = useRef<HTMLDivElement | null>(null);
  const editorRef = useRef<Editor | null>(editor);
  editorRef.current = editor;
  const postRef = useRef<{ author: string | null; actorId: string | null; mentions: typeof mentions }>({ author: null, actorId: null, mentions });
  postRef.current = { author: author ?? actor?.name ?? null, actorId: actorId ?? null, mentions };
  const [selectionEmpty, setSelectionEmpty] = useState(false);
  const [parkedAway, setParkedAway] = useState(false);

  // The anchor follows the editor's edits; a view put in anew is asked for
  // the anchor's own blocks, then and as it fills in.
  useEffect(() => {
    if (!editor || editor.isDestroyed || !state.open) return undefined;
    const find = () => {
      const now = store.read();
      if (!now.anchored) return;
      // Positions taken in another editor say nothing of this one's document,
      // whatever text happens to stand at them: only the blocks do.
      const same = now.anchorOf === editor;
      if (same && now.anchor && commentDraftAnchorIntact(editor.state.doc, now.anchor)) return;
      const found = now.refs ? commentDraftAnchorFromRefsExact(editor.state.doc, now.refs) : null;
      if (found || now.anchor || !same) store.set({ anchor: found, anchorOf: editor });
    };
    find();
    const look = () => setSelectionEmpty(targetMissing(editor));
    look();
    const follow = ({ transaction }: { transaction: Transaction }) => {
      const now = store.read();
      if (!transaction.docChanged || !now.anchored) return;
      if (now.anchor) {
        const change = transaction.getMeta(ySyncPluginKey) as { isChangeOrigin?: boolean } | undefined;
        const mapped = mapCommentDraftAnchor(now.anchor, transaction, Boolean(change?.isChangeOrigin));
        if (mapped) {
          store.set({ anchor: mapped, refs: commentDraftAnchorRefs(transaction.doc, mapped) ?? now.refs });
          return;
        }
        store.set({ anchor: null });
      }
      find();
    };
    editor.on("transaction", follow);
    editor.on("selectionUpdate", look);
    return () => {
      editor.off("transaction", follow);
      editor.off("selectionUpdate", look);
    };
  }, [editor, state.open, store]);

  /** Posts now if the page can take it: "posted", or why not. */
  const tryPost = useCallback((): "posted" | "empty" | "wait" | "changed" | "refused" => {
    const now = store.read();
    const live = editorRef.current;
    if (!now.draft.trim()) return "empty";
    if (!live || live.isDestroyed || !commentsWritable(live)) return "wait";
    let anchor = now.anchor;
    if (now.anchored) {
      if (now.anchorOf !== live || !anchor || !commentDraftAnchorIntact(live.state.doc, anchor)) {
        anchor = now.refs ? commentDraftAnchorFromRefsExact(live.state.doc, now.refs) : null;
      }
      if (!anchor) return "changed";
    }
    const { author: name, actorId: id, mentions: told } = postRef.current;
    const ok = live.commands.addComment(now.draft, name, id, id ? COMMENT_REACTION_PROVIDER : null,
      anchor ? { from: anchor.from, to: anchor.to } : null);
    if (!ok) return "refused";
    const posted = materializeCommentIds(getCommentThreads(live.state)).at(-1);
    if (posted) told?.notifyPosted({ threadRef: posted.id, messageRef: posted.comments[0]?.id, text: now.draft });
    const caret = now.caret;
    store.set({ ...CLOSED, focusTick: now.focusTick });
    store.onPosted?.(posted?.id ?? null);
    caretBackToPage(live, anchor, caret);
    return "posted";
  }, [store]);

  const submit = useCallback(() => {
    const result = tryPost();
    if (result === "wait") store.set({ waitingSince: Date.now(), late: false, anchorChanged: false });
    else if (result === "changed") store.set({ anchorChanged: true, waitingSince: null });
  }, [store, tryPost]);

  // A Ctrl+Enter the page could not take: posted as soon as it can, said as
  // not posted once NEW_COMMENT_POST_WAIT_MS have gone (the text stays).
  useEffect(() => {
    if (state.waitingSince === null) return undefined;
    const since = state.waitingSince;
    const timer = window.setInterval(() => {
      const result = tryPost();
      if (result === "posted") return;
      if (result === "empty") { store.set({ waitingSince: null }); return; }
      if (Date.now() - since >= NEW_COMMENT_POST_WAIT_MS) {
        store.set({ waitingSince: null, late: true, anchorChanged: result === "changed" });
      }
    }, 250);
    return () => window.clearInterval(timer);
  }, [state.waitingSince, store, tryPost]);

  const putAway = useCallback(() => {
    const now = store.read();
    store.set({ ...CLOSED, focusTick: now.focusTick });
    // (an anchor not followed into a view put in anew is looked for by its blocks once more)
    const live = editorRef.current;
    const anchor = (now.anchorOf === live ? now.anchor : null) ?? (live && !live.isDestroyed && now.anchored && now.refs
      ? commentDraftAnchorFromRefsExact(live.state.doc, now.refs) : null);
    caretBackToPage(live, anchor, now.caret);
  }, [store]);

  // The box lost the keyboard and its author did not take it away: what is typed next is the comment's, not the page's.
  useEffect(() => {
    const box = boxRef.current;
    if (!state.open || !box) return undefined;
    const windowId = box.closest<HTMLElement>(".wm-window[data-window-id]")?.dataset.windowId ?? null;
    // Armed once the box has had the keyboard: the author's box is focused as it opens; the pane's standing box, opened with
    // focus:false, only when the author enters it.
    // A box holding the author's text was used already.
    return guardNewCommentStrayKeys(box, pageId, windowId, () => store.read().open, { armedAtStart: store.read().draft !== "" });
  }, [state.open, pageId, store]);

  // The keyboard goes to the box when asked (New Comment), and again when the box is put in anew (the page read again)
  // while it is the author's. Not to the pane's standing box, opened without the keyboard: the focus asked for an earlier
  // box (its tick, kept through Escape or posting) took the keyboard into it as the pane opened it again, and the
  
  // keyboard, the 10 words typed next in it). `window.__docsNewCommentStandingBoxFocusOff = true`: as before.
  const focusAsked = state.takesKeyboard || standingBoxFocusOff();
  useEffect(() => {
    if (!state.open || state.focusTick === 0 || !focusAsked) return undefined;
    const timer = window.setTimeout(() => inputRef.current?.focus(), 0);
    return () => window.clearTimeout(timer);
  }, [state.focusTick, state.open, focusAsked]);

  // Over the pane's place for it; in the window's top right corner while no
  // pane is there (the page read again). Placed by the frame: the pane comes,
  // goes and moves with the window's layout, not with anything said here.
  useEffect(() => {
    if (!state.open) return undefined;
    let frame = 0;
    let last = "";
    const place = () => {
      frame = window.requestAnimationFrame(place);
      const box = boxRef.current;
      if (!box) return;
      const host = (box.offsetParent as HTMLElement | null) ?? document.body;
      const hostRect = host.getBoundingClientRect();
      const scaleX = host.offsetWidth > 0 && hostRect.width > 0 ? hostRect.width / host.offsetWidth : 1;
      const scaleY = host.offsetHeight > 0 && hostRect.height > 0 ? hostRect.height / host.offsetHeight : 1;
      const slot = store.slot && store.slot.isConnected ? store.slot : null;
      const slotRect = slot ? slot.getBoundingClientRect() : null;
      const over = slotRect !== null && slotRect.width > 0;
      const next = over && slotRect
        ? `slot|${Math.round((slotRect.left - hostRect.left) / scaleX - host.clientLeft)}|${Math.round((slotRect.top - hostRect.top) / scaleY - host.clientTop)}|${Math.round(slotRect.width / scaleX)}`
        : "away";
      if (slot && over) {
        const height = `${box.offsetHeight}px`;
        if (slot.style.height !== height) slot.style.height = height;
      }
      if (next === last) return;
      last = next;
      if (over) {
        const [, left, top, width] = next.split("|");
        box.style.left = `${left}px`;
        box.style.top = `${top}px`;
        box.style.right = "auto";
        box.style.width = `${width}px`;
      } else {
        box.style.left = "auto";
        box.style.top = "8px";
        box.style.right = "8px";
        box.style.width = "320px";
      }
      box.dataset.place = over ? "pane" : "away";
      setParkedAway(!over);
    };
    frame = window.requestAnimationFrame(place);
    return () => window.cancelAnimationFrame(frame);
  }, [state.open, store]);

  if (!state.open) return null;
  const waiting = state.waitingSince !== null;
  // With no pane to stand in, an empty box nobody is typing in is not shown.
  const idleAway = parkedAway && !state.draft && !waiting && !state.late &&
    (typeof document === "undefined" || document.activeElement !== inputRef.current);
  const handleKeys = (event: ReactKeyboardEvent<HTMLTextAreaElement>): boolean => {
    const native = event.nativeEvent as KeyboardEvent & { isComposing?: boolean; keyCode?: number };
    if (event.defaultPrevented || native.isComposing || native.keyCode === 229) return false;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      putAway();
      return true;
    }
    if (event.key === "Enter" && (event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey) {
      event.preventDefault();
      event.stopPropagation();
      submit();
      return true;
    }
    return false;
  };
  const nothingToCommentOn = !state.anchored && editor !== null && selectionEmpty;
  return (
    <div
      ref={boxRef}
      onFocusCapture={() => { if (!store.read().takesKeyboard) store.set({ takesKeyboard: true }); }}
      className="document-new-comment-layer"
      data-testid="document-new-comment-layer"
      data-waiting={waiting ? "true" : undefined}
      style={{ position: "absolute", zIndex: 60, display: idleAway ? "none" : undefined,
        ...(parkedAway ? { background: "var(--office-surface, #fff)", boxShadow: "0 2px 12px rgba(0, 0, 0, 0.22)", borderRadius: 6 } : {}) }}
    >
      <div className="comments-panel-composer">
        <CommentComposer
          standalone
          mentions={mentions}
          inputRef={inputRef}
          testId="comments-panel-composer"
          submitTestId="comments-panel-add"
          value={state.draft}
          placeholder={nothingToCommentOn ? t("comments.selectToComment") : t("comments.composerPlaceholder")}
          locked={nothingToCommentOn}
          lockedReason={t("comments.selectToComment")}
          sendLabel={t("comments.post")}
          cancelLabel={t("comments.cancel")}
          onChange={(draft) => store.set({ draft })}
          onSubmit={submit}
          onCancel={putAway}
          onKeyDownFirst={handleKeys}
          banner={
            state.anchorChanged && !waiting ? (
              <p className="comments-panel-composer-error" role="alert" data-testid="comments-panel-anchor-changed">
                {t("comments.anchorChanged")}
              </p>
            ) : waiting ? (
              <p className="comments-panel-composer-error" role="status" data-testid="comments-panel-waiting-to-post">
                {t("comments.waitingToPost")}
              </p>
            ) : state.late ? (
              <p className="comments-panel-composer-error" role="alert" data-testid="comments-panel-not-posted">
                {t("comments.notPostedYet")}
              </p>
            ) : null
          }
        />
      </div>
    </div>
  );
}
