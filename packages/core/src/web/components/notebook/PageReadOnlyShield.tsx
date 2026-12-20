"use client";































/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { type ReactNode, useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { Lock } from "../office-ribbon/icons/houseIcons";

/** Keys that only move the caret/viewport or copy — never mutate. */
const NAVIGATION_KEYS = new Set([
  "Home",
  "End",
  "PageUp",
  "PageDown",
  "Escape",
  "Shift",
  "Control",
  "Alt",
  "Meta",
  "CapsLock",
]);

const TEXT_EDITING_SELECTOR = [
  "textarea",
  "input:not([type])",
  "input[type='text']",
  "input[type='search']",
  "input[type='email']",
  "input[type='tel']",
  "input[type='url']",
  "input[type='password']",
  "[contenteditable='true']",
].join(",");

function isTextEditingTarget(target: EventTarget | null): boolean {
  return (
    target instanceof Element && Boolean(target.closest(TEXT_EDITING_SELECTOR))
  );
}

/** Shortcuts that read rather than write, and stay available. */
const ALLOWED_SHORTCUT_KEYS = new Set([
  "a", // select all
  "c", // copy
  "f", // find
  "p", // print
  "0",
  "+",
  "-",
  "=", // zoom
]);

/**
 * Cursors an editor shows when dragging would CHANGE the document.
 *
 * This is the interface's own promise to the user, which makes it a far
 * better discriminator than guessing from the element: every editor already
 * has to get these right, and none of them show `move` over something a drag
 * would merely select.
 *
 * `all-scroll` is deliberately absent: middle-drag panning is reading.
 */
const MUTATING_CURSORS = new Set([
  "move",
  "grab",
  "grabbing",
  "col-resize",
  "row-resize",
  "ew-resize",
  "ns-resize",
  "nesw-resize",
  "nwse-resize",
  "n-resize",
  "s-resize",
  "e-resize",
  "w-resize",
  "ne-resize",
  "nw-resize",
  "se-resize",
  "sw-resize",
  "copy",
  "alias",
]);

/** True when this pointer press starts a drag the editor calls mutating. */
export function startsMutatingDrag(target: Element | null): boolean {
  if (!target || typeof window === "undefined") return false;
  const cursor = window.getComputedStyle(target).cursor;
  // Custom `url(...) x y, move` cursors keep their keyword fallback last.
  const keyword = cursor.split(",").pop()?.trim() ?? cursor;
  return MUTATING_CURSORS.has(keyword);
}

function isMutatingKey(event: React.KeyboardEvent): boolean {
  if (event.key === "Tab") {
    // Tab is ordinary focus navigation outside an editor, but inside a cell or
    // rich-text editor it commonly commits the current value/indent. Treating
    // every Tab as read-only navigation let a revoked draft slip through.
    return isTextEditingTarget(event.target);
  }
  if (
    event.key === "ArrowUp" ||
    event.key === "ArrowDown" ||
    event.key === "ArrowLeft" ||
    event.key === "ArrowRight"
  ) {
    // Caret movement in a real text control is reading. On editor canvases the
    // same keys nudge shapes/blocks, so an unqualified global allowlist is not
    // safe for shared_readonly.
    return !isTextEditingTarget(event.target);
  }
  if (NAVIGATION_KEYS.has(event.key)) return false;
  if (event.key.startsWith("F") && event.key.length > 1) return false;
  if (event.metaKey || event.ctrlKey) {
    return !ALLOWED_SHORTCUT_KEYS.has(event.key.toLowerCase());
  }
  // Everything else that produces or removes content.
  return true;
}

const INTERACTIVE_CONTROL_SELECTOR = [
  "button",
  "input",
  "select",
  "textarea",
  "[contenteditable='true']",
  "[role='button']",
  "[role='menuitem']",
  "[role='checkbox']",
  "[role='radio']",
  "[role='switch']",
  "[role='option']",
].join(",");

/** Ribbon/view tabs are local presentation, not shared document mutation. */
function isAllowedReadingControl(element: Element): boolean {
  return Boolean(
    element.closest(
      "a,[role='tab'],[data-collaboration-readonly-allowed='true']",
    ),
  );
}

/**
 * A reading surface the window opened over the page, such as the title
 * search: React delivers its events through this shield even when it is
 * portalled out of the body, so its typing would be swallowed as an edit.
 */
function inReadingSurface(target: EventTarget | null): boolean {
  return target instanceof Element &&
    Boolean(target.closest("[data-collaboration-readonly-allowed='true']"));
}

function mutatingControlFromTarget(target: EventTarget | null): Element | null {
  if (!(target instanceof Element)) return null;
  const control = target.closest(INTERACTIVE_CONTROL_SELECTOR);
  if (!control || isAllowedReadingControl(control)) return null;
  return control;
}

/** A run of keys is over once none has come for this long. */
export const TYPING_RUN_ENDS_AFTER_MS = 500;
const REFUSED_TEXT_MAX = 2_000;
/** Shortcuts whose loss is worth a word: they edit or save. The others this shield refuses (reload, a new tab) are not typing. */
const EDITING_SHORTCUT_KEYS = new Set(["v", "x", "z", "y", "s", "b", "i", "u", "d", "k", "enter", "backspace", "delete"]);
const ARROW_KEYS = new Set(["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"]);

/** What a refused run of typing held: its characters as they can be copied ("" for a shortcut or a password). */
export interface RefusedTyping {
  text: string;
  /** The page takes no edit still (its verdict unknown, or a denial). */
  stillReadOnly: boolean;
  /** An entry the page had taken the start of went with it: begun while the page could be written. */
  tookBack: boolean;
}

/**
 * Editors whose entries go in whole (a worksheet cell, its formula bar): each
 * takes back the entry open in `element` and not entered yet, the cell as it
 * was, and answers its words; null where it has none there.
 */
const entryWithdrawers = new Set<(element: Element) => string | null>();
export function withdrawsOpenEntry(withdraw: (element: Element) => string | null): () => void {
  entryWithdrawers.add(withdraw);
  return () => { entryWithdrawers.delete(withdraw); };
}











function useRefusedTyping(active: boolean, onRefused?: (typed: RefusedTyping) => void) {
  const [running, setRunning] = useState(false);
  const says = Boolean(onRefused);
  const latest = useRef({ active, onRefused });
  useLayoutEffect(() => {
    latest.current = { active, onRefused };
  });
  const run = useRef({
    open: false,
    /** When the last refused key was pressed (an event's own time: keys that waited behind a long task count from their press). */
    lastAt: Number.NEGATIVE_INFINITY,
    /** An Enter or a Tab was refused: the reader is a cell further than the selection. */
    moved: false,
    /** It held more than Space, Enter and Tab: those alone are pressed to read on, and lose nothing. */
    worth: false,
    tookBack: false,
    text: "",
    /** Runs refused before this one under the same shield. */
    earlier: "",
    timer: 0,
  });

  const end = useCallback(() => {
    const now = run.current;
    window.clearTimeout(now.timer);
    if (!now.open) return;
    now.open = false;
    now.moved = false;
    const text = now.earlier && now.text ? `${now.earlier}\n${now.text}` : now.earlier || now.text;
    const stillReadOnly = latest.current.active;
    const worth = now.worth;
    const tookBack = now.tookBack;
    now.worth = false;
    now.tookBack = false;
    now.text = "";
    now.earlier = stillReadOnly && worth ? text : "";
    setRunning(false);
    if (worth) latest.current.onRefused?.({ text, stillReadOnly, tookBack });
  }, []);

  /** The reader went elsewhere: what is typed there is another run. */
  const endHere = useCallback(() => {
    end();
    run.current.lastAt = Number.NEGATIVE_INFINITY;
  }, [end]);

  const refuse = useCallback((target: EventTarget | null, at: number, add: (text: string) => string, worth = true, moved = false) => {
    const now = run.current;
    const element = target instanceof Element ? target : null;
    if (!now.open) {
      now.open = true;
      setRunning(true);
      // An entry begun before the shield is this run's first half, and half a
      // value is not stored either: it goes with the rest into what is said.
      // (An entry no key was refused of stays, and is entered as ever.)
      for (const withdraw of element ? entryWithdrawers : []) {
        const begun = withdraw(element!);
        if (begun === null) continue;
        now.text = begun;
        now.tookBack = true;
        if (begun.trim()) now.worth = true;
        break;
      }
    }
    if (!element?.closest("input[type='password']")) now.text = add(now.text).slice(0, REFUSED_TEXT_MAX);
    now.lastAt = at;
    now.worth ||= worth;
    now.moved ||= moved;
    window.clearTimeout(now.timer);
    now.timer = window.setTimeout(end, TYPING_RUN_ENDS_AFTER_MS);
  }, [end]);

  useEffect(() => end, [end]);
  useEffect(() => {
    if (!active && !run.current.open) run.current.earlier = "";
  }, [active]);

  /** The run so far, for a key that comes now. */
  const standing = useCallback((at: number) => ({
    open: run.current.open,
    moved: run.current.moved,
    goesOn: at - run.current.lastAt < TYPING_RUN_ENDS_AFTER_MS,
  }), []);

  return { says, running, refuse, endHere, standing };
}

/** What `handsInputTo` said of an input: let by, and whether a hold took it. */
function handedOf(said: boolean | { readonly letBy: boolean; readonly taken: boolean } | undefined): { letBy: boolean; taken: boolean } {
  if (said === undefined || typeof said === "boolean") return { letBy: said === true, taken: false };
  return { letBy: said.letBy, taken: said.taken };
}

export function PageReadOnlyShield({
  active,
  reason,
  showBanner = true,
  header = null,
  onTypingRefused,
  handsInputTo,
  children,
}: {
  active: boolean;
  /** Why, in the member's terms — exposed by window chrome or the banner. */
  reason: string;
  /** Window chrome can present the same reason without consuming body height. */
  showBanner?: boolean;
  /**
   * A line of the window's own above the body, in place of the banner. It
   * may outlive the refusal (an AI draft that stopped says so on a page that
   * is now the member's), so it is shown whether or not the shield is active.
   */
  header?: ReactNode;
  /**
   * Told of each run of typing this shield refused, once it is over. Given,
   * a run refused in part is refused to its end, past the shield too
   * (useRefusedTyping). A document's window holds its keys itself
   * (lib/editor/held-keys) and gives none.
   */
  onTypingRefused?: (typed: RefusedTyping) => void;
  







  handsInputTo?: (event: Event) => boolean | { readonly letBy: boolean; readonly taken: boolean };
  children: ReactNode;
}) {
  const bodyRef = useRef<HTMLDivElement>(null);
  const handsInputToRef = useRef(handsInputTo);
  handsInputToRef.current = handsInputTo;
  const { says, running, refuse, endHere, standing } = useRefusedTyping(active, onTypingRefused);
  // Shut for the rest of a run the shield refused the start of.
  const shut = active || running;
  const swallow = useCallback((event: React.SyntheticEvent) => {
    if (inReadingSurface(event.target)) return;
    handsInputToRef.current?.(event.nativeEvent);
    event.preventDefault();
    event.stopPropagation();
  }, []);

  const onKeyDown = useCallback((event: React.KeyboardEvent) => {
    if (inReadingSurface(event.target)) return;
    const at = event.timeStamp;
    const before = standing(at);
    if (says && ARROW_KEYS.has(event.key) && before.open) {
      // Another cell: another run. After a refused Enter the selection is not
      // where the reader is, so the arrow would set out from the wrong cell.
      if (active || !before.moved) {
        endHere();
        if (!active) return;
      } else {
        event.preventDefault();
        event.stopPropagation();
        refuse(event.target, at, (text) => text, false);
        return;
      }
    }
    if (!isMutatingKey(event)) return;
    if (!shut && !(says && before.goesOn)) return;
    const handed = handedOf(handsInputToRef.current?.(event.nativeEvent));
    if (handed.letBy) return;
    event.preventDefault();
    event.stopPropagation();
    if (!says || handed.taken) return;
    const shortcut = event.metaKey || event.ctrlKey;
    if (shortcut && !EDITING_SHORTCUT_KEYS.has(event.key.toLowerCase())) return;
    refuse(event.target, at, (text) =>
      shortcut ? text
        : event.key === "Enter" ? `${text}\n`
        : event.key === "Tab" ? `${text}\t`
        : event.key === "Backspace" ? Array.from(text).slice(0, -1).join("")
        : event.key.length === 1 ? text + event.key
        : text, ![" ", "Enter", "Tab"].includes(event.key), event.key === "Enter" || event.key === "Tab");
  }, [active, endHere, refuse, says, shut, standing]);

  // Text that comes without a key (a paste from a menu, a dictation, a word an
  // input method was composing as the shield came up -- React gives its
  // beforeinput at compositionend too): refused and said alike.
  const onRefusedText = useCallback((event: React.SyntheticEvent, text: string) => {
    if (inReadingSurface(event.target)) return;
    const handed = handedOf(handsInputToRef.current?.(event.nativeEvent));
    event.preventDefault();
    event.stopPropagation();
    if (says && !handed.taken) refuse(event.target, event.timeStamp, (before) => before + text);
  }, [refuse, says]);

  const onPress = useCallback((event: React.SyntheticEvent) => {
    if (standing(event.timeStamp).open) endHere();
  }, [endHere, standing]);

  const onPointerDown = useCallback(
    (event: React.PointerEvent | React.MouseEvent) => {
      if (inReadingSurface(event.target) || !startsMutatingDrag(event.target as Element | null)) return;
      event.preventDefault();
      event.stopPropagation();
    },
    [],
  );

  const onControlAction = useCallback((event: React.SyntheticEvent) => {
    if (!mutatingControlFromTarget(event.target)) return;
    event.preventDefault();
    event.stopPropagation();
  }, []);

  useEffect(() => {
    if (!shut) return;
    const root = bodyRef.current;
    if (!root) return;
    type RestoreState = {
      ariaDisabled: string | null;
      contentEditable: string | null;
      disabled?: boolean;
      readOnly?: boolean;
      tabIndex: number;
    };
    const restores = new Map<HTMLElement, RestoreState>();

    const enforceDisabledState = (
      element: HTMLElement,
      state: RestoreState,
    ): void => {
      if (state.readOnly !== undefined && "readOnly" in element) {
        const input = element as HTMLInputElement | HTMLTextAreaElement;
        if (!input.readOnly) input.readOnly = true;
        return;
      }
      if (state.disabled !== undefined && "disabled" in element) {
        const control = element as
          HTMLButtonElement | HTMLInputElement | HTMLSelectElement;
        if (!control.disabled) control.disabled = true;
        return;
      }
      if (element.getAttribute("aria-disabled") !== "true") {
        element.setAttribute("aria-disabled", "true");
      }
      if (element.tabIndex !== -1) element.tabIndex = -1;
      if (
        state.contentEditable === "true" &&
        element.getAttribute("contenteditable") !== "false"
      ) {
        element.setAttribute("contenteditable", "false");
      }
    };

    const disable = (element: HTMLElement): void => {
      if (isAllowedReadingControl(element)) return;
      const existing = restores.get(element);
      if (existing) {
        // Editors commonly reuse toolbar nodes and re-apply their own enabled
        // attributes after a render. Read-only authority must win every time,
        // not only on the first scan.
        enforceDisabledState(element, existing);
        return;
      }
      const state = {
        ariaDisabled: element.getAttribute("aria-disabled"),
        contentEditable: element.getAttribute("contenteditable"),
        tabIndex: element.tabIndex,
      } as RestoreState;
      restores.set(element, state);
      if (
        element instanceof HTMLTextAreaElement ||
        (element instanceof HTMLInputElement &&
          !["checkbox", "radio", "button", "submit", "reset", "file"].includes(
            element.type,
          ))
      ) {
        state.readOnly = element.readOnly;
      } else if (
        element instanceof HTMLButtonElement ||
        element instanceof HTMLSelectElement ||
        element instanceof HTMLInputElement
      ) {
        state.disabled = element.disabled;
      }
      enforceDisabledState(element, state);
    };
    const scan = (scope: ParentNode): void => {
      scope
        .querySelectorAll<HTMLElement>(INTERACTIVE_CONTROL_SELECTOR)
        .forEach(disable);
    };
    scan(root);
    // A document editor still opening as the shield came up (contenteditable "false",
    // so not among the controls scanned) that its own code makes typable while
    // the shield is up: shut as the others are, typable again as it goes. Left
    // "true" it read as an editor taking input -- nothing held the keys for it
    
    
    // `window.__docsShieldLateEditorOff = true`: as before.
    const turnedTypable = (element: HTMLElement): boolean =>
      element.classList.contains("note-editor-content") && element.getAttribute("contenteditable") === "true" &&
      (window as Window & { __docsShieldLateEditorOff?: boolean }).__docsShieldLateEditorOff !== true;
    const observer = new MutationObserver((records) => {
      for (const record of records) {
        if (
          record.type === "attributes" &&
          record.target instanceof HTMLElement &&
          (restores.has(record.target) || turnedTypable(record.target))
        ) {
          disable(record.target);
        }
        record.addedNodes.forEach((node) => {
          if (!(node instanceof HTMLElement)) return;
          if (node.matches(INTERACTIVE_CONTROL_SELECTOR)) disable(node);
          scan(node);
        });
      }
    });
    observer.observe(root, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: [
        "aria-disabled",
        "contenteditable",
        "disabled",
        "readonly",
        "tabindex",
      ],
    });
    return () => {
      observer.disconnect();
      restores.forEach((state, element) => {
        if (state.disabled !== undefined && "disabled" in element) {
          (
            element as HTMLButtonElement | HTMLInputElement | HTMLSelectElement
          ).disabled = state.disabled;
        }
        if (state.readOnly !== undefined && "readOnly" in element) {
          (element as HTMLInputElement | HTMLTextAreaElement).readOnly =
            state.readOnly;
        }
        if (state.ariaDisabled === null)
          element.removeAttribute("aria-disabled");
        else element.setAttribute("aria-disabled", state.ariaDisabled);
        if (state.contentEditable === null)
          element.removeAttribute("contenteditable");
        // (A document editor that takes no input of its own by now stays shut.)
        else if (!element.classList.contains("note-editor-content") ||
            (element as HTMLElement & { editor?: { isEditable?: boolean } }).editor?.isEditable !== false) {
          element.setAttribute("contenteditable", state.contentEditable);
        }
        element.tabIndex = state.tabIndex;
      });
    };
  }, [shut]);

  // Permission refreshes can move through writable/unknown/read-only without
  // changing the page incarnation. Keep the same hosts around `children` so
  // that transition never remounts an editor or destroys its CRDT provider.
  const framed = active || Boolean(header);
  return (
    <div
      className={framed ? "wm-readonly-shield" : undefined}
      data-testid={active ? "page-readonly-shield" : undefined}
      style={framed ? undefined : { display: "contents" }}
    >
      {header ? (
        header
      ) : active && showBanner ? (
        <div className="wm-readonly-banner" role="status">
          <Lock size={13} aria-hidden="true" />
          <span>{reason}</span>
        </div>
      ) : null}
      <div
        ref={bodyRef}
        className={framed ? "wm-readonly-body" : undefined}
        aria-readonly={active ? "true" : undefined}
        style={framed ? undefined : { display: "contents" }}
        // Capture phase: the editor's own handlers are downstream of this, so
        // a swallowed event never reaches the document model at all.
        onKeyDownCapture={shut || says ? onKeyDown : undefined}
        onKeyPressCapture={shut ? swallow : undefined}
        onPointerDownCapture={active ? (event) => { onPress(event); onPointerDown(event); } : says ? onPress : undefined}
        onMouseDownCapture={active ? onPointerDown : undefined}
        onBeforeInputCapture={shut ? (event) => onRefusedText(event, (event as unknown as { data?: string | null }).data ?? "") : undefined}
        onPasteCapture={shut ? (event) => onRefusedText(event, event.clipboardData?.getData("text/plain") ?? "") : undefined}
        onCutCapture={shut ? swallow : undefined}
        onDropCapture={active ? swallow : undefined}
        onDragOverCapture={active ? swallow : undefined}
        onClickCapture={active ? onControlAction : undefined}
        onChangeCapture={shut ? onControlAction : undefined}
        onInputCapture={shut ? onControlAction : undefined}
        onSubmitCapture={active ? swallow : undefined}
      >
        {children}
      </div>
    </div>
  );
}
