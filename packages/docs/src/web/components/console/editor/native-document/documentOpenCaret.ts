/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { AllSelection, NodeSelection, Plugin, PluginKey, Selection, type EditorState, type Transaction } from "@tiptap/pm/state";
import type { EditorView } from "@tiptap/pm/view";
import { ySyncPluginKey } from "@tiptap/y-tiptap";

import { reportOfficeExperience } from "@mrnote/core/web/lib/office-experience-report.ts";

import { documentHasNoContent } from "./documentWholeSelection";
import { selectionNearInlineContent } from "@mrnote/core/web/components/console/editor/native-document/safeTextSelection.ts";

/** Whether the whole document or an object is selected because somebody asked
 * for it: the reader or a command set that selection (and edits have carried
 * it on since), not a replacement of the content that a caret was mapped
 * through. */
interface ObjectSelectionOwner { readonly chosen: boolean }
const CHOSEN: ObjectSelectionOwner = { chosen: true };
const NOT_CHOSEN: ObjectSelectionOwner = { chosen: false };
const documentOpenCaretKey = new PluginKey<ObjectSelectionOwner>("documentOpenCaret");




function openCaretTypeableOff(): boolean {
  return typeof window !== "undefined" &&
    (window as Window & { __docsOpenCaretTypeableOff?: boolean }).__docsOpenCaretTypeableOff === true;
}

/** The first place of `doc` text can be typed at: a picture, a table of
 * contents or a shape that comes first is stepped over (Word's caret in a new
 * document from a template). `Selection.atStart` selects that object, and the
 * first character typed replaced it. */
export function firstTypeablePlace(doc: ProseMirrorNode): Selection {
  return (openCaretTypeableOff() ? null : Selection.findFrom(doc.resolve(0), 1, true)) ?? Selection.atStart(doc);
}

function selectsObject(selection: Selection): boolean {
  return selection instanceof AllSelection || selection instanceof NodeSelection;
}

/** Where what is typed goes when an object, or the whole document, is selected
 * and nobody selected it: the first place for text after the object (else the
 * last before it); the document's first. Null: somebody's own selection, or text. */
function placeForTyping(state: EditorState): Selection | null {
  const { selection } = state;
  if (!selectsObject(selection) || openCaretTypeableOff() || documentOpenCaretKey.getState(state)?.chosen !== false) return null;
  const place = selection instanceof AllSelection ? null
    : Selection.findFrom(state.doc.resolve(selection.to), 1, true) ?? Selection.findFrom(state.doc.resolve(selection.from), -1, true);
  return place ?? Selection.findFrom(state.doc.resolve(0), 1, true);
}

/** Puts the caret at `placeForTyping`, counted (never what was typed): an
 * order of things that left a selection nobody made. True when it did. */
function leaveUnchosenSelection(view: EditorView, how: string): boolean {
  const place = placeForTyping(view.state);
  if (!place) return false;
  const { selection } = view.state;
  const what = selection instanceof NodeSelection ? selection.node.type.name : "all";
  view.dispatch(view.state.tr.setSelection(place).setMeta("addToHistory", false));
  const pageId = view.dom.closest<HTMLElement>("[data-page-id]")?.dataset.pageId;
  if (pageId) reportOfficeExperience("unchosen_selection", { pageId, pageType: "document", code: `${how}.${what}` });
  return true;
}

type BlockPlace = { blockId: string; offset: number };





















export function replacesWholeDocument(transaction: Transaction): boolean {
  if (!transaction.docChanged) return false;
  const before = transaction.docs[0];
  if (!before) return false;
  const map = transaction.mapping.maps[0];
  let whole = false;
  map?.forEach((oldStart, oldEnd) => {
    if (oldStart <= 1 && oldEnd >= before.content.size - 1) whole = true;
  });
  return whole;
}

function blockPlaceAt(doc: ProseMirrorNode, position: number): BlockPlace | null {
  const resolved = doc.resolve(position);
  for (let depth = resolved.depth; depth >= 1; depth -= 1) {
    const blockId = resolved.node(depth).attrs?.block_id;
    if (typeof blockId === "string" && blockId) {
      return { blockId, offset: position - resolved.start(depth) };
    }
  }
  return null;
}

function selectionAtPlace(doc: ProseMirrorNode, place: BlockPlace): Selection | null {
  let found = -1;
  doc.descendants((node, position) => {
    if (found >= 0) return false;
    if (node.attrs?.block_id === place.blockId) {
      found = Math.min(position + 1 + place.offset, position + node.nodeSize - 1);
      return false;
    }
    return true;
  });
  return found < 0 ? null : selectionNearInlineContent(doc, found);
}

export const DocumentOpenCaret = Extension.create({
  name: "documentOpenCaret",

  addProseMirrorPlugins() {
    // The reader or a command has put the caret somewhere; opening is over.
    let placed = false;
    let clicked: BlockPlace | null = null;
    let becameEditable = false;

    const note = (view: EditorView, event: MouseEvent) => {
      if (event.button !== 0) return;
      if (view.editable) {
        placed = true;
        return;
      }
      const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
      clicked = hit ? blockPlaceAt(view.state.doc, hit.pos) : null;
    };

    return [
      new Plugin({
        key: documentOpenCaretKey,
        state: {
          init: () => NOT_CHOSEN,
          apply: (transaction, value, _old, state) => {
            if (!selectsObject(state.selection)) return NOT_CHOSEN;
            if (transaction.selectionSet && !transaction.getMeta(ySyncPluginKey)) return CHOSEN;
            // (Carried on through an edit; a replacement of everything carries nothing of it.)
            return replacesWholeDocument(transaction) && !transaction.getMeta(ySyncPluginKey) ? NOT_CHOSEN : value;
          },
        },
        props: {
          handleTextInput: (view, _from, _to, text) => {
            if (!leaveUnchosenSelection(view, "text")) return false;
            const { from, to } = view.state.selection;
            const insert = () => view.state.tr.insertText(text, from, to);
            if (!view.someProp("handleTextInput", (handle) => handle(view, from, to, text, insert))) view.dispatch(insert());
            return true;
          },
          handlePaste: (view) => {
            leaveUnchosenSelection(view, "paste");
            return false;
          },
          handleKeyDown: (view, event) => {
            if (event.key === "Enter" || event.key === "Backspace" || event.key === "Delete") leaveUnchosenSelection(view, event.key);
            return false;
          },
          handleDOMEvents: {
            compositionstart: (view) => {
              leaveUnchosenSelection(view, "compose");
              return false;
            },
            mousedown: (view, event) => {
              note(view, event);
              return false;
            },
            keydown: (view) => {
              if (view.editable) placed = true;
              return false;
            },
          },
        },
        appendTransaction: (transactions, oldState, newState) => {
          const replacement = transactions.find(replacesWholeDocument);
          if (!replacement) {
            // A command's caret counts; one a plugin or the room set on its own does not.
            if (transactions.some((transaction) => (
              transaction.selectionSet
              && !transaction.getMeta("appendedTransaction")
              && !transaction.getMeta(ySyncPluginKey)
            ))) {
              placed = true;
            }
            return null;
          }
          // A command that rewrites everything and puts its own selection
          // (Sort of a page's only table) has placed it: a whole-column cell
          
          if (
            replacement.selectionSet
            && !replacement.getMeta("appendedTransaction")
            && !replacement.getMeta(ySyncPluginKey)
          ) {
            placed = true;
            return null;
          }
          // A caret in a document that held nothing yet is no place in the one
          // put into it: mapped through, it stood at the end of the page, and
          
          // ct73y / ct74x: a template's page, its room read in a moment after
          // the editor had the focus).
          if (placed && documentHasNoContent(oldState.doc) && !openCaretTypeableOff()) placed = false;
          if (placed) {
            // The room carries the caret across its own replacements.
            if (replacement.getMeta(ySyncPluginKey)) return null;
            const place = blockPlaceAt(oldState.doc, oldState.selection.head);
            const kept = place ? selectionAtPlace(newState.doc, place) : null;
            return kept ? newState.tr.setSelection(kept).setMeta("addToHistory", false) : null;
          }
          const start = firstTypeablePlace(newState.doc);
          if (newState.selection.eq(start)) return null;
          return newState.tr.setSelection(start).setMeta("addToHistory", false);
        },
        view: () => ({
          update: (view) => {
            if (becameEditable || !view.editable) return;
            becameEditable = true;
            const place = clicked;
            clicked = null;
            if (!placed && place) {
              const selection = selectionAtPlace(view.state.doc, place);
              if (selection) {
                view.dispatch(view.state.tr.setSelection(selection).setMeta("addToHistory", false));
                view.focus();
                return;
              }
            }
            const holder = document.activeElement;
            if (!placed && (!holder || holder === document.body || !holder.isConnected)) {
              view.focus();
            }
          },
        }),
      }),
    ];
  },
});

export default DocumentOpenCaret;
