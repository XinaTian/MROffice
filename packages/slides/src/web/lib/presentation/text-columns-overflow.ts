/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { officeRowDescentEm } from "./text-layout-css";
























type Held =
  | "columnCount" | "columnFill" | "alignContent" | "height" | "bottom" | "paddingTop" | "marginTop" | "marginBottom";

const px = (value: string) => Number.parseFloat(value) || 0;

/** How much shorter than its whole height a body's lines may stand at a column's foot: 0 unless every row is of an exact height. */
export function columnFootSlackPx(
  rows: readonly { readonly lineHeight: string; readonly fontSizePx: number; readonly fontFamily: string }[],
): number {
  let slack = Number.POSITIVE_INFINITY;
  for (const row of rows) {
    const line = /^([0-9.]+)px$/.exec(row.lineHeight);
    const descent = officeRowDescentEm(row.fontFamily);
    if (!line || descent === null) return 0;
    slack = Math.min(slack, 0.25 * Number(line[1]) - descent * row.fontSizePx);
  }
  return Number.isFinite(slack) ? Math.max(0, slack) : 0;
}

function footSlack(element: HTMLElement): number {
  const rows = [...element.querySelectorAll<HTMLElement>(".presentation-paragraph")];
  return columnFootSlackPx(rows.map((row) => {
    const words = [...row.querySelectorAll<HTMLElement>("[data-presentation-paragraph-text] *")]
      .filter((part) => part.childElementCount === 0 && part.textContent);
    const drawn = (words.length > 0 ? words : [row]).map((part) => window.getComputedStyle(part));
    const largest = drawn.reduce((best, style) => (px(style.fontSize) > px(best.fontSize) ? style : best));
    return { lineHeight: row.style.lineHeight, fontSizePx: px(largest.fontSize), fontFamily: largest.fontFamily };
  }));
}

/**
 * The height of the tallest column, in the element's own px, read off the
 * drawn rows: the slide may be drawn smaller and turned a quarter. Null where
 * that cannot be read (a frame turned by another angle, no layout).
 */
function tallestColumn(element: HTMLElement): number | null {
  const box = element.getBoundingClientRect();
  const [width, height] = [element.offsetWidth, element.offsetHeight];
  if (!(width > 0) || !(height > 0) || !(box.width > 0) || !(box.height > 0)) return null;
  const upright = [box.width / width, box.height / height];
  const turned = [box.height / width, box.width / height];
  const even = ([a, b]: number[]) => Math.abs(a / b - 1) < 0.01;
  // A square frame reads either way; its rows are wider than tall when upright.
  const side = even(upright) ? false : even(turned) ? true : null;
  if (side === null) return null;
  const scale = side ? turned[0] : upright[0];
  // By the lines, not the rows: the part of a row left in a column reaches to
  // that column's foot, whatever its lines take.
  const rows = [...element.querySelectorAll<HTMLElement>(".presentation-paragraph")];
  let from = Number.POSITIVE_INFINITY;
  let to = Number.NEGATIVE_INFINITY;
  for (const row of rows.length > 0 ? rows : [element]) {
    let lined = false;
    const words = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
    while (words.nextNode()) {
      const run = document.createRange();
      run.selectNodeContents(words.currentNode);
      const pitch = px(window.getComputedStyle(words.currentNode.parentElement ?? row).lineHeight) * scale;
      for (const line of run.getClientRects()) {
        if (!(line.width > 0) || !(line.height > 0)) continue;
        const [top, bottom] = side ? [line.left, line.right] : [line.top, line.bottom];
        const leading = pitch > 0 ? (pitch - (bottom - top)) / 2 : 0;
        from = Math.min(from, top - leading);
        to = Math.max(to, bottom + leading);
        lined = true;
      }
    }
    if (lined) continue;
    const empty = row.getBoundingClientRect();
    from = Math.min(from, side ? empty.left : empty.top);
    to = Math.max(to, side ? empty.right : empty.bottom);
  }
  return to > from ? (to - from) / scale : null;
}

export function fillTextColumns(element: HTMLElement | null): (() => void) | undefined {
  if (!element || typeof window === "undefined") return undefined;
  let frame = 0;
  // What is set here, with what the host's own style had there: given back
  // unless the host has set it anew.
  const held = new Map<Held, [was: string, set: string]>();
  const hold = (name: Held, value: string) => {
    const was = held.get(name)?.[0] ?? element.style[name];
    element.style[name] = value;
    held.set(name, [was, element.style[name]]);
  };
  const release = () => {
    for (const [name, [was, set]] of held) if (element.style[name] === set) element.style[name] = was;
    held.clear();
  };
  const settle = () => {
    frame = 0;
    release();
    // Its words laid by the text engine, across all the columns: they are filled already.
    if (element.querySelector('[data-text-engine="laid"]')) return;
    const style = window.getComputedStyle(element);
    if (!(Number(style.columnCount) > 1) || style.columnFill !== "auto" || style.writingMode !== "horizontal-tb") return;
    const height = px(style.height);
    const inner = style.boxSizing === "border-box"
      ? height - px(style.paddingTop) - px(style.paddingBottom) - px(style.borderTopWidth) - px(style.borderBottomWidth)
      : height;
    if (!(inner > 0)) return;
    const [above, below] = [px(style.marginTop), px(style.marginBottom)];
    const share = style.alignContent.includes("center") ? 0.5 : style.alignContent.includes("end") ? 1 : 0;
    const taller = (extra: number, lift: number) => {
      hold("height", `${height + extra}px`);
      hold("bottom", "auto");
      hold("marginTop", `${above - lift}px`);
      hold("marginBottom", `${below - extra + lift}px`);
    };
    const slack = footSlack(element);
    hold("alignContent", "start");
    if (slack > 0) taller(slack, 0);
    // Safari keeps the column breaks it had until the columns' number changes.
    const count = style.columnCount;
    const flow = (fill: string, tall: string) => {
      hold("columnCount", "1");
      hold("columnFill", fill);
      hold("height", tall);
      void element.offsetHeight;
      hold("columnCount", count);
    };
    // The least height that holds the words is the browser's balanced one.
    flow("balance", "auto");
    const extra = px(window.getComputedStyle(element).height) - height;
    if (extra > slack + 0.05) {
      taller(extra + 0.2, Math.max(0, extra - slack) * share);
      return;
    }
    flow("auto", `${height + slack}px`);
    const tallest = share > 0 ? tallestColumn(element) : null;
    if (tallest !== null && tallest < inner) {
      hold("paddingTop", `${px(style.paddingTop) + Math.max(0, (inner - tallest) * share - 0.1)}px`);
    }
  };
  const schedule = () => {
    if (!frame) frame = window.requestAnimationFrame(run);
  };
  const run = () => {
    settle();
    // Its own changes are not new words.
    mutation?.takeRecords();
  };
  const resize = typeof ResizeObserver === "undefined" ? null : new ResizeObserver(schedule);
  resize?.observe(element);
  const mutation = typeof MutationObserver === "undefined" ? null : new MutationObserver(schedule);
  mutation?.observe(element, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ["style"] });
  void document.fonts?.ready.then(schedule);
  schedule();
  return () => {
    if (frame) window.cancelAnimationFrame(frame);
    resize?.disconnect();
    mutation?.disconnect();
  };
}
