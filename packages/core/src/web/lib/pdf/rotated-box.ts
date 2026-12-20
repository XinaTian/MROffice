/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { officeTurnAround } from "../office-object-frame";
/**
 * Geometry for a text box that is not axis-aligned.
 *
 * Angled text — a watermark across a page, a caption set on a diagram's slope —
 * needs three things that an upright box gets for free: a hit test that knows
 * where the box really is, a pointer position mapped back into the box's own
 * coordinates so a caret lands on the character under the cursor, and a mask
 * big enough to cover what the rotated box actually paints.
 *
 * The rotation is about the box's CENTRE. That is what CSS `transform: rotate`
 * does by default, so the overlay needs no compensating translate — and it is
 * what a user means by "turn this box", since the box stays where they put it
 * instead of swinging away from the pointer. pdf-lib rotates about the text's
 * anchor instead, so the export has to rotate the anchor about the centre; that
 * conversion is `rotatedAnchor` below rather than something each caller works
 * out again.
 *
 * Angles are degrees, clockwise, in the top-left-origin space the editor uses.
 * Everything here is unit-agnostic: page fractions, percent and points all
 * work, as long as one call does not mix them.
 */

export interface BoxPoint {
  x: number;
  y: number;
}

export interface BoxRectLike {
  x: number;
  y: number;
  width: number;
  height: number;
}


/** Wrap to (-180, 180], and treat anything unusable as upright. */
export function normalizeBoxAngle(angle: number | undefined | null): number {
  if (!Number.isFinite(angle ?? NaN)) return 0;
  let value = (angle as number) % 360;
  if (value > 180) value -= 360;
  if (value <= -180) value += 360;
  // -0 compares equal to 0 but prints differently and leaks into snapshots.
  return value === 0 ? 0 : value;
}

/** Clockwise rotation of `point` about `origin`, in a top-left-origin space. */
export function rotatePointAround(
  point: BoxPoint,
  origin: BoxPoint,
  angle: number,
): BoxPoint {
  const a = normalizeBoxAngle(angle);
  if (a === 0) return { x: point.x, y: point.y };
  // y grows downward, so a clockwise turn on screen is the standard positive
  // rotation: the one every editor's placed objects turn by.
  return officeTurnAround(point, origin, a);
}

/**
 * The middle of a rect that spans [y, y + height] — the top-left-origin
 * convention this module works in.
 *
 * PDF user space is the other way up: there a box's stored `y` is often its TOP
 * and it spans [y - height, y], so its middle is BELOW `y`. Passing a user-space
 * box here puts the centre a whole box-height out, and everything rotated about
 * it lands somewhere plausible and wrong.
 */
export function boxCentre(rect: BoxRectLike): BoxPoint {
  return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
}

/** The four corners of the rotated box, clockwise from its top-left. */
export function rotatedBoxCorners(
  rect: BoxRectLike,
  angle: number,
): [BoxPoint, BoxPoint, BoxPoint, BoxPoint] {
  const centre = boxCentre(rect);
  const corners: BoxPoint[] = [
    { x: rect.x, y: rect.y },
    { x: rect.x + rect.width, y: rect.y },
    { x: rect.x + rect.width, y: rect.y + rect.height },
    { x: rect.x, y: rect.y + rect.height },
  ];
  return corners.map((corner) => rotatePointAround(corner, centre, angle)) as [
    BoxPoint,
    BoxPoint,
    BoxPoint,
    BoxPoint,
  ];
}

/**
 * The axis-aligned box that contains the rotated one.
 *
 * This is what a mask has to cover: masking the unrotated rectangle leaves the
 * corners of the old text sticking out, which is the same halo the upright
 * cover has to overshoot to avoid, only much larger.
 */
export function rotatedBoundingBox(
  rect: BoxRectLike,
  angle: number,
): BoxRectLike {
  if (normalizeBoxAngle(angle) === 0) return { ...rect };
  const corners = rotatedBoxCorners(rect, angle);
  const xs = corners.map((corner) => corner.x);
  const ys = corners.map((corner) => corner.y);
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  return {
    x,
    y,
    width: Math.max(...xs) - x,
    height: Math.max(...ys) - y,
  };
}

/**
 * A page point in the box's own unrotated coordinates.
 *
 * The result is relative to the box's top-left, so (0, 0) is its first
 * character's corner whatever the box is turned to — which is what caret and
 * selection maths need.
 */
export function pointInRotatedBox(
  point: BoxPoint,
  rect: BoxRectLike,
  angle: number,
): BoxPoint {
  const unrotated = rotatePointAround(point, boxCentre(rect), -angle);
  return { x: unrotated.x - rect.x, y: unrotated.y - rect.y };
}

/** Whether a page point is inside the rotated box. */
export function isPointInRotatedBox(
  point: BoxPoint,
  rect: BoxRectLike,
  angle: number,
): boolean {
  if (!(rect.width > 0) || !(rect.height > 0)) return false;
  if (!Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
  const local = pointInRotatedBox(point, rect, angle);
  return (
    local.x >= 0 &&
    local.y >= 0 &&
    local.x <= rect.width &&
    local.y <= rect.height
  );
}

/**
 * Where to anchor rotated text for a renderer that turns about the anchor.
 *
 * pdf-lib's `drawText({ rotate })` spins around the point it is given. The
 * model rotates about the centre, so the anchor is the box's own corner taken
 * for a ride around that centre. Handing the unrotated corner instead is the
 * classic version of this bug: the text is at the right angle and in the wrong
 * place, more wrong the further it is from square.
 */
export function rotatedAnchor(
  rect: BoxRectLike,
  angle: number,
  corner: BoxPoint = { x: rect.x, y: rect.y },
): BoxPoint {
  return rotatePointAround(corner, boxCentre(rect), angle);
}

/** A quarter turn, clockwise: the four angles a page (or a line on it) is
 * turned by where its text still runs along the page's own edges. */
export type BoxQuarterTurn = 0 | 90 | 180 | 270;

/** The quarter turn `angle` is (within a thousandth of a degree), or null
 * for any other angle. */
export function boxQuarterTurn(angle: number | undefined | null): BoxQuarterTurn | null {
  const value = normalizeBoxAngle(angle);
  const turns = Math.round(value / 90);
  if (Math.abs(value - turns * 90) > 0.001) return null;
  return ((((turns % 4) + 4) % 4) * 90) as BoxQuarterTurn;
}

/**
 * A box as it is shown on a page -- fractions of the page, its width and
 * height along its own axes (the width a fraction of the page's width, the
 * height of its height), turned by `turn` about its centre -- as it stands on
 * the page turned back by `turn`: there it is upright, its own left edge where
 * its line starts and its top where its first row is, in fractions of the page
 * turned back (`pageHeight` wide for a quarter turn). A line's room on the
 * page, how it grows as it is typed on and where it wraps are read there, as
 * on an upright page. (pdf.js lays a turned page's text out so, and turns the
 * whole layer: `pdfTextLayerLocalRect`.)
 */
export function boxRectInOwnAxes(
  rect: Readonly<BoxRectLike>,
  turn: BoxQuarterTurn,
  pageWidth: number,
  pageHeight: number,
): BoxRectLike {
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0)) {
    return { x: rect.x, y: rect.y, width: rect.width, height: rect.height };
  }
  const cx = (rect.x + rect.width / 2) * pageWidth;
  const cy = (rect.y + rect.height / 2) * pageHeight;
  const own = pageSizeInOwnAxes(turn, pageWidth, pageHeight);
  const ownX = turn === 90 ? cy : turn === 180 ? pageWidth - cx : pageHeight - cy;
  const ownY = turn === 90 ? pageWidth - cx : turn === 180 ? pageHeight - cy : cx;
  const width = (rect.width * pageWidth) / own.width;
  const height = (rect.height * pageHeight) / own.height;
  return { x: ownX / own.width - width / 2, y: ownY / own.height - height / 2, width, height };
}

/** `boxRectInOwnAxes` undone: a box upright on the page turned back by
 * `turn` (fractions of that page) as it is shown on the page, turned by
 * `turn` about its centre. */
export function boxRectFromOwnAxes(
  rect: Readonly<BoxRectLike>,
  turn: BoxQuarterTurn,
  pageWidth: number,
  pageHeight: number,
): BoxRectLike {
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0)) {
    return { x: rect.x, y: rect.y, width: rect.width, height: rect.height };
  }
  const own = pageSizeInOwnAxes(turn, pageWidth, pageHeight);
  const ownX = (rect.x + rect.width / 2) * own.width;
  const ownY = (rect.y + rect.height / 2) * own.height;
  const cx = turn === 90 ? pageWidth - ownY : turn === 180 ? pageWidth - ownX : ownY;
  const cy = turn === 90 ? ownX : turn === 180 ? pageHeight - ownY : pageHeight - ownX;
  const width = (rect.width * own.width) / pageWidth;
  const height = (rect.height * own.height) / pageHeight;
  return { x: cx / pageWidth - width / 2, y: cy / pageHeight - height / 2, width, height };
}

/** The page's size turned back by `turn` (`boxRectInOwnAxes`'s page). */
export function pageSizeInOwnAxes(
  turn: BoxQuarterTurn,
  pageWidth: number,
  pageHeight: number,
): Readonly<{ width: number; height: number }> {
  return turn % 180 ? { width: pageHeight, height: pageWidth } : { width: pageWidth, height: pageHeight };
}

/**
 * A box shown turned by `turn` given a new own width and/or height (in the
 * box's own convention: the width a fraction of the page's width, the height
 * of its height), its own top-left corner -- where its line starts, the top
 * of its first row -- kept, and its own right and bottom edges kept on the
 * page. A box turned about its centre and widened from its x grew from its
 * end on a page turned half round: the line's start moved by the growth.
 */
export function resizeBoxFromItsStart(
  rect: Readonly<BoxRectLike>,
  turn: BoxQuarterTurn,
  size: Readonly<{ width?: number; height?: number }>,
  pageWidth: number,
  pageHeight: number,
): BoxRectLike {
  const own = boxRectInOwnAxes(rect, turn, pageWidth, pageHeight);
  const ownPage = turn === 0 ? { width: 1, height: 1 } : pageSizeInOwnAxes(turn, pageWidth, pageHeight);
  const toOwnWidth = turn === 0 ? 1 : pageWidth / ownPage.width;
  const toOwnHeight = turn === 0 ? 1 : pageHeight / ownPage.height;
  const resized = {
    ...own,
    width: size.width === undefined ? own.width : Math.min(1 - own.x, size.width * toOwnWidth),
    height: size.height === undefined ? own.height : Math.min(1 - own.y, size.height * toOwnHeight),
  };
  return boxRectFromOwnAxes(resized, turn, pageWidth, pageHeight);
}

/**
 * A turned box given a new size in its own axes. `next` is `start` resized as
 * if it were upright (a side moved, the others kept); a box turns about its
 * centre, so that move of the centre is turned too -- or the side that was to
 * stay would move: a box turned a quarter, made taller, slid sideways by half
 * of what it grew.
 */
export function turnedBoxReshaped<T extends BoxRectLike>(
  start: Readonly<BoxRectLike>,
  next: T,
  angle: number | undefined | null,
  pageWidth: number,
  pageHeight: number,
): T {
  const turn = normalizeBoxAngle(angle);
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0)) return next;
  const from = boxCentre(start);
  const to = boxCentre(next);
  const moved = rotatePointAround(
    { x: (to.x - from.x) * pageWidth, y: (to.y - from.y) * pageHeight }, { x: 0, y: 0 }, turn);
  return {
    ...next,
    x: from.x + moved.x / pageWidth - next.width / 2,
    y: from.y + moved.y / pageHeight - next.height / 2,
  };
}

/** The room a box has to be resized in, as the sides of its upright frame. */
export interface BoxRoom { left: number; top: number; right: number; bottom: number }

/**
 * How far each side of a turned box may be drawn out: along its own axes from
 * its centre to the page's edge (an upright box: the page, 0 to 1). Never
 * nearer than the side already stands, so a first pull does not snap it in.
 */
export function turnedBoxRoom(
  rect: Readonly<BoxRectLike>,
  angle: number | undefined | null,
  pageWidth: number,
  pageHeight: number,
): BoxRoom {
  const turn = normalizeBoxAngle(angle);
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0)) return { left: 0, top: 0, right: 1, bottom: 1 };
  const centre = boxCentre(rect);
  const at = { x: centre.x * pageWidth, y: centre.y * pageHeight };
  const reach = (ownX: number, ownY: number): number => {
    const along = rotatePointAround({ x: ownX, y: ownY }, { x: 0, y: 0 }, turn);
    const toX = Math.abs(along.x) < 1e-9 ? Infinity : ((along.x > 0 ? pageWidth : 0) - at.x) / along.x;
    const toY = Math.abs(along.y) < 1e-9 ? Infinity : ((along.y > 0 ? pageHeight : 0) - at.y) / along.y;
    return Math.max(0, Math.min(toX, toY));
  };
  return {
    left: Math.min(rect.x, centre.x - reach(-1, 0) / pageWidth),
    top: Math.min(rect.y, centre.y - reach(0, -1) / pageHeight),
    right: Math.max(rect.x + rect.width, centre.x + reach(1, 0) / pageWidth),
    bottom: Math.max(rect.y + rect.height, centre.y + reach(0, 1) / pageHeight),
  };
}












export function fitTurnedBoxOnPage(
  rect: Readonly<BoxRectLike>,
  turn: BoxQuarterTurn,
  pageWidth: number,
  pageHeight: number,
): BoxRectLike {
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0) ||
    ![rect.x, rect.y, rect.width, rect.height].every(Number.isFinite) || !(rect.width > 0) || !(rect.height > 0)) {
    return { x: rect.x, y: rect.y, width: rect.width, height: rect.height };
  }
  const own = boxRectInOwnAxes(rect, turn, pageWidth, pageHeight);
  // (From its start to the page's far edge, as a frame resized is kept
  // there -- resizeBoxFromItsStart; a start too near that edge to leave it a
  // third of the page moves in instead.)
  const room = 1 - Math.max(0, own.x);
  const ownWidth = Math.min(own.width, room >= 1 / 3 ? room : 1);
  const ownHeight = Math.min(own.height, 1);
  const kept = boxRectFromOwnAxes({ x: own.x, y: own.y, width: ownWidth, height: ownHeight }, turn, pageWidth, pageHeight);
  // Half of what it spans across and down the page as it is turned (its
  // sides swapped on a quarter turn).
  const quarter = turn % 180 !== 0;
  const halfX = (quarter ? kept.height * pageHeight / pageWidth : kept.width) / 2;
  const halfY = (quarter ? kept.width * pageWidth / pageHeight : kept.height) / 2;
  const within = (centre: number, half: number) => half >= 0.5 ? 0.5 : Math.min(1 - half, Math.max(half, centre));
  const centreX = within(kept.x + kept.width / 2, halfX);
  const centreY = within(kept.y + kept.height / 2, halfY);
  const fitted = {
    x: centreX - kept.width / 2,
    y: centreY - kept.height / 2,
    width: kept.width,
    height: kept.height,
  };
  // (A box that already stands so is given back as it is, to the digit.)
  const same = (["x", "y", "width", "height"] as const).every((key) => Math.abs(fitted[key] - rect[key]) < 1e-9);
  return same ? { x: rect.x, y: rect.y, width: rect.width, height: rect.height } : fitted;
}

/**
 * The corners of a box as the page shows it -- fractions of the page, its
 * width and height along its own axes (a fraction of the page's width and of
 * its height), turned by `angle` about its centre -- in the page's pixels
 * (`pageWidth` x `pageHeight`), clockwise from its own top-left.
 */
export function turnedBoxCornersInPixels(
  rect: Readonly<BoxRectLike>,
  angle: number | undefined | null,
  pageWidth: number,
  pageHeight: number,
): [BoxPoint, BoxPoint, BoxPoint, BoxPoint] {
  return rotatedBoxCorners({ x: rect.x * pageWidth, y: rect.y * pageHeight,
    width: rect.width * pageWidth, height: rect.height * pageHeight }, normalizeBoxAngle(angle));
}

/**
 * The map of the page's user space that takes a box's frame `from` to the
 * frame `to` (both as the page shows them, `turnedBoxCornersInPixels`'s
 * convention, turned by `angle`): a scale along the page's axes and a move,
 * as a text group is resized. `pdfToCss` maps user space to the page's
 * pixels (x' = a x + c y + e, y' = b x + d y + f). Null where the page's map
 * or the frames give no such scale. Exact for a box upright on its page or
 * turned a quarter (its own axes then run along the page's); a box at another
 * angle is read by the bounds of its corners.
 */
export function pageMapOfTurnedFrames(input: Readonly<{
  from: Readonly<BoxRectLike>;
  to: Readonly<BoxRectLike>;
  angle: number | undefined | null;
  pdfToCss: readonly number[];
  pageWidth: number;
  pageHeight: number;
}>): Readonly<{ scaleX: number; scaleY: number; moveX: number; moveY: number }> | null {
  const [m0, m1, m2, m3, m4, m5] = input.pdfToCss;
  const determinant = m0 * m3 - m1 * m2;
  if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-9) return null;
  const frame = (rect: Readonly<BoxRectLike>) => {
    const corners = turnedBoxCornersInPixels(rect, input.angle, input.pageWidth, input.pageHeight).map((corner) => {
      const cssX = corner.x - m4, cssY = corner.y - m5;
      return [(cssX * m3 - cssY * m2) / determinant, (cssY * m0 - cssX * m1) / determinant] as const;
    });
    const xs = corners.map(([x]) => x), ys = corners.map(([, y]) => y);
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] as const;
  };
  const from = frame(input.from), to = frame(input.to);
  const scaleX = Number(((to[2] - to[0]) / (from[2] - from[0])).toFixed(6));
  const scaleY = Number(((to[3] - to[1]) / (from[3] - from[1])).toFixed(6));
  if (!Number.isFinite(scaleX) || !Number.isFinite(scaleY) ||
    scaleX <= 0.05 || scaleY <= 0.05 || scaleX > 20 || scaleY > 20) return null;
  return Object.freeze({ scaleX, scaleY,
    moveX: Number((to[0] - scaleX * from[0]).toFixed(4)), moveY: Number((to[1] - scaleY * from[1]).toFixed(4)) });
}











export function scaleBoxAboutItsLowerStart(
  rect: Readonly<BoxRectLike>,
  angle: number | undefined | null,
  factor: number,
  pageWidth: number,
  pageHeight: number,
): BoxRectLike {
  const width = rect.width * factor, height = rect.height * factor;
  const turn = normalizeBoxAngle(angle);
  if (turn === 0 || !(pageWidth > 0) || !(pageHeight > 0)) {
    return { x: rect.x, y: rect.y + rect.height - height, width, height };
  }
  const [, , , lowerStart] = turnedBoxCornersInPixels(rect, turn, pageWidth, pageHeight);
  const widthPx = width * pageWidth, heightPx = height * pageHeight;
  const centre = rotatePointAround({ x: lowerStart.x + widthPx / 2, y: lowerStart.y - heightPx / 2 }, lowerStart, turn);
  return { x: (centre.x - widthPx / 2) / pageWidth, y: (centre.y - heightPx / 2) / pageHeight, width, height };
}

/**
 * A 2D affine map `[a, b, c, d, e, f]` (x' = a x + c y + e, y' = b x + d y + f)
 * into a page's pixels (`pageWidth` x `pageHeight`), followed by the page's
 * turn back by `turn`: points then stand in the pixels of the page turned back
 * (`boxRectInOwnAxes`), where a line turned by `turn` reads left to right.
 */
export function turnBackPageTransform(
  matrix: readonly number[],
  turn: BoxQuarterTurn,
  pageWidth: number,
  pageHeight: number,
): [number, number, number, number, number, number] {
  const [a, b, c, d, e, f] = matrix;
  if (turn === 0) return [a, b, c, d, e, f];
  // The turn back: 90 maps (x, y) to (y, W - x); 180 to (W - x, H - y);
  // 270 to (H - y, x).
  const [ra, rb, rc, rd, re, rf] = turn === 90 ? [0, -1, 1, 0, 0, pageWidth]
    : turn === 180 ? [-1, 0, 0, -1, pageWidth, pageHeight] : [0, 1, -1, 0, pageHeight, 0];
  return [
    ra * a + rc * b, rb * a + rd * b,
    ra * c + rc * d, rb * c + rd * d,
    ra * e + rc * f + re, rb * e + rd * f + rf,
  ];
}
