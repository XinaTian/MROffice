/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Which way a 3-D Format depth (`a:sp3d@extrusionH`) runs behind its face under
 * a 3-D Rotation camera: the one answer a shape's walls and the words' of a
 * WordArt are drawn by.
 */

const OBLIQUE_DEPTH_SCALE = 0.39;






const LEGACY_OBLIQUE_DEPTH_SCALE = 0.55;
/** Oblique cameras look at the face square on and slant the depth (unit direction). */
const OBLIQUE_DEPTH: Readonly<Record<string, readonly [number, number]>> = {
  obliqueTopLeft: [-1, -1],
  obliqueTop: [0, -1],
  obliqueTopRight: [1, -1],
  obliqueLeft: [-1, 0],
  obliqueRight: [1, 0],
  obliqueBottomLeft: [-1, 1],
  obliqueBottom: [0, 1],
  obliqueBottomRight: [1, 1],
  legacyObliqueTopLeft: [-1, -1],
  legacyObliqueTop: [0, -1],
  legacyObliqueTopRight: [1, -1],
  legacyObliqueLeft: [-1, 0],
  legacyObliqueRight: [1, 0],
  legacyObliqueBottomLeft: [-1, 1],
  legacyObliqueBottom: [0, 1],
  legacyObliqueBottomRight: [1, 1],
};

/**
 * Where the back of a solid `depthPx` deep stands from its face under an
 * oblique camera, px on the slide; null for any other camera. PowerPoint's
 * oblique projection draws the depth at about 0.39 of its length (measured:
 * 30 pt deep, Oblique: Bottom Right, 7.5 / 9 pt).
 */
export function obliqueDepthOffset(camera: string, depthPx: number): [number, number] | null {
  const way = OBLIQUE_DEPTH[camera];
  if (!way) return null;
  const slant = camera.startsWith("legacy") ? LEGACY_OBLIQUE_DEPTH_SCALE : OBLIQUE_DEPTH_SCALE;
  const scale = (depthPx * slant) / Math.hypot(way[0], way[1]);
  return [way[0] * scale, way[1] * scale];
}

/**
 * The same under a camera that turns the face, in the face's own plane before
 * the CSS turn `rotateZ(z) rotateX(-y) rotateY(x)` (degrees) is applied to it:
 * the turned depth vector taken back through the turn. Null when the camera
 * faces the solid (its walls are hidden behind the face), or sees it edge on.
 */
export function turnedDepthOffset(angles: readonly [number, number, number], depthPx: number): [number, number] | null {
  const rad = Math.PI / 180;
  const beta = angles[0] * rad;
  const alpha = -angles[1] * rad;
  const gamma = angles[2] * rad;
  const [sb, cb, sa, ca, sg, cg] = [Math.sin(beta), Math.cos(beta), Math.sin(alpha), Math.cos(alpha), Math.sin(gamma), Math.cos(gamma)];
  // The depth vector (into the page) on the screen.
  const sx = -depthPx * (sb * cg + cb * sa * sg);
  const sy = -depthPx * (sb * sg - cb * sa * cg);
  if (Math.hypot(sx, sy) < 0.5) return null;
  // The plane's own axes on the screen.
  const ax = cb * cg - sb * sa * sg;
  const ay = cb * sg + sb * sa * cg;
  const bx = -ca * sg;
  const by = ca * cg;
  const det = ax * by - bx * ay;
  // Seen edge on, the plane's turn cannot be undone; the walls are not drawn.
  if (Math.abs(det) < 0.05) return null;
  const lx = (by * sx - bx * sy) / det;
  const ly = (-ay * sx + ax * sy) / det;
  return [lx, ly];
}

/** Where `ST_LightRigDirection` puts the light, clockwise from the top. */
export const LIGHT_DIRECTION_DEG: Readonly<Record<string, number>> = {
  t: 0, tr: 45, r: 90, br: 135, b: 180, bl: 225, l: 270, tl: 315,
};










export const WALL_LIGHTS: readonly (readonly [azimuth: number, strength: number])[] = [
  [270, 0.63],
  [90, 0.845],
  [180, 0.47],
];
export const WALL_AMBIENT = 0.115;








export function depthWallShare(dx: number, dy: number, lightTurn: number): number {
  const facing = (azimuth: number) =>
    WALL_AMBIENT +
    WALL_LIGHTS.reduce(
      (sum, [light, strength]) => sum + strength * Math.max(0, Math.cos(((azimuth - light - lightTurn) * Math.PI) / 180)),
      0,
    );
  const across = (dx * dx) / (dx * dx + dy * dy);
  return Math.min(1, across * facing(dx > 0 ? 0 : 180) + (1 - across) * facing(dy < 0 ? 270 : 90));
}
