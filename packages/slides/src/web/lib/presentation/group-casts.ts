/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The shadow and the glow a group casts as one object (`p:grpSpPr/a:effectLst`,
 * API readings row 1340 `groupOwnEffects`): which of a slide's groups cast any,
 * from which members, and under which of them it is laid.
 *
 * PowerPoint casts them from the outline of the whole group, so none falls on
 * a member of it: the layer lies under the group's lowest member, in the
 * slide's paint order (every block is drawn at z 0, in document order). Nested
 * groups each cast their own, the outer one from the inner one's members too.
 *
 * The receipt names its group by the member's own id for it (`groupId`,
 * `groupPath`): a group taken apart is no longer named and casts nothing, and
 * one made anew has an id of its own.
 */
import type { PresentationBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { blockGroupId, blockGroupPath } from "@mrnote/core/web/lib/presentation-crop-group.ts";
import type { BlockPlayState } from "./block-play";

export interface PresentationGroupCast {
  /** The group's id. */
  readonly group: string;
  /** `shapeEffects`' own model: an outer `shadow`, a `glow`. */
  readonly effects: Readonly<Record<string, unknown>>;
  /** Every block of the group that is drawn, in paint order. */
  readonly members: readonly PresentationBlock[];
}

interface Receipt {
  readonly group?: unknown;
  readonly effects?: unknown;
}

const receiptsOf = (block: PresentationBlock): readonly Receipt[] | null => {
  const held = (block as { source?: { nativeGroupEffects?: unknown } | null }).source?.nativeGroupEffects;
  return Array.isArray(held) && held.length ? (held as Receipt[]) : null;
};

const NONE: ReadonlyMap<string, readonly PresentationGroupCast[]> = new Map();

/**
 * The casts of a slide's blocks (in paint order), by the block each is laid
 * under, the outer group's first. One shared empty map for the slides that
 * have none: nothing is looked at but each block's receipt.
 */
export function presentationGroupCasts(
  blocks: readonly PresentationBlock[],
  drawn: (block: PresentationBlock) => boolean = () => true,
): ReadonlyMap<string, readonly PresentationGroupCast[]> {
  const stated = new Map<string, Readonly<Record<string, unknown>>>();
  for (const block of blocks) {
    const receipts = receiptsOf(block);
    if (!receipts) continue;
    const chain = chainOf(block);
    for (const { group, effects } of receipts) {
      if (typeof group === "string" && chain.includes(group) && effects && typeof effects === "object" && !stated.has(group)) {
        stated.set(group, effects as Readonly<Record<string, unknown>>);
      }
    }
  }
  if (!stated.size) return NONE;
  const members = new Map<string, { depth: number; blocks: PresentationBlock[] }>();
  for (const block of blocks) {
    chainOf(block).forEach((group, depth) => {
      if (!stated.has(group) || !drawn(block)) return;
      const held = members.get(group);
      if (held) held.blocks.push(block);
      else members.set(group, { depth, blocks: [block] });
    });
  }
  const under = new Map<string, PresentationGroupCast[]>();
  for (const [group, held] of [...members].sort((a, b) => a[1].depth - b[1].depth)) {
    const lowest = held.blocks[0]!.id;
    const cast = { group, effects: stated.get(group)!, members: held.blocks };
    const laid = under.get(lowest);
    if (laid) laid.push(cast);
    else under.set(lowest, [cast]);
  }
  return under;
}

/** The groups a block sits in, outermost first. */
function chainOf(block: PresentationBlock): readonly string[] {
  const outer = blockGroupId(block as never);
  return outer ? [outer, ...blockGroupPath(block as never)] : [];
}

/**
 * Whether a block stands in the show as the slide has it: not waiting for its
 * entrance, not being animated, and held in nothing an effect left on it. A
 * group's cast does not move with its members, so it is drawn while all of
 * them do -- never before one is there, nor behind one that is moving.
 */
export function presentationBlockIsSettled(play: BlockPlayState | undefined): boolean {
  if (!play?.timelineControlled) return true;
  return (
    play.visible &&
    !play.animate &&
    !play.effects?.length &&
    !play.motionKeyframe &&
    !play.settledMotionTranslate &&
    !play.settledTransform &&
    !play.settledOpacity &&
    !play.settledRecipeStyle &&
    play.afterHideAtMs === undefined
  );
}
