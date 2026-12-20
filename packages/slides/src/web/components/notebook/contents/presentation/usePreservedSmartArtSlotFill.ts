/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useContext, useEffect, useState } from "react";

import { smartArtPictureSrc } from "@mrnote/core/web/lib/office-smartart/picture.ts";
import { officePictureNaturalSize } from "@mrnote/core/web/lib/office-picture-fill-options.ts";
import {
  officeCropToFillRect,
  preservedSmartArtSlotMedia,
  readPreservedSlotPicture,
  slotPictureInDuotone,
} from "@mrnote/core/web/lib/office-smartart/preserved-slot-pictures.ts";
import {
  smartArtDisplaySide,
  smartArtSlotMediaAddress,
  type SmartArtSlotMedia,
} from "@mrnote/core/web/lib/office-smartart/slot-media-client.ts";
import { PresentationPageIdContext } from "./PresentationMediaContent";

const asRecord = (value: unknown): Record<string, unknown> | null =>
  value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : null;

/** The picture fill for `block`, or `null` (no slot, no page, or no answer yet). */
export function usePreservedSmartArtSlotFill(block: { source?: unknown }): Readonly<Record<string, unknown>> | null {
  const pageId = useContext(PresentationPageIdContext);
  const view = asRecord(asRecord(block.source)?.nativeSmartArtView);
  const slot = view ? readPreservedSlotPicture(view.pictureSlot) : null;
  const address = slot ? smartArtSlotMediaAddress(view) : null;
  const dataPart = address?.dataPart ?? null;
  const dataFingerprint = address?.dataFingerprint ?? null;
  
  // 1.7 to 4.2 MB, and not one was drawn).
  const displaySide = smartArtDisplaySide(asRecord(view?.frameEmu));
  const [answer, setAnswer] = useState<{ key: string; media: SmartArtSlotMedia | null } | null>(null);
  const key = pageId && dataPart && dataFingerprint ? `${pageId}\u0000${dataPart}\u0000${dataFingerprint}` : null;
  useEffect(() => {
    if (!key || !pageId || !dataPart || !dataFingerprint) return;
    let live = true;
    void preservedSmartArtSlotMedia({ pageId, dataPart, dataFingerprint, displaySide }).then((media) => {
      if (live) setAnswer({ key, media });
    });
    return () => {
      live = false;
    };
  }, [key, pageId, dataPart, dataFingerprint, displaySide]);
  const own = slot && key && answer?.key === key ? smartArtPictureSrc(answer.media?.[slot.embed]) : null;
  const [first, second] = slot?.duotone ?? [];
  const [recoloured, setRecoloured] = useState<{ own: string; first: string; second: string; url: string } | null>(null);
  useEffect(() => {
    if (!own || !first || !second) return;
    let live = true;
    void slotPictureInDuotone(own, [first, second]).then((url) => {
      if (live) setRecoloured({ own, first, second, url });
    });
    return () => {
      live = false;
    };
  }, [own, first, second]);
  if (!slot || !own) return null;
  const url = !first
    ? own
    : recoloured?.own === own && recoloured.first === first && recoloured.second === second
      ? recoloured.url
      : null;
  if (!url) return null;
  // A texture: the picture tiled at its own size (`a:tile`, row 1184), as the
  // slide draws a shape's own tiled picture fill.
  if (slot.tile) return { url, fit: "tile", tile: slot.tile };
  // A picture placeholder is filled as Windows PowerPoint lays it out on
  // open: cropped to fill, centred (`officeCropToFillRect`); until its size is
  // read, the centred cover it comes to.
  if (slot.cropToFill) {
    const box = asRecord(block);
    const rect = officeCropToFillRect(officePictureNaturalSize(url), {
      width: Number(box?.width) || 0,
      height: Number(box?.height) || 0,
    });
    return rect && (rect.l || rect.t || rect.r || rect.b)
      ? { url, fit: "cover", fillRect: rect }
      : { url, fit: "cover" };
  }
  const { l, t, r, b } = slot.fillRect;
  // Office stretches the picture over the shape (`a:stretch/a:fillRect`),
  // which the slide's picture fill spells `cover`, as an imported shape's own
  // stretched picture is read; stated offsets inset it.
  return { url, fit: "cover", ...(l || t || r || b ? { fillRect: { l, t, r, b } } : {}) };
}
