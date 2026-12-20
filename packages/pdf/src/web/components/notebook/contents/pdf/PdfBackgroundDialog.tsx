"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Choosing a page background: colour or image, opacity, fit, and which pages.
 *
 * The dialog only collects the choice — the host fetches the bytes and applies
 * it, exactly like the other page operations. Remove is offered here too,
 * because "take the background off" is the same decision surface as "put one
 * on", and hiding it elsewhere means nobody finds it.
 */

import { useTranslations } from "@mrnote/core/host/next-intl.tsx";
import { useEffect, useRef, useState, type RefObject } from "react";

import { OfficeColorPalettePopover } from "@mrnote/core/web/components/office-ribbon/OfficeColorPalettePopover.tsx";
import { OfficeDialogShell } from "@mrnote/core/web/components/office-ribbon/OfficeDialogShell.tsx";
import { OfficeDraftNumberInput } from "@mrnote/core/web/components/office-ribbon/OfficeDraftNumberInput.tsx";
import { officeDialogParts as parts } from "@mrnote/core/web/components/office-ribbon/officeDialogChrome.tsx";

import type { PageBackgroundFit } from "@/lib/pdf/page-background";
import { validateRangeSpec } from "../../../../lib/pdf/range-spec";

import styles from "./PdfDecorationDialog.module.css";

export type PdfBackgroundScope = "all" | "page" | "range";

export interface PdfBackgroundSelection {
  /** Empty means every page. */
  pages: number[];
  color?: string;
  opacity: number;
  image?: File;
  imageFit: PageBackgroundFit;
}

export interface PdfBackgroundDialogProps {
  open: boolean;
  currentPage: number;
  totalPages: number;
  /** The current document carries one of our backgrounds already. */
  hasBackground: boolean;
  busy?: boolean;
  onApply: (selection: PdfBackgroundSelection) => void;
  onRemove: () => void;
  onCancel: () => void;
  returnFocusRef?: RefObject<HTMLElement | null>;
  container?: HTMLElement | null;
}

/** A small palette; the button next to it opens the shared one. */
const PRESETS = [
  "#ffffff",
  "#f7f3e8",
  "#fdf6e3",
  "#eef4ee",
  "#e8f0f7",
  "#f4e8f0",
  "#1f2430",
] as const;

export default function PdfBackgroundDialog({
  open,
  currentPage,
  totalPages,
  hasBackground,
  busy = false,
  onApply,
  onRemove,
  onCancel,
  returnFocusRef,
  container,
}: PdfBackgroundDialogProps) {
  const t = useTranslations("console-notebooks");
  const [color, setColor] = useState<string>("#f7f3e8");
  const [useColor, setUseColor] = useState(true);
  const [opacity, setOpacity] = useState(1);
  const [image, setImage] = useState<File | null>(null);
  const [imageFit, setImageFit] = useState<PageBackgroundFit>("fit");
  const [scope, setScope] = useState<PdfBackgroundScope>("all");
  const [rangeSpec, setRangeSpec] = useState("");
  const [imagePreviewUrl, setImagePreviewUrl] = useState<string | null>(null);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const customColorRef = useRef<HTMLButtonElement | null>(null);
  const firstFieldRef = useRef<HTMLInputElement | null>(null);
  const fileRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!open) return;
    setScope("all");
    setRangeSpec("");
    setImage(null);
  }, [open]);

  useEffect(() => {
    if (
      !image ||
      typeof URL === "undefined" ||
      typeof URL.createObjectURL !== "function"
    ) {
      setImagePreviewUrl(null);
      return;
    }
    const nextUrl = URL.createObjectURL(image);
    setImagePreviewUrl(nextUrl);
    return () => URL.revokeObjectURL(nextUrl);
  }, [image]);

  const rangePages =
    scope === "range" ? validateRangeSpec(rangeSpec, totalPages).pages : [];
  const rangeInvalid = scope === "range" && rangePages.length === 0;
  const nothingChosen = !useColor && !image;
  const customColorChosen = !PRESETS.some((preset) => preset === color);

  const submit = () => {
    if (busy || rangeInvalid || nothingChosen) return;
    onApply({
      pages:
        scope === "all" ? [] : scope === "page" ? [currentPage] : rangePages,
      ...(useColor ? { color } : {}),
      opacity,
      ...(image ? { image } : {}),
      imageFit,
    });
  };

  return (
    <OfficeDialogShell
      open={open}
      title={t("pdfViewer.background")}
      
      description={null}
      defaultActionLabel={
        <span data-testid="pdf-background-apply">
          {t("pdfViewer.backgroundApply")}
        </span>
      }
      cancelActionLabel={
        <span data-testid="pdf-background-close">
          {t("pdfViewer.backgroundClose")}
        </span>
      }
      onDefaultAction={submit}
      onCancel={onCancel}
      defaultActionDisabled={rangeInvalid || nothingChosen}
      busy={busy}
      busyActionLabel={
        <span data-testid="pdf-background-apply">
          {t("pdfViewer.backgroundApply")}
        </span>
      }
      initialFocusRef={firstFieldRef}
      returnFocusRef={returnFocusRef}
      container={container}
      className={styles.dialog}
      testIdPrefix="pdf-background"
    >
      <div className={styles.layout}>
        <div className={styles.form}>
          <fieldset className={styles.sourceFieldset}>
            <legend style={{ position: "absolute", width: 1, height: 1, margin: -1, padding: 0, overflow: "hidden", clip: "rect(0 0 0 0)", whiteSpace: "nowrap", border: 0 }}>{t("pdfViewer.backgroundColor")}</legend>
            <label className={styles.checkboxField}>
              <input
                ref={firstFieldRef}
                type="checkbox"
                checked={useColor}
                onChange={(event) => setUseColor(event.target.checked)}
                data-testid="pdf-background-use-color"
              />
              <span>{t("pdfViewer.backgroundColor")}</span>
            </label>
            {

}
            <div
              className={styles.sourceChoices}
              role="radiogroup"
              aria-label={t("pdfViewer.backgroundColor")}
              style={{ flexWrap: "wrap", gap: 0 }}
            >
              {PRESETS.map((preset) => (
                <button
                  key={preset}
                  type="button"
                  role="radio"
                  aria-label={preset}
                  aria-checked={color === preset}
                  data-testid={`pdf-background-preset-${preset.slice(1)}`}
                  onClick={() => {
                    setColor(preset);
                    setUseColor(true);
                  }}
                  style={{
                    display: "inline-flex",
                    alignItems: "center",
                    justifyContent: "center",
                    width: 44,
                    height: 44,
                    border: 0,
                    background: "transparent",
                    padding: 0,
                    cursor: "pointer",
                  }}
                >
                  <span
                    aria-hidden
                    style={{
                      width: 26,
                      height: 26,
                      borderRadius: 5,
                      background: preset,
                      border:
                        color === preset
                          ? "2px solid var(--office-dialog-accent)"
                          : "1px solid var(--office-dialog-control-border)",
                    }}
                  />
                </button>
              ))}
              {/* Any other colour: the shared palette (theme and standard
                  colours, recent ones, More Colors), under its own button. */}
              <button
                ref={customColorRef}
                type="button"
                aria-label={t("pdfViewer.backgroundCustomColor")}
                aria-haspopup="dialog"
                aria-expanded={paletteOpen}
                title={t("pdfViewer.backgroundCustomColor")}
                data-testid="pdf-background-custom-color"
                onClick={() => setPaletteOpen((value) => !value)}
                style={{
                  display: "inline-flex",
                  alignItems: "center",
                  justifyContent: "center",
                  width: 44,
                  height: 44,
                  border: 0,
                  background: "transparent",
                  padding: 0,
                  cursor: "pointer",
                }}
              >
                <span
                  aria-hidden
                  data-chrome-preview
                  style={{
                    width: 26,
                    height: 26,
                    borderRadius: 5,
                    background: color,
                    border: customColorChosen
                      ? "2px solid var(--office-dialog-accent)"
                      : "1px solid var(--office-dialog-control-border)",
                  }}
                />
              </button>
              {paletteOpen ? (
                <OfficeColorPalettePopover
                  anchorRef={customColorRef}
                  value={color}
                  labels={{
                    themeColors: t("pdf.decoration.themeColors"),
                    standardColors: t("pdf.decoration.standardColors"),
                    recentColors: t("pdf.decoration.recentColors"),
                    moreColors: t("pdf.decoration.moreColors"),
                  }}
                  onPick={(value) => {
                    if (value) {
                      setColor(value.toLowerCase());
                      setUseColor(true);
                    }
                    setPaletteOpen(false);
                  }}
                  onDismiss={() => setPaletteOpen(false)}
                  testIdPrefix="pdf-background-custom-color"
                />
              ) : null}
            </div>
          </fieldset>

          <fieldset className={styles.sourceFieldset}>
            <legend style={{ position: "absolute", width: 1, height: 1, margin: -1, padding: 0, overflow: "hidden", clip: "rect(0 0 0 0)", whiteSpace: "nowrap", border: 0 }}>{t("pdfViewer.backgroundPickImage")}</legend>
            {/* A long file name is cut short with an ellipsis (its whole
                name in the tooltip); Clear keeps its own width beside it. */}
            <div className={`${styles.imageSource} ${styles.imageSourceChosen}`}>
              <button
                type="button"
                className={`${parts.compactButton} ${styles.imagePickButton}`}
                onClick={() => fileRef.current?.click()}
                data-testid="pdf-background-pick-image"
                title={image ? image.name : undefined}
              >
                <span className={styles.imagePickLabel}>
                  {image
                    ? t("pdfViewer.backgroundImageChosen", { name: image.name })
                    : t("pdfViewer.backgroundPickImage")}
                </span>
              </button>
              {image ? (
                <button
                  type="button"
                  className={parts.compactButton}
                  onClick={() => setImage(null)}
                  data-testid="pdf-background-clear-image"
                >
                  {t("pdfViewer.backgroundClearImage")}
                </button>
              ) : null}
              <input
                ref={fileRef}
                type="file"
                accept="image/png,image/jpeg"
                className="hidden"
                data-testid="pdf-background-image-file"
                onChange={(event) => {
                  const file = event.target.files?.[0] ?? null;
                  event.target.value = "";
                  if (file) setImage(file);
                }}
              />
            </div>
            {image ? (
              <div className={styles.sourceChoices}>
                {(["fit", "stretch"] as const).map((mode) => (
                  <label key={mode} className="min-h-11">
                    <span className="relative size-4 shrink-0">
                      <input
                          type="radio"
                          name="pdf-background-fit"
                          checked={imageFit === mode}
                          onChange={() => setImageFit(mode)}
                          data-testid={`pdf-background-fit-${mode}`}
                        className={`${parts.markInput} absolute -left-3 -top-3.5 size-11 cursor-pointer`}
                      />
                      <span
                        aria-hidden
                        className={`${parts.mark} pointer-events-none absolute inset-0 inline-flex size-4 items-center justify-center`}
                        data-shape="radio"
                      />
                    </span>
                    <span>{t(`pdfViewer.backgroundFit_${mode}`)}</span>
                  </label>
                ))}
              </div>
            ) : null}
          </fieldset>

          <label className={styles.field}>
            <span>{t("pdfViewer.backgroundOpacity")}</span>
            <span className={`${parts.measure} max-w-[8rem]`}>
              <OfficeDraftNumberInput
                flagOutOfRange
                min={10}
                max={100}
                step={5}
                value={Math.round(opacity * 100)}
                format={(percent) => String(percent)}
                parse={(text) => {
                  const percent = Number.parseFloat(text);
                  return Number.isFinite(percent) ? percent : null;
                }}
                onCommit={(percent) => {
                  if (percent === null) return;
                  setOpacity(Math.round(Math.min(100, Math.max(10, percent))) / 100);
                }}
                testId="pdf-background-opacity"
              />
              <span aria-hidden>%</span>
            </span>
          </label>

          <fieldset className={styles.geometryFieldset}>
            <legend>{t("pdfViewer.backgroundScope")}</legend>
            <div
              className={styles.sourceChoices}
              role="radiogroup"
              aria-label={t("pdfViewer.backgroundScope")}
            >
              {(["all", "page", "range"] as const).map((value) => (
                <label key={value} className="min-h-11">
                  <span className="relative size-4 shrink-0">
                    <input
                        type="radio"
                        name="pdf-background-scope"
                        checked={scope === value}
                        onChange={() => setScope(value)}
                        data-testid={`pdf-background-scope-${value}`}
                      className={`${parts.markInput} absolute -left-3 -top-3.5 size-11 cursor-pointer`}
                    />
                    <span
                      aria-hidden
                      className={`${parts.mark} pointer-events-none absolute inset-0 inline-flex size-4 items-center justify-center`}
                      data-shape="radio"
                    />
                  </span>
                  <span>
                    {value === "page"
                      ? t("pdfViewer.backgroundScopePage", {
                          page: currentPage,
                        })
                      : t(
                          value === "all"
                            ? "pdfViewer.backgroundScopeAll"
                            : "pdfViewer.backgroundScopeRange",
                        )}
                  </span>
                </label>
              ))}
            </div>
            {scope === "range" ? (
              <label className={styles.field}>
                <span>{t("pdfViewer.backgroundScopeRange")}</span>
                <input
                  type="text"
                  value={rangeSpec}
                  placeholder="1-3,5"
                  onChange={(event) => setRangeSpec(event.target.value)}
                  aria-invalid={rangeInvalid}
                  data-testid="pdf-background-range"
                />
              </label>
            ) : null}
          </fieldset>

          {hasBackground ? (
            <button
              type="button"
              className={`${parts.compactButton} ${styles.removeButton}`}
              onClick={onRemove}
              disabled={busy}
              data-testid="pdf-background-remove"
            >
              {t("pdfViewer.backgroundRemove")}
            </button>
          ) : null}
        </div>

        <div className={styles.previewPanel}>
          <strong>{t("pdfViewer.background")}</strong>
          <div
            className={styles.previewPage}
            data-testid="pdf-background-preview"
          >
            <div
              aria-hidden="true"
              style={{
                position: "absolute",
                inset: 0,
                opacity,
                backgroundColor: useColor ? color : "transparent",
                backgroundImage: imagePreviewUrl
                  ? `url(${imagePreviewUrl})`
                  : undefined,
                backgroundPosition: "center",
                backgroundRepeat: "no-repeat",
                backgroundSize:
                  imageFit === "stretch" ? "100% 100%" : "contain",
              }}
            />
            <div className={styles.previewText} aria-hidden="true" />
          </div>
          <span>
            {t("pdfViewer.backgroundScopePage", { page: currentPage })} /{" "}
            {totalPages}
          </span>
        </div>
      </div>
    </OfficeDialogShell>
  );
}
