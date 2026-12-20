"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The drawn progress bar of the PDF dialogs (Translate Document, OCR, the
 * Office conversion): a track in the dialog's border colour and a fill in the
 * accent, in place of the system's <progress>. `percent` null is a job whose
 * length is not known yet: the whole track pulses.
 */
export function PdfDialogProgressBar({
  percent,
  label,
  className,
  testId,
}: {
  readonly percent: number | null;
  readonly label: string;
  readonly className?: string;
  readonly testId?: string;
}): React.JSX.Element {
  const known = percent !== null && Number.isFinite(percent);
  const value = known ? Math.min(100, Math.max(0, Math.round(percent))) : null;
  return (
    <div
      role="progressbar"
      aria-valuemin={0}
      aria-valuemax={100}
      aria-valuenow={value ?? undefined}
      aria-label={label}
      data-testid={testId}
      className={`h-2 w-full overflow-hidden rounded-full bg-[var(--office-dialog-border,#e5e7eb)]${className ? ` ${className}` : ""}`}
    >
      <div
        className={`h-full rounded-full bg-[var(--office-accent,#2563eb)] transition-[width] duration-500${value === null ? " animate-pulse opacity-60" : ""}`}
        style={{ width: value === null ? "100%" : `${Math.max(4, value)}%` }}
      />
    </div>
  );
}
