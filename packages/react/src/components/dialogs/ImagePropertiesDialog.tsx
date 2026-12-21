/**
 * Image Properties Dialog
 *
 * Modal for editing image properties:
 * - Alt text for accessibility
 * - Border/outline style, color, and width
 */

import { type JSX, useId, useState } from "react";

import { panic } from "better-result";
import { useTranslations } from "use-intl";

import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";

import { useFolioUI } from "../../ui/folio-ui";
import { useCloseOnDialogOpenChange } from "./dialogChrome";

// ============================================================================
// TYPES
// ============================================================================

export type ImagePropertiesData = {
  alt?: string;
  borderWidth?: number;
  borderColor?: string;
  borderStyle?: string;
};

export type ImagePropertiesDialogProps = {
  isOpen: boolean;
  onClose: () => void;
  /** What became of the edit: the dialog stays open on a refusal. */
  onApply: (data: ImagePropertiesData) => DocumentEditOutcome;
  currentData?: ImagePropertiesData;
};

// ============================================================================
// COMPONENT
// ============================================================================

export function ImagePropertiesDialog(
  props: ImagePropertiesDialogProps,
): JSX.Element | null {
  if (!props.isOpen) {
    return null;
  }
  return (
    <ImagePropertiesDialogForm
      key={JSON.stringify(props.currentData)}
      {...props}
    />
  );
}

function ImagePropertiesDialogForm({
  isOpen,
  onClose,
  onApply,
  currentData,
}: ImagePropertiesDialogProps) {
  const {
    Root: Dialog,
    Portal: DialogPortal,
    Backdrop: DialogBackdrop,
    Popup: DialogPopup,
    Title: DialogTitle,
    Close: DialogClose,
  } = useFolioUI().Dialog;
  const handleOpenChange = useCloseOnDialogOpenChange(onClose);
  const t = useTranslations("folio");
  const id = useId();
  const [alt, setAlt] = useState(currentData?.alt ?? "");
  const [borderWidth, setBorderWidth] = useState(currentData?.borderWidth ?? 0);
  const [borderColor, setBorderColor] = useState(
    currentData?.borderColor ?? "#000000",
  );
  const [borderStyle, setBorderStyle] = useState(
    currentData?.borderStyle ?? "solid",
  );

  const handleApply = () => {
    const outcome = onApply({
      ...(alt ? { alt } : {}),
      ...(borderWidth > 0 ? { borderWidth, borderColor, borderStyle } : {}),
    });
    switch (outcome.type) {
      case "applied":
      case "unchanged":
        onClose();
        return outcome;
      // The editor has told the user why; the dialog stays open.
      case "refused":
        return outcome;
      default:
        outcome satisfies never;
        return panic("Unhandled picture edit outcome");
    }
  };

  const labelCls = "w-[60px] text-muted-foreground text-xs";
  const inputCls =
    "border-input bg-background text-foreground flex-1 rounded border px-1.5 py-1 text-xs outline-none";
  const sectionLabelCls = "text-foreground text-[13px] font-semibold";
  const fieldIds = {
    borderWidth: `${id}-img-border-width`,
    borderStyle: `${id}-img-border-style`,
    borderColor: `${id}-img-border-color`,
  };

  return (
    <Dialog open={isOpen} onOpenChange={handleOpenChange}>
      <DialogPortal>
        <DialogBackdrop className="fixed inset-0 z-[10000] bg-black/50" />
        <DialogPopup className="bg-popover fixed start-1/2 top-1/2 z-[10001] w-full max-w-[440px] min-w-[380px] -translate-x-1/2 -translate-y-1/2 rounded-lg border shadow-xl">
          <DialogTitle className="border-b px-5 py-3 text-base font-semibold">
            {t("dialogs.imageProperties.title")}
          </DialogTitle>

          <div className="flex flex-col gap-4 px-5 py-4">
            {/* Alt Text */}
            <div className="flex flex-col gap-2">
              <div className={sectionLabelCls}>
                {t("dialogs.imageProperties.altText")}
              </div>
              <textarea
                className="border-input bg-background text-foreground font-[inherit] min-h-[60px] resize-y rounded border px-1.5 py-1 text-xs outline-none"
                value={alt}
                onChange={(e) => setAlt(e.target.value)}
                placeholder={t("dialogs.imageProperties.altTextPlaceholder")}
              />
            </div>

            {/* Border / Outline */}
            <div className="flex flex-col gap-2">
              <div className={sectionLabelCls}>
                {t("dialogs.imageProperties.border")}
              </div>
              <div className="flex items-center gap-2">
                <label htmlFor={fieldIds.borderWidth} className={labelCls}>
                  {t("dialogs.imageProperties.width")}
                </label>
                <input
                  id={fieldIds.borderWidth}
                  type="number"
                  className={`${inputCls} max-w-[80px]`}
                  min={0}
                  max={20}
                  step={0.5}
                  value={borderWidth}
                  onChange={(e) => setBorderWidth(Number(e.target.value) || 0)}
                />
                <span className="text-muted-foreground text-xs">px</span>
              </div>
              <div className="flex items-center gap-2">
                <label htmlFor={fieldIds.borderStyle} className={labelCls}>
                  {t("dialogs.imageProperties.style")}
                </label>
                <select
                  id={fieldIds.borderStyle}
                  className={inputCls}
                  value={borderStyle}
                  onChange={(e) => setBorderStyle(e.target.value)}
                >
                  <option value="solid">
                    {t("dialogs.imageProperties.borderStyles.solid")}
                  </option>
                  <option value="dashed">
                    {t("dialogs.imageProperties.borderStyles.dashed")}
                  </option>
                  <option value="dotted">
                    {t("dialogs.imageProperties.borderStyles.dotted")}
                  </option>
                  <option value="double">
                    {t("dialogs.imageProperties.borderStyles.double")}
                  </option>
                  <option value="groove">
                    {t("dialogs.imageProperties.borderStyles.groove")}
                  </option>
                  <option value="ridge">
                    {t("dialogs.imageProperties.borderStyles.ridge")}
                  </option>
                  <option value="inset">
                    {t("dialogs.imageProperties.borderStyles.inset")}
                  </option>
                  <option value="outset">
                    {t("dialogs.imageProperties.borderStyles.outset")}
                  </option>
                </select>
              </div>
              <div className="flex items-center gap-2">
                <label htmlFor={fieldIds.borderColor} className={labelCls}>
                  {t("dialogs.imageProperties.color")}
                </label>
                <input
                  id={fieldIds.borderColor}
                  type="color"
                  value={borderColor}
                  onChange={(e) => setBorderColor(e.target.value)}
                  className="border-input h-6 w-8 cursor-pointer rounded border p-0"
                />
                <input
                  type="text"
                  className={`${inputCls} max-w-[90px]`}
                  value={borderColor}
                  onChange={(e) => setBorderColor(e.target.value)}
                />
              </div>
              {borderWidth > 0 && (
                <div
                  className="text-muted-foreground mt-1 rounded p-2 text-center text-[11px]"
                  style={{
                    border: `${borderWidth}px ${borderStyle} ${borderColor}`,
                  }}
                >
                  {t("dialogs.imageProperties.preview")}
                </div>
              )}
            </div>
          </div>

          <div className="flex justify-end gap-2 border-t px-5 py-3">
            <DialogClose className="border-input rounded border px-4 py-1.5 text-[13px]">
              {t("common.cancel")}
            </DialogClose>
            <button
              className="bg-primary text-primary-foreground rounded px-4 py-1.5 text-[13px] font-medium"
              onClick={handleApply}
              type="button"
            >
              {t("common.apply")}
            </button>
          </div>
        </DialogPopup>
      </DialogPortal>
    </Dialog>
  );
}
