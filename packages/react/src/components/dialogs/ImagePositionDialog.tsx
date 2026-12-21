/**
 * Image Position Dialog
 *
 * Modal for editing image positioning settings:
 * - Horizontal: alignment or offset, relative to page/column/margin/paragraph
 * - Vertical: alignment or offset, relative to page/margin/paragraph/line
 * - Distance from text (top/bottom/left/right)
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

export type ImagePositionData = {
  horizontal?: {
    relativeTo?: string;
    posOffset?: number;
    align?: string;
  };
  vertical?: {
    relativeTo?: string;
    posOffset?: number;
    align?: string;
  };
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
};

export type ImagePositionDialogProps = {
  isOpen: boolean;
  onClose: () => void;
  /** What became of the edit: the dialog stays open on a refusal. */
  onApply: (data: ImagePositionData) => DocumentEditOutcome;
  currentData?: ImagePositionData;
};

// ============================================================================
// COMPONENT
// ============================================================================

export function ImagePositionDialog(
  props: ImagePositionDialogProps,
): JSX.Element | null {
  if (!props.isOpen) {
    return null;
  }
  return (
    <ImagePositionDialogForm
      key={JSON.stringify(props.currentData)}
      {...props}
    />
  );
}

function ImagePositionDialogForm({
  isOpen,
  onClose,
  onApply,
  currentData,
}: ImagePositionDialogProps) {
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
  const [hMode, setHMode] = useState<"align" | "offset">(
    currentData?.horizontal?.align ||
      currentData?.horizontal?.posOffset === undefined
      ? "align"
      : "offset",
  );
  const [hAlign, setHAlign] = useState(
    currentData?.horizontal?.align ?? "center",
  );
  const [hRelativeTo, setHRelativeTo] = useState(
    currentData?.horizontal?.relativeTo ?? "column",
  );
  const [hOffset, setHOffset] = useState(
    currentData?.horizontal?.posOffset ?? 0,
  );

  const [vMode, setVMode] = useState<"align" | "offset">(
    currentData?.vertical?.align ||
      currentData?.vertical?.posOffset === undefined
      ? "align"
      : "offset",
  );
  const [vAlign, setVAlign] = useState(currentData?.vertical?.align ?? "top");
  const [vRelativeTo, setVRelativeTo] = useState(
    currentData?.vertical?.relativeTo ?? "paragraph",
  );
  const [vOffset, setVOffset] = useState(currentData?.vertical?.posOffset ?? 0);

  const [distTop, setDistTop] = useState(currentData?.distTop ?? 0);
  const [distBottom, setDistBottom] = useState(currentData?.distBottom ?? 0);
  const [distLeft, setDistLeft] = useState(currentData?.distLeft ?? 0);
  const [distRight, setDistRight] = useState(currentData?.distRight ?? 0);

  const handleApply = () => {
    const data: ImagePositionData = {};
    data.horizontal = {
      relativeTo: hRelativeTo,
      ...(hMode === "align" ? { align: hAlign } : { posOffset: hOffset }),
    };
    data.vertical = {
      relativeTo: vRelativeTo,
      ...(vMode === "align" ? { align: vAlign } : { posOffset: vOffset }),
    };
    data.distTop = distTop;
    data.distBottom = distBottom;
    data.distLeft = distLeft;
    data.distRight = distRight;
    const outcome = onApply(data);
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

  const labelCls = "w-[75px] text-muted-foreground text-xs";
  const inputCls =
    "border-input bg-background text-foreground flex-1 rounded border px-1.5 py-1 text-xs outline-none";
  const sectionLabelCls = "text-foreground text-[13px] font-semibold";
  const distLabelCls = "w-[45px] text-muted-foreground text-xs";
  const fieldIds = {
    hMode: `${id}-img-pos-h-mode`,
    hAlign: `${id}-img-pos-h-align`,
    hOffset: `${id}-img-pos-h-offset`,
    hRelativeTo: `${id}-img-pos-h-rel`,
    vMode: `${id}-img-pos-v-mode`,
    vAlign: `${id}-img-pos-v-align`,
    vOffset: `${id}-img-pos-v-offset`,
    vRelativeTo: `${id}-img-pos-v-rel`,
    distTop: `${id}-img-pos-dist-top`,
    distBottom: `${id}-img-pos-dist-bottom`,
    distLeft: `${id}-img-pos-dist-left`,
    distRight: `${id}-img-pos-dist-right`,
  };

  return (
    <Dialog open={isOpen} onOpenChange={handleOpenChange}>
      <DialogPortal>
        <DialogBackdrop className="fixed inset-0 z-[10000] bg-black/50" />
        <DialogPopup className="bg-popover fixed start-1/2 top-1/2 z-[10001] w-full max-w-[480px] min-w-[400px] -translate-x-1/2 -translate-y-1/2 rounded-lg border shadow-xl">
          <DialogTitle className="border-b px-5 py-3 text-base font-semibold">
            {t("dialogs.imagePosition.title")}
          </DialogTitle>

          <div className="flex flex-col gap-4 px-5 py-4">
            {/* Horizontal positioning */}
            <div className="flex flex-col gap-2">
              <div className={sectionLabelCls}>
                {t("dialogs.imagePosition.horizontal")}
              </div>
              <div className="flex items-center gap-2">
                <label className={labelCls} htmlFor={fieldIds.hMode}>
                  {t("dialogs.imagePosition.position")}
                </label>
                <select
                  className={inputCls}
                  id={fieldIds.hMode}
                  value={hMode}
                  onChange={(e) =>
                    setHMode(e.target.value as "align" | "offset")
                  }
                >
                  <option value="align">
                    {t("dialogs.imagePosition.alignment")}
                  </option>
                  <option value="offset">
                    {t("dialogs.imagePosition.offset")}
                  </option>
                </select>
              </div>
              {hMode === "align" ? (
                <div className="flex items-center gap-2">
                  <label className={labelCls} htmlFor={fieldIds.hAlign}>
                    {t("dialogs.imagePosition.align")}
                  </label>
                  <select
                    className={inputCls}
                    id={fieldIds.hAlign}
                    value={hAlign}
                    onChange={(e) => setHAlign(e.target.value)}
                  >
                    <option value="left">
                      {t("dialogs.imagePosition.alignOptions.left")}
                    </option>
                    <option value="center">
                      {t("dialogs.imagePosition.alignOptions.center")}
                    </option>
                    <option value="right">
                      {t("dialogs.imagePosition.alignOptions.right")}
                    </option>
                  </select>
                </div>
              ) : (
                <div className="flex items-center gap-2">
                  <label className={labelCls} htmlFor={fieldIds.hOffset}>
                    {t("dialogs.imagePosition.offsetPx")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.hOffset}
                    type="number"
                    value={hOffset}
                    onChange={(e) => setHOffset(Number(e.target.value) || 0)}
                  />
                </div>
              )}
              <div className="flex items-center gap-2">
                <label className={labelCls} htmlFor={fieldIds.hRelativeTo}>
                  {t("dialogs.imagePosition.relativeTo")}
                </label>
                <select
                  className={inputCls}
                  id={fieldIds.hRelativeTo}
                  value={hRelativeTo}
                  onChange={(e) => setHRelativeTo(e.target.value)}
                >
                  <option value="page">
                    {t("dialogs.imagePosition.relativeOptions.page")}
                  </option>
                  <option value="column">
                    {t("dialogs.imagePosition.relativeOptions.column")}
                  </option>
                  <option value="margin">
                    {t("dialogs.imagePosition.relativeOptions.margin")}
                  </option>
                  <option value="character">
                    {t("dialogs.imagePosition.relativeOptions.character")}
                  </option>
                </select>
              </div>
            </div>

            {/* Vertical positioning */}
            <div className="flex flex-col gap-2">
              <div className={sectionLabelCls}>
                {t("dialogs.imagePosition.vertical")}
              </div>
              <div className="flex items-center gap-2">
                <label className={labelCls} htmlFor={fieldIds.vMode}>
                  {t("dialogs.imagePosition.position")}
                </label>
                <select
                  className={inputCls}
                  id={fieldIds.vMode}
                  value={vMode}
                  onChange={(e) =>
                    setVMode(e.target.value as "align" | "offset")
                  }
                >
                  <option value="align">
                    {t("dialogs.imagePosition.alignment")}
                  </option>
                  <option value="offset">
                    {t("dialogs.imagePosition.offset")}
                  </option>
                </select>
              </div>
              {vMode === "align" ? (
                <div className="flex items-center gap-2">
                  <label className={labelCls} htmlFor={fieldIds.vAlign}>
                    {t("dialogs.imagePosition.align")}
                  </label>
                  <select
                    className={inputCls}
                    id={fieldIds.vAlign}
                    value={vAlign}
                    onChange={(e) => setVAlign(e.target.value)}
                  >
                    <option value="top">
                      {t("dialogs.imagePosition.alignOptions.top")}
                    </option>
                    <option value="center">
                      {t("dialogs.imagePosition.alignOptions.center")}
                    </option>
                    <option value="bottom">
                      {t("dialogs.imagePosition.alignOptions.bottom")}
                    </option>
                  </select>
                </div>
              ) : (
                <div className="flex items-center gap-2">
                  <label className={labelCls} htmlFor={fieldIds.vOffset}>
                    {t("dialogs.imagePosition.offsetPx")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.vOffset}
                    type="number"
                    value={vOffset}
                    onChange={(e) => setVOffset(Number(e.target.value) || 0)}
                  />
                </div>
              )}
              <div className="flex items-center gap-2">
                <label className={labelCls} htmlFor={fieldIds.vRelativeTo}>
                  {t("dialogs.imagePosition.relativeTo")}
                </label>
                <select
                  className={inputCls}
                  id={fieldIds.vRelativeTo}
                  value={vRelativeTo}
                  onChange={(e) => setVRelativeTo(e.target.value)}
                >
                  <option value="page">
                    {t("dialogs.imagePosition.relativeOptions.page")}
                  </option>
                  <option value="margin">
                    {t("dialogs.imagePosition.relativeOptions.margin")}
                  </option>
                  <option value="paragraph">
                    {t("dialogs.imagePosition.relativeOptions.paragraph")}
                  </option>
                  <option value="line">
                    {t("dialogs.imagePosition.relativeOptions.line")}
                  </option>
                </select>
              </div>
            </div>

            {/* Distance from text */}
            <div className="flex flex-col gap-2">
              <div className={sectionLabelCls}>
                {t("dialogs.imagePosition.distanceFromText")}
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div className="flex items-center gap-2">
                  <label className={distLabelCls} htmlFor={fieldIds.distTop}>
                    {t("dialogs.imagePosition.alignOptions.top")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.distTop}
                    min={0}
                    type="number"
                    value={distTop}
                    onChange={(e) => setDistTop(Number(e.target.value) || 0)}
                  />
                </div>
                <div className="flex items-center gap-2">
                  <label className={distLabelCls} htmlFor={fieldIds.distBottom}>
                    {t("dialogs.imagePosition.alignOptions.bottom")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.distBottom}
                    min={0}
                    type="number"
                    value={distBottom}
                    onChange={(e) => setDistBottom(Number(e.target.value) || 0)}
                  />
                </div>
                <div className="flex items-center gap-2">
                  <label className={distLabelCls} htmlFor={fieldIds.distLeft}>
                    {t("dialogs.imagePosition.alignOptions.left")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.distLeft}
                    min={0}
                    type="number"
                    value={distLeft}
                    onChange={(e) => setDistLeft(Number(e.target.value) || 0)}
                  />
                </div>
                <div className="flex items-center gap-2">
                  <label className={distLabelCls} htmlFor={fieldIds.distRight}>
                    {t("dialogs.imagePosition.alignOptions.right")}
                  </label>
                  <input
                    className={inputCls}
                    id={fieldIds.distRight}
                    min={0}
                    type="number"
                    value={distRight}
                    onChange={(e) => setDistRight(Number(e.target.value) || 0)}
                  />
                </div>
              </div>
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
