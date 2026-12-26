import { type JSX, useId, useState } from "react";

import { useTranslations } from "use-intl";

import { normalizeUserUrl } from "@stll/folio-core/utils/urlSecurity";

import { useFolioUI } from "../../ui/folio-ui";
import {
  DIALOG_BACKDROP_CLASS,
  DIALOG_BODY_CLASS,
  DIALOG_FOOTER_CLASS,
  DIALOG_INPUT_CLASS,
  DIALOG_LABEL_CLASS,
  DIALOG_POPUP_CLASS,
  DIALOG_PRIMARY_BUTTON_CLASS,
  DIALOG_SECONDARY_BUTTON_CLASS,
  DIALOG_TITLE_CLASS,
  useCloseOnDialogOpenChange,
} from "./dialogChrome";

export type HyperlinkBookmarkOption = {
  name: string;
  label?: string;
};

export type HyperlinkDialogData = {
  href: string;
  displayText: string;
  tooltip?: string;
};

/** Why the document did not take the link; the dialog shows it and stays. */
export type HyperlinkDialogRefusal = { refused: string };

export type HyperlinkDialogProps = {
  isOpen: boolean;
  onClose: () => void;
  /** Any answer but a refusal closes the dialog, also a promise. */
  onSubmit:
    | ((data: HyperlinkDialogData) => HyperlinkDialogRefusal | undefined)
    | ((data: HyperlinkDialogData) => void);
  onRemove?:
    (() => HyperlinkDialogRefusal | undefined) | (() => void) | undefined;
  currentData?: Partial<HyperlinkDialogData>;
  selectedText?: string;
  bookmarks?: readonly HyperlinkBookmarkOption[];
};

type HyperlinkTargetType = "url" | "bookmark";

export function HyperlinkDialog(
  props: HyperlinkDialogProps,
): JSX.Element | null {
  if (!props.isOpen) {
    return null;
  }
  return (
    <HyperlinkDialogForm
      key={JSON.stringify([props.currentData, props.selectedText])}
      {...props}
    />
  );
}

function HyperlinkDialogForm({
  isOpen,
  onClose,
  onSubmit,
  onRemove,
  currentData,
  selectedText,
  bookmarks = [],
}: HyperlinkDialogProps) {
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
  const [targetType, setTargetType] = useState<HyperlinkTargetType>(
    currentData?.href?.startsWith("#") ? "bookmark" : "url",
  );
  const [url, setUrl] = useState(
    currentData?.href?.startsWith("#") ? "" : (currentData?.href ?? ""),
  );
  const [bookmark, setBookmark] = useState(
    currentData?.href?.startsWith("#") ? currentData.href.slice(1) : "",
  );
  const [displayText, setDisplayText] = useState(
    currentData?.displayText ?? selectedText ?? "",
  );
  const [tooltip, setTooltip] = useState(currentData?.tooltip ?? "");
  const [touched, setTouched] = useState(false);
  const [refusal, setRefusal] = useState("");

  // An address the document already holds stays as it is, whatever its form.
  const isOwnAddress = url.length > 0 && url === currentData?.href;
  const urlProblem =
    targetType === "url" && !isOwnAddress ? getUrlProblem(url) : null;
  const urlError =
    urlProblem === null ? "" : t(`dialogs.hyperlink.${urlProblem}`);
  const canSubmit =
    targetType === "bookmark"
      ? bookmark.trim().length > 0
      : url.trim().length > 0 && urlError.length === 0;
  const isEditing = Boolean(currentData?.href);
  // A link around a picture has no text to change.
  const isTextless = isEditing && currentData?.displayText === "";
  const fieldIds = {
    targetType: `${id}-hyperlink-target-type`,
    url: `${id}-hyperlink-url`,
    bookmark: `${id}-hyperlink-bookmark`,
    displayText: `${id}-hyperlink-display-text`,
    tooltip: `${id}-hyperlink-tooltip`,
  };

  const handleSubmit = () => {
    setTouched(true);
    if (!canSubmit) {
      return;
    }
    const addressHref = isOwnAddress ? url : normalizeUserUrl(url);
    const href =
      targetType === "bookmark" ? `#${bookmark.trim()}` : addressHref;
    closeUnlessRefused(
      onSubmit({
        href,
        displayText: isTextless ? "" : displayText.trim() || href,
        ...(tooltip.trim() ? { tooltip: tooltip.trim() } : {}),
      }),
    );
  };

  const closeUnlessRefused = (answer: unknown) => {
    if (isRefusal(answer)) {
      setRefusal(answer.refused);
      return;
    }
    onClose();
  };

  const handleRemove = () => closeUnlessRefused(onRemove?.());

  return (
    <Dialog open={isOpen} onOpenChange={handleOpenChange}>
      <DialogPortal>
        <DialogBackdrop className={DIALOG_BACKDROP_CLASS} />
        <DialogPopup className={DIALOG_POPUP_CLASS}>
          <DialogTitle className={DIALOG_TITLE_CLASS}>
            {isEditing
              ? t("dialogs.hyperlink.titleEdit")
              : t("dialogs.hyperlink.titleInsert")}
          </DialogTitle>

          <div className={DIALOG_BODY_CLASS}>
            {(bookmarks.length > 0 || targetType === "bookmark") && (
              <label
                className="flex flex-col gap-1"
                htmlFor={fieldIds.targetType}
              >
                <span className={DIALOG_LABEL_CLASS}>
                  {t("dialogs.hyperlink.linkTo")}
                </span>
                <select
                  className={DIALOG_INPUT_CLASS}
                  id={fieldIds.targetType}
                  onChange={(e) => setTargetType(toTargetType(e.target.value))}
                  value={targetType}
                >
                  <option value="url">
                    {t("dialogs.hyperlink.tabWebAddress")}
                  </option>
                  <option value="bookmark">
                    {t("dialogs.hyperlink.tabBookmark")}
                  </option>
                </select>
              </label>
            )}

            {targetType === "url" && (
              <label className="flex flex-col gap-1" htmlFor={fieldIds.url}>
                <span className={DIALOG_LABEL_CLASS}>
                  {t("dialogs.hyperlink.addressLabel")}
                </span>
                <input
                  aria-invalid={touched && urlError.length > 0}
                  className={DIALOG_INPUT_CLASS}
                  id={fieldIds.url}
                  onBlur={() => setTouched(true)}
                  onChange={(e) => setUrl(e.target.value)}
                  placeholder="https://example.com"
                  value={url}
                />
                {touched && urlError.length > 0 && (
                  <span className="text-destructive text-xs">{urlError}</span>
                )}
              </label>
            )}

            {targetType === "bookmark" && (
              <label
                className="flex flex-col gap-1"
                htmlFor={fieldIds.bookmark}
              >
                <span className={DIALOG_LABEL_CLASS}>
                  {t("dialogs.hyperlink.bookmarkLabel")}
                </span>
                <select
                  className={DIALOG_INPUT_CLASS}
                  id={fieldIds.bookmark}
                  onChange={(e) => setBookmark(e.target.value)}
                  value={bookmark}
                >
                  <option value="">
                    {t("dialogs.hyperlink.bookmarkPlaceholder")}
                  </option>
                  {bookmarks.map((option) => (
                    <option key={option.name} value={option.name}>
                      {option.label ?? option.name}
                    </option>
                  ))}
                </select>
              </label>
            )}

            {!isTextless && (
              <label
                className="flex flex-col gap-1"
                htmlFor={fieldIds.displayText}
              >
                <span className={DIALOG_LABEL_CLASS}>
                  {t("dialogs.hyperlink.displayTextPlaceholder")}
                </span>
                <input
                  className={DIALOG_INPUT_CLASS}
                  id={fieldIds.displayText}
                  onChange={(e) => setDisplayText(e.target.value)}
                  value={displayText}
                />
              </label>
            )}

            <label className="flex flex-col gap-1" htmlFor={fieldIds.tooltip}>
              <span className={DIALOG_LABEL_CLASS}>
                {t("dialogs.hyperlink.screenTipLabel")}
              </span>
              <input
                className={DIALOG_INPUT_CLASS}
                id={fieldIds.tooltip}
                onChange={(e) => setTooltip(e.target.value)}
                value={tooltip}
              />
            </label>
            {refusal.length > 0 && (
              <p className="text-destructive text-xs" role="alert">
                {refusal}
              </p>
            )}
          </div>

          <div className={DIALOG_FOOTER_CLASS}>
            {isEditing && onRemove && (
              <button
                className="text-destructive me-auto rounded px-4 py-1.5 text-[13px]"
                onClick={handleRemove}
                type="button"
              >
                {t("common.remove")}
              </button>
            )}
            <DialogClose className={DIALOG_SECONDARY_BUTTON_CLASS}>
              {t("common.cancel")}
            </DialogClose>
            <button
              className={DIALOG_PRIMARY_BUTTON_CLASS}
              disabled={!canSubmit}
              onClick={handleSubmit}
              type="button"
            >
              {isEditing ? t("common.update") : t("common.insert")}
            </button>
          </div>
        </DialogPopup>
      </DialogPortal>
    </Dialog>
  );
}

const isRefusal = (answer: unknown): answer is HyperlinkDialogRefusal =>
  typeof answer === "object" &&
  answer !== null &&
  "refused" in answer &&
  typeof answer.refused === "string";

function toTargetType(value: string): HyperlinkTargetType {
  return value === "bookmark" ? "bookmark" : "url";
}

type UrlProblem = "urlRequired" | "invalidUrl";

function getUrlProblem(value: string): UrlProblem | null {
  const trimmed = value.trim();
  if (!trimmed) {
    return "urlRequired";
  }
  return normalizeUserUrl(value) === "" ? "invalidUrl" : null;
}
