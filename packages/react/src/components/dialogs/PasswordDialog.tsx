import { useId, useState } from "react";

import { useTranslations } from "use-intl";

import type { DocxEncryptionError } from "@stll/folio-core/docx/encryption/errors";
import type { DocumentLoaderManager } from "@stll/folio-core/managers/DocumentLoaderManager";

import {
  DIALOG_INPUT_CLASS,
  DIALOG_LABEL_CLASS,
  DIALOG_PRIMARY_BUTTON_CLASS,
  DIALOG_SECONDARY_BUTTON_CLASS,
} from "./dialogChrome";

type Props = {
  error: DocxEncryptionError;
  manager: DocumentLoaderManager;
  prior: boolean;
};
export default function PasswordDialog({ error, manager, prior }: Props) {
  const t = useTranslations("folio");
  const errorId = useId();
  const [action, setAction] = useState<{
    status: "submitted" | "dismissed";
    error: DocxEncryptionError;
    source: typeof manager.passwords.waiting;
  }>();
  const current = action?.error === error ? action : undefined;
  const busy = current?.status === "submitted";
  const source = current ? current.source : manager.passwords.waiting;
  const retry = () => {
    if (source) void manager.loadBuffer(source);
  };
  const close = () => {
    manager.passwords.cancel();
    setAction({ status: "dismissed", error, source });
  };
  if (current?.status === "dismissed")
    return prior ? null : (
      <div role="status" className="folio-root">
        {t("passwordDialog.cancelled")}{" "}
        {source && (
          <button type="button" onClick={retry}>
            {t("tryAgain")}
          </button>
        )}
      </div>
    );
  const submit: React.SubmitEventHandler<HTMLFormElement> = (event) => {
    event.preventDefault();
    const input = event.currentTarget.querySelector("input");
    if (!input || busy || !source) return;
    void manager.loadBuffer(source, { password: input.value });
    input.value = "";
    setAction({ status: "submitted", error, source });
  };
  const showError = !busy && error.code !== "DOCX_PASSWORD_REQUIRED";
  return (
    <div className="folio-root">
      <dialog
        className="bg-popover text-popover-foreground border-border m-auto w-[calc(100vw-2rem)] max-w-[420px] rounded-lg border p-5 shadow-xl backdrop:bg-black/50"
        aria-label={t("passwordDialog.title")}
        ref={show}
        onCancel={close}
      >
        <div className="flex flex-col gap-3">
          <h2 className="m-0 text-base font-semibold">
            {t("passwordDialog.title")}
          </h2>
          <form className="flex flex-col gap-3" onSubmit={submit}>
            {source ? (
              <>
                <p className={`${DIALOG_LABEL_CLASS} m-0`}>
                  {t("passwordDialog.DOCX_PASSWORD_REQUIRED")}
                </p>
                {!busy && (
                  <label className="flex flex-col gap-1.5">
                    <span className={DIALOG_LABEL_CLASS}>
                      {t("passwordDialog.password")}
                    </span>
                    <input
                      type="password"
                      ref={(input) => input?.focus()}
                      autoComplete="off"
                      aria-invalid={showError || undefined}
                      aria-describedby={showError ? errorId : undefined}
                      className={DIALOG_INPUT_CLASS}
                    />
                  </label>
                )}
                {busy && (
                  <p role="status" className={`${DIALOG_LABEL_CLASS} m-0`}>
                    {t("loadingDocument")}
                  </p>
                )}
                {showError && (
                  <p
                    id={errorId}
                    role="alert"
                    className="text-destructive m-0 text-xs"
                  >
                    {t(`passwordDialog.${error.code}`)}
                  </p>
                )}
              </>
            ) : (
              <p role="status" className="text-destructive m-0 text-xs">
                {t(`passwordDialog.${error.code}`)}
              </p>
            )}
            <div className="flex justify-end gap-2 pt-1">
              <button
                type="button"
                className={DIALOG_SECONDARY_BUTTON_CLASS}
                onClick={close}
              >
                {t(source ? "common.cancel" : "common.closeDialog")}
              </button>
              {source && !busy && (
                <button className={DIALOG_PRIMARY_BUTTON_CLASS}>
                  {t("toolbar.open")}
                </button>
              )}
            </div>
          </form>
        </div>
      </dialog>
    </div>
  );
}
function show(node: HTMLDialogElement | null) {
  const previous =
    document.activeElement instanceof HTMLElement
      ? document.activeElement
      : null;
  if (node && !node.open) node.showModal();
  return () => {
    node?.close();
    if (previous?.isConnected) previous.focus();
  };
}
