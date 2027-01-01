import { useState } from "react";

import { useTranslations } from "use-intl";

import type { DocxEncryptionError } from "@stll/folio-core/docx/encryption/errors";
import type { DocumentLoaderManager } from "@stll/folio-core/managers/DocumentLoaderManager";

type Props = {
  error: DocxEncryptionError;
  manager: DocumentLoaderManager;
  prior: boolean;
};
export default function PasswordDialog({ error, manager, prior }: Props) {
  const t = useTranslations("folio");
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
      <div role="status">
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
  return (
    <dialog
      className="folio-root bg-popover text-popover-foreground m-auto max-w-sm rounded-lg border p-5 shadow-lg"
      aria-label={t("passwordDialog.title")}
      ref={show}
      onCancel={close}
    >
      <h2 className="font-semibold">{t("passwordDialog.title")}</h2>
      <p role="status" className="my-3">
        {busy ? t("loadingDocument") : t(`passwordDialog.${error.code}`)}
      </p>
      <form className="grid gap-3" onSubmit={submit}>
        {source && !busy && (
          <label>
            {t("passwordDialog.password")}
            <input
              type="password"
              ref={(input) => input?.focus()}
              autoComplete="off"
              className="w-full rounded border p-2"
            />
          </label>
        )}
        <div className="flex justify-end gap-3">
          <button type="button" onClick={close}>
            {t(source ? "common.cancel" : "common.closeDialog")}
          </button>
          {source && !busy && (
            <button className="bg-primary text-primary-foreground rounded px-4 py-2">
              {t("toolbar.open")}
            </button>
          )}
        </div>
      </form>
    </dialog>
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
