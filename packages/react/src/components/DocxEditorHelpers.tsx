/**
 * DocxEditor helper components — loading, placeholder, error states.
 */

import type { JSX } from "react/jsx-runtime";
import { useTranslations } from "use-intl";

import { AlertCircleIcon, FileIcon } from "./editorIcons";

export function EditorLoadingIndicator({
  label,
}: {
  label?: string;
}): JSX.Element {
  return (
    <div className="flex h-full flex-col items-center justify-center gap-5 text-[var(--doc-text-muted)]">
      <div className="h-9 w-9 animate-spin rounded-full border-[3px] border-[var(--doc-border)] border-t-[var(--doc-primary)]" />
      {label && <span className="text-sm">{label}</span>}
    </div>
  );
}

export function DefaultLoadingIndicator(): JSX.Element {
  const t = useTranslations("folio");
  return <EditorLoadingIndicator label={t("loadingDocument")} />;
}

export function DefaultPlaceholder(): JSX.Element {
  const t = useTranslations("folio");

  return (
    <div className="flex h-full flex-col items-center justify-center text-[var(--doc-text-subtle)]">
      <FileIcon size={48} strokeWidth={1.5} />
      <span className="mt-4 text-sm">{t("noDocumentLoaded")}</span>
    </div>
  );
}

export function ParseError({ message }: { message: string }): JSX.Element {
  const t = useTranslations("folio");

  return (
    <div className="flex h-full flex-col items-center justify-center p-5 text-center">
      <AlertCircleIcon
        size={48}
        strokeWidth={1.5}
        className="text-[var(--doc-error)]"
      />
      <h3 className="mt-4 text-base font-semibold text-[var(--doc-error)]">
        {t("loadDocumentFailedTitle")}
      </h3>
      <p className="mt-2 max-w-[400px] text-sm text-[var(--doc-text-muted)]">
        {message}
      </p>
    </div>
  );
}
