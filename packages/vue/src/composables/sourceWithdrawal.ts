import { panic } from "better-result";

import type { FolioEditor } from "@stll/folio-core/controller/folioEditor";
import type { Document } from "@stll/folio-core/types/document";
import type { DocxInput } from "@stll/folio-core/utils/docxInput";

type WithdrawSource = (source: DocxInput | Document) => void;

const withdrawals = new WeakMap<FolioEditor, WithdrawSource>();

/** Called once by `useDocxEditor`, for the editor it creates. */
export const registerSourceWithdrawal = (
  editor: FolioEditor,
  withdraw: WithdrawSource,
): void => {
  withdrawals.set(editor, withdraw);
};

/**
 * Cancel the load of a source its host has withdrawn. A load of another
 * source, asked for since, goes on.
 */
export const withdrawEditorSource = (
  editor: FolioEditor,
  source: DocxInput | Document,
): void => {
  const withdraw =
    withdrawals.get(editor) ?? panic("Expected an editor of useDocxEditor");
  withdraw(source);
};
