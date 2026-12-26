import { panic } from "better-result";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";

/** The English text of `folio.<key>`, as the catalog has it. */
export const catalogText = (key: string): string => {
  let node: unknown = getFolioMessages("en").folio;
  for (const segment of key.split(".")) {
    node =
      typeof node === "object" && node !== null
        ? Reflect.get(node, segment)
        : undefined;
  }
  return typeof node === "string" && node !== ""
    ? node
    : panic(`Missing English catalog text for folio.${key}`);
};
