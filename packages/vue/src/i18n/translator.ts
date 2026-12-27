import type { FolioMessages } from "@stll/folio-core/i18n/messages";

/**
 * Call signature folio's SFCs use: a namespaced `folio.*` key path plus
 * optional placeholder values, returning the localized string.
 */
export type TranslateFn = (
  key: string,
  values?: Record<string, unknown>,
) => string;

const PLACEHOLDER = /\{(?<name>\w+)\}/gu;

const messageAt = (messages: FolioMessages, key: string) => {
  let node: unknown = messages.folio;
  for (const part of key.split(".")) {
    if (typeof node !== "object" || node === null || !Object.hasOwn(node, part))
      return undefined;
    node = Reflect.get(node, part);
  }
  return typeof node === "string" ? node : undefined;
};

/**
 * Translate `folio.*` keys. Catalog messages are plain text with `{name}`
 * placeholders; `translator.test.ts` holds every catalog to that syntax.
 * A key or value that is missing gives the key's full path.
 */
export const createTranslator =
  (messages: FolioMessages): TranslateFn =>
  (key, values = {}) => {
    const path = `folio.${key}`;
    const message = messageAt(messages, key);
    if (message === undefined) {
      console.error(`Missing message: ${path}`);
      return path;
    }
    let missing: string | undefined;
    const text = message.replaceAll(PLACEHOLDER, (_match, name: string) => {
      const value = Object.hasOwn(values, name) ? values[name] : undefined;
      if (value === undefined) missing = name;
      return String(value);
    });
    if (missing === undefined) return text;
    console.error(`Missing value "${missing}" for message: ${path}`);
    return path;
  };
