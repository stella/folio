/**
 * Vue i18n binding for folio.
 *
 * folio's UI translation catalog is framework-neutral and lives in
 * `@stll/folio-core/i18n/messages` (the same single source of truth the React
 * adapter consumes). This module binds it to Vue with `provide`/`inject`, so
 * folio's SFCs read the `folio.*` namespace via `useTranslation()` exactly as
 * the React components read it via `useTranslations("folio")`.
 *
 * @packageDocumentation
 * @public
 */
import {
  type App,
  inject,
  type InjectionKey,
  type MaybeRefOrGetter,
  onServerPrefetch,
  provide,
  shallowRef,
  toValue,
  watch,
} from "vue";

import {
  getLoadedFolioMessages,
  loadFolioMessages,
} from "@stll/folio-core/i18n/loadMessages";
import { messages as english } from "@stll/folio-core/i18n/messages/en";

import { createTranslator, type TranslateFn } from "./translator";

/** BCP-47 tag folio falls back to when a host supplies no locale. */
export const defaultLocale = "en";

export type { TranslateFn } from "./translator";

const LOCALE_KEY: InjectionKey<MaybeRefOrGetter<string>> =
  Symbol("folioLocale");

const fallbackTranslator = shallowRef(createTranslator(english));

/**
 * Provide folio's translator to descendant components. `locale` may be a ref,
 * getter, or plain string. An unloaded catalog replaces the current messages
 * once it arrives. Call inside a parent component `setup()`. Before hydrating
 * a non-English editor, preload the catalog with
 * `await loadFolioMessages(locale)` from `@stll/folio-core/i18n/messages`.
 */
export const provideLocale = (
  locale: MaybeRefOrGetter<string> = defaultLocale,
): void => {
  provide(LOCALE_KEY, locale);
};

type LocaleStatus = { type: "loading" } | { type: "ready" };

const englishTranslation = {
  translator: fallbackTranslator,
  status: shallowRef<LocaleStatus>({ type: "ready" }),
};

const useLocaleTranslator = (
  locale: MaybeRefOrGetter<string>,
  onError?: (error: Error) => void,
) => {
  if (locale === defaultLocale) return englishTranslation;

  const translator = shallowRef(fallbackTranslator.value);
  const status = shallowRef<LocaleStatus>({ type: "loading" });
  let pending: Promise<void> | undefined;
  watch(
    () => toValue(locale),
    (tag, _previous, onCleanup) => {
      const messages = getLoadedFolioMessages(tag);
      if (messages) {
        translator.value = createTranslator(messages);
        status.value = { type: "ready" };
        pending = undefined;
        return;
      }

      status.value = { type: "loading" };
      let active = true;
      onCleanup(() => {
        active = false;
      });
      pending = loadFolioMessages(tag).then(
        (loaded) => {
          if (active) {
            translator.value = createTranslator(loaded);
            status.value = { type: "ready" };
          }
          return undefined;
        },
        (cause: unknown) => {
          if (!active) return undefined;
          const error =
            cause instanceof Error ? cause : new Error(String(cause));
          translator.value = createTranslator(english);
          status.value = { type: "ready" };
          if (!onError) throw error;
          onError(error);
          return undefined;
        },
      );
      return pending;
    },
    // Vue disposes non-sync watchers during SSR setup.
    { immediate: true, flush: "sync" },
  );
  onServerPrefetch(() => pending);
  return { translator, status };
};

const EDITOR_TRANSLATION_KEY: InjectionKey<{
  locale: MaybeRefOrGetter<string>;
  translation: ReturnType<typeof useLocaleTranslator>;
}> = Symbol("folioEditorTranslation");

const translateWith =
  (
    translator: ReturnType<typeof useLocaleTranslator>["translator"],
  ): TranslateFn =>
  (key, values) =>
    translator.value(key, values);

export const useEditorTranslation = (onError: (error: Error) => void) => {
  const locale = inject(LOCALE_KEY, defaultLocale);
  const translation = useLocaleTranslator(locale, onError);
  provide(EDITOR_TRANSLATION_KEY, { locale, translation });
  return {
    t: translateWith(translation.translator),
    status: translation.status,
  };
};

/**
 * Access folio's translator. Returns `{ t }` where `t("key")` looks up the
 * `folio` namespace of the active locale's catalog.
 */
export const useTranslation = (): { t: TranslateFn } => {
  const locale = inject(LOCALE_KEY, defaultLocale);
  const inherited = inject(EDITOR_TRANSLATION_KEY, null);
  const { translator } =
    inherited?.locale === locale
      ? inherited.translation
      : useLocaleTranslator(locale);
  return { t: translateWith(translator) };
};

/**
 * Vue plugin form: `app.use(i18nPlugin, "de")` provides the translator at the
 * app root so every folio component resolves translations without a wrapping
 * provider component.
 */
export const i18nPlugin = {
  install(app: App, locale: MaybeRefOrGetter<string> = defaultLocale): void {
    app.provide(LOCALE_KEY, locale);
  },
};
