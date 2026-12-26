import {
  type JSX,
  Suspense,
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";

import { Result } from "better-result";
import { useTranslations } from "use-intl";

import type { FolioUIComponents } from "../ui/folio-ui";
import { FolioButton } from "../ui/folio-ui-context";
import { loadPrimitivesFor } from "../ui/lazy-defaults";
import type {
  DocxEditorToolbar,
  DocxEditorToolbarProps,
} from "./DocxEditorToolbar";

type Toolbar = typeof DocxEditorToolbar;

let loadedToolbar: Toolbar | undefined;

/** Load the toolbar with the primitives it draws, so it shows whole. */
const loadToolbar = async (
  components: Partial<FolioUIComponents> | undefined,
): Promise<Toolbar> => {
  const [module] = await Promise.all([
    import("./DocxEditorToolbar"),
    loadPrimitivesFor(components),
  ]);
  loadedToolbar = module.DocxEditorToolbar;
  return loadedToolbar;
};

type ToolbarLoad =
  | { status: "loading" | "failed" | "retrying" }
  | { status: "ready"; Toolbar: Toolbar };

/** The bar's height and frame, taken from the first paint on. */
const FRAME_CLASS =
  "h-11 w-full rounded-xl border border-[var(--doc-border)] bg-[var(--doc-page)]";

const placeholder = <div aria-hidden="true" className={FRAME_CLASS} />;

type DeferredToolbarProps = DocxEditorToolbarProps & {
  components: Partial<FolioUIComponents> | undefined;
};

/**
 * The editor's toolbar, loaded once the editor shows one. A load that failed
 * says so in the toolbar's place and can be tried again; the document stays
 * usable, so it is no error of the editor's.
 */
export const DeferredToolbar = ({
  components,
  ...props
}: DeferredToolbarProps): JSX.Element => {
  const t = useTranslations("folio");
  const [load, setLoad] = useState<ToolbarLoad>(() =>
    loadedToolbar === undefined
      ? { status: "loading" }
      : { status: "ready", Toolbar: loadedToolbar },
  );
  const failureRef = useRef<HTMLDivElement>(null);
  const isLoading = load.status === "loading" || load.status === "retrying";
  const { onRefocusEditor } = props;
  useEffect(() => {
    if (!isLoading) return undefined;
    let isCurrent = true;
    const show = async () => {
      const loaded = await Result.tryPromise(() => loadToolbar(components));
      if (!isCurrent) return;
      if (loaded.isErr()) {
        setLoad({ status: "failed" });
        return;
      }
      // The pressed button goes; the person goes on in the text.
      if (failureRef.current?.contains(document.activeElement))
        onRefocusEditor?.();
      setLoad({ status: "ready", Toolbar: loaded.value });
    };
    void show();
    return () => {
      isCurrent = false;
    };
  }, [components, isLoading, onRefocusEditor]);
  const retry = useCallback(() => setLoad({ status: "retrying" }), []);

  switch (load.status) {
    case "loading":
      return placeholder;
    case "failed":
    case "retrying":
      return (
        <div
          className={`${FRAME_CLASS} flex items-center gap-2 px-3 text-sm text-[var(--doc-text)]`}
          ref={failureRef}
        >
          <span className="min-w-0 truncate" role="alert">
            {load.status === "failed" ? t("toolbarLoadFailed") : null}
          </span>
          <FolioButton onClick={retry} size="sm" type="button">
            {t("tryAgain")}
          </FolioButton>
        </div>
      );
    case "ready":
      return (
        <Suspense fallback={placeholder}>
          <load.Toolbar {...props} />
        </Suspense>
      );
    default:
      load satisfies never;
      return placeholder;
  }
};
