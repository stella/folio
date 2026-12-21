import { afterAll, expect, test } from "bun:test";

import { type DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import { CANONICAL_CONDITION } from "@stll/folio-core/types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";

import { acquireHarnessDom } from "../../../../../test/harnessDom";
import { registerVueSfcLoader } from "../../../test/vueSfcLoader";

const releaseDom = acquireHarnessDom();
afterAll(releaseDom);

// Compile the real SFCs, so the editor's dialog cluster loads its dialogs the
// way a bundled build does.
registerVueSfcLoader();

const { createApp, defineComponent, h, nextTick, reactive } =
  await import("vue");
const { default: DocxEditorDialogs } = await import("./DocxEditorDialogs.vue");
const { recentSymbols } = await import("../dialogs/recentSymbols");

const settle = async (until: () => boolean) => {
  for (let attempt = 0; attempt < 50 && !until(); attempt++) {
    await new Promise((resolve) => setTimeout(resolve, 0));
    await nextTick();
  }
};

const symbolSearch = () =>
  document.body.querySelector<HTMLInputElement>(
    ".symbol-dialog input.symbol-search",
  );

const recentCells = () =>
  Array.from(
    document.body.querySelectorAll(".symbol-recent .symbol-cell"),
    (recent) => recent.textContent?.trim(),
  );

const mountSymbolDialog = (
  state: { showInsertSymbol: boolean },
  onInsertSymbol: (symbol: string) => DocumentEditOutcome,
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const app = createApp(
    defineComponent({
      setup() {
        return () =>
          h(DocxEditorDialogs, {
            search: {} as never,
            view: null,
            bookmarks: [],
            selectedImagePmPos: null,
            sectionProperties: null,
            showFindReplace: false,
            showHyperlink: false,
            showInsertSymbol: state.showInsertSymbol,
            showImageProperties: false,
            showPageSetup: false,
            showTableProperties: false,
            showWatermark: false,
            showNumberingValue: false,
            currentWatermark: undefined,
            tableProperties: {} as never,
            "onUpdate:showInsertSymbol": (value: boolean) => {
              state.showInsertSymbol = value;
            },
            onInsertSymbol,
          });
      },
    }),
  );
  app.mount(container);
  return () => {
    app.unmount();
    container.remove();
  };
};

test("an editor dialog loads on first open, sets itself up, and unmounts on close", async () => {
  const state = reactive({ showInsertSymbol: false });
  const inserted: string[] = [];
  const unmount = mountSymbolDialog(state, (symbol) => {
    inserted.push(symbol);
    return { type: "applied" };
  });
  try {
    await settle(() => false);
    expect(symbolSearch()).toBeNull();

    state.showInsertSymbol = true;
    await settle(() => document.activeElement === symbolSearch());
    expect(symbolSearch()).not.toBeNull();
    expect(document.activeElement).toBe(symbolSearch());
    expect(recentCells()).toEqual([]);

    const cell = document.body.querySelector<HTMLButtonElement>(
      ".symbol-grid .symbol-cell",
    );
    cell?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    expect(inserted).toEqual([cell?.textContent?.trim() ?? ""]);

    state.showInsertSymbol = false;
    await settle(() => symbolSearch() === null);
    expect(symbolSearch()).toBeNull();

    // Reopening mounts a new dialog that still lists the recent symbol.
    state.showInsertSymbol = true;
    await settle(() => symbolSearch() !== null);
    expect(recentCells()).toEqual(inserted);
  } finally {
    unmount();
  }
});

test("a symbol the editor refused to insert does not become a recent one", async () => {
  const state = reactive({ showInsertSymbol: true });
  const recentBefore = recentSymbols.value;
  const attempted: string[] = [];
  const unmount = mountSymbolDialog(state, (symbol) => {
    attempted.push(symbol);
    return {
      type: "refused",
      edit: DOCUMENT_EDIT_KIND.insertSymbol,
      reason: { condition: CANONICAL_CONDITION.notReady },
    };
  });
  try {
    await settle(() => symbolSearch() !== null);
    document.body
      .querySelector<HTMLButtonElement>(".symbol-grid .symbol-cell")
      ?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    expect(attempted).toHaveLength(1);
    expect(recentSymbols.value).toBe(recentBefore);
  } finally {
    unmount();
  }
});
