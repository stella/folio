import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import { act, type ReactNode } from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, beforeAll, expect, mock, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { type DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import { CANONICAL_CONDITION } from "@stll/folio-core/types/canonicalCapabilities";
import type { Document as FolioDocument } from "@stll/folio-core/types/document";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";
import { findInDocument } from "@stll/folio-core/utils/findReplace";
import type { FindResult } from "@stll/folio-core/utils/findReplace";
import { createFindQueryKey } from "@stll/folio-core/utils/findSearchKey";

import {
  type FolioDialog,
  type FolioInputProps,
  FolioUIProvider,
} from "../../ui/folio-ui";
import { loadDefaultPrimitives } from "../../ui/lazy-defaults";
import { HyperlinkPopup } from "../ui/HyperlinkPopup";
import { FindReplaceDialog } from "./FindReplaceDialog";
import {
  HyperlinkDialog,
  type HyperlinkDialogData,
  type HyperlinkDialogProps,
} from "./HyperlinkDialog";
import { ImagePositionDialog } from "./ImagePositionDialog";
import { ImagePropertiesDialog } from "./ImagePropertiesDialog";
import { InsertImageDialog } from "./InsertImageDialog";
import { InsertSymbolDialog } from "./InsertSymbolDialog";
import { InsertTableDialog } from "./InsertTableDialog";
import { PageSetupDialog } from "./PageSetupDialog";
import { PasteSpecialDialog } from "./PasteSpecialDialog";
import { getRecentSymbols } from "./recentSymbols";
import { SetNumberingValueDialog } from "./SetNumberingValueDialog";
import { SplitCellDialog } from "./SplitCellDialog";
import { TablePropertiesDialog } from "./TablePropertiesDialog";
import { WatermarkDialog } from "./WatermarkDialog";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
// The dialogs mount here without the editor, which loads their default
// inputs and dialog parts before a dialog opens.
beforeAll(() => loadDefaultPrimitives());
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

// Test the form lifecycle independently of the consumer's dialog portal implementation.
const dialog = {
  Root: ({ children }) => <>{children}</>,
  Portal: ({ children }) => <>{children}</>,
  Backdrop: () => null,
  Popup: ({ children }) => <div>{children}</div>,
  Title: ({ children }) => <h2>{children}</h2>,
  Close: ({ children }) => <button type="button">{children}</button>,
} satisfies FolioDialog;
// The injected input forwards the native input event through the public
// onChange contract, so Happy DOM drives the real dialog event handler.
const NativeEventInput = ({
  onChange,
  size: _size,
  nativeInput: _nativeInput,
  ...props
}: FolioInputProps) => <input {...props} onInput={onChange} />;
const messages = getFolioMessages("en");
const components = { Dialog: dialog, Input: NativeEventInput };
const imagePosition = { horizontal: { posOffset: 10 }, distTop: 20 };
const imageProperties = { alt: "Diagram", borderWidth: 2 };
const tableProperties = {
  width: 2500,
  widthType: "dxa",
  justification: "center",
} as const;
const hyperlink = { href: "#intro", displayText: "Introduction" };
const watermark = { kind: "text", text: "DRAFT", opacity: 0.3 } as const;
const firstImage = { alt: "first" };
const secondImage = { alt: "second" };
const externalResult = {
  matches: [0, 10, 20].map((startOffset) => ({
    paragraphIndex: 0,
    contentIndex: 0,
    replacement: { status: "allowed" } as const,
    startOffset,
    endOffset: startOffset + 8,
    text: "selected",
  })),
  totalCount: 3,
  currentIndex: 1,
};
const lateExternalResult = { ...externalResult, currentIndex: 2 };
const selectedQueryKey = createFindQueryKey("selected", {
  matchCase: false,
  matchWholeWord: false,
});
const popupData = (anchorEl: HTMLAnchorElement, name: string) => ({
  href: `https://${name}.example`,
  displayText: name,
  anchorEl,
});
const keyedResult = (queryKey: string, result: FindResult) => ({
  queryKey,
  result,
});
const noop = () => {};
const applied = (): DocumentEditOutcome => ({ type: "applied" });
const PICTURE_EDIT_OUTCOMES = {
  applied: { type: "applied" },
  unchanged: { type: "unchanged" },
  refused: {
    type: "refused",
    edit: DOCUMENT_EDIT_KIND.pictureLayout,
    reason: { condition: CANONICAL_CONDITION.stale },
  },
} as const satisfies Record<DocumentEditOutcome["type"], DocumentEditOutcome>;

test("a canceled document pointer press dismisses the hyperlink popup", async () => {
  const container = document.createElement("div");
  const editor = document.createElement("div");
  const anchorEl = document.createElement("a");
  document.body.append(container, editor, anchorEl);
  const root = createRoot(container);
  const onClose = mock(noop);
  editor.addEventListener("pointerdown", (event) => {
    event.preventDefault();
    event.stopPropagation();
  });
  try {
    await act(async () =>
      root.render(
        wrap(
          <HyperlinkPopup
            data={popupData(anchorEl, "selected")}
            onNavigate={noop}
            onCopy={noop}
            onEdit={noop}
            onRemove={noop}
            onClose={onClose}
          />,
        ),
      ),
    );
    await act(async () => {
      editor.dispatchEvent(
        new PointerEvent("pointerdown", {
          bubbles: true,
          cancelable: true,
        }),
      );
    });
    expect(onClose).toHaveBeenCalledTimes(1);
  } finally {
    await act(async () => root.unmount());
    container.remove();
    editor.remove();
    anchorEl.remove();
  }
});

const noMatch = () => null;
const wrap = (children: ReactNode) => (
  <IntlProvider locale="en" timeZone="UTC" messages={messages}>
    <FolioUIProvider components={components}>{children}</FolioUIProvider>
  </IntlProvider>
);

const formCases = [
  (isOpen: boolean) => (
    <ImagePositionDialog
      isOpen={isOpen}
      onClose={noop}
      onApply={applied}
      currentData={imagePosition}
    />
  ),
  (isOpen: boolean) => (
    <ImagePropertiesDialog
      isOpen={isOpen}
      onClose={noop}
      onApply={applied}
      currentData={imageProperties}
    />
  ),
  (isOpen: boolean) => (
    <TablePropertiesDialog
      isOpen={isOpen}
      onClose={noop}
      onApply={noop}
      currentProps={tableProperties}
    />
  ),
  (isOpen: boolean) => (
    <SetNumberingValueDialog isOpen={isOpen} onClose={noop} onApply={noop} />
  ),
  (isOpen: boolean) => (
    <PasteSpecialDialog
      isOpen={isOpen}
      onClose={noop}
      onPaste={noop}
      defaultMode="mergeFormatting"
    />
  ),
  (isOpen: boolean) => (
    <InsertImageDialog isOpen={isOpen} onClose={noop} onInsert={noop} />
  ),
  (isOpen: boolean) => (
    <InsertTableDialog
      isOpen={isOpen}
      onClose={noop}
      onInsert={noop}
      defaultRows={5}
      defaultColumns={4}
    />
  ),
  (isOpen: boolean) => (
    <SplitCellDialog
      isOpen={isOpen}
      onClose={noop}
      onSplit={noop}
      defaultRows={2}
      defaultColumns={3}
    />
  ),
  (isOpen: boolean) => (
    <HyperlinkDialog
      isOpen={isOpen}
      onClose={noop}
      onSubmit={noop}
      currentData={hyperlink}
    />
  ),
  (isOpen: boolean) => (
    <WatermarkDialog
      isOpen={isOpen}
      onClose={noop}
      onApply={noop}
      currentWatermark={watermark}
    />
  ),
  (isOpen: boolean) => (
    <PageSetupDialog isOpen={isOpen} onClose={noop} onApply={noop} />
  ),
];

for (const [index, renderForm] of formCases.entries()) {
  test(`form ${index} initializes immediately and remounts on reopening`, async () => {
    const container = document.createElement("div");
    const root = createRoot(container);
    const values = () =>
      [...container.querySelectorAll("input, select, textarea")].map(
        (field) => {
          if (field instanceof HTMLInputElement)
            return [field.value, field.checked];
          if (
            field instanceof HTMLSelectElement ||
            field instanceof HTMLTextAreaElement
          )
            return field.value;
          return null;
        },
      );
    await act(async () => root.render(wrap(renderForm(true))));
    const originalFields = [
      ...container.querySelectorAll("input, select, textarea"),
    ];
    const initialValues = values();
    expect(originalFields.length).toBeGreaterThan(0);
    await act(async () => root.render(wrap(renderForm(false))));
    expect(container.querySelector("input, select, textarea")).toBeNull();
    await act(async () => root.render(wrap(renderForm(true))));
    expect(values()).toEqual(initialValues);
    expect(container.querySelector("input, select, textarea")).not.toBe(
      originalFields.at(0),
    );
    await act(async () => root.unmount());
  });
}

const pictureDialogs = {
  position: (onClose: () => void, onApply: () => DocumentEditOutcome) => (
    <ImagePositionDialog
      isOpen
      onClose={onClose}
      onApply={onApply}
      currentData={imagePosition}
    />
  ),
  properties: (onClose: () => void, onApply: () => DocumentEditOutcome) => (
    <ImagePropertiesDialog
      isOpen
      onClose={onClose}
      onApply={onApply}
      currentData={imageProperties}
    />
  ),
};

for (const [dialogName, renderDialog] of Object.entries(pictureDialogs))
  for (const [type, outcome] of Object.entries(PICTURE_EDIT_OUTCOMES))
    test(`the picture ${dialogName} dialog ${type === "refused" ? "stays open on" : "closes on"} an edit ${type}`, async () => {
      const container = document.createElement("div");
      const root = createRoot(container);
      const onClose = mock(() => {});
      await act(async () =>
        root.render(wrap(renderDialog(onClose, () => outcome))),
      );
      const apply =
        [...container.querySelectorAll("button")].find(
          (button) => button.textContent === "Apply",
        ) ?? panic("Expected the apply button");
      await act(async () => apply.click());
      expect(onClose).toHaveBeenCalledTimes(type === "refused" ? 0 : 1);
      await act(async () => root.unmount());
    });

test("source changes reset editable forms without retaining values from the previous source", async () => {
  const container = document.createElement("div");
  const root = createRoot(container);
  const render = (currentData: { alt: string }) =>
    wrap(
      <ImagePropertiesDialog
        isOpen
        onClose={noop}
        onApply={applied}
        currentData={currentData}
      />,
    );
  await act(async () => root.render(render(firstImage)));
  expect(container.querySelector("textarea")?.value).toBe("first");
  await act(async () => root.render(render(secondImage)));
  expect(container.querySelector("textarea")?.value).toBe("second");
  await act(async () => root.unmount());
});

test.each([false, true])(
  "replace controls respect field eligibility and readOnly=%s",
  async (readOnly) => {
    const fixture: FolioDocument = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "complexField",
                  fieldType: "DOCVARIABLE",
                  instruction: "DOCVARIABLE label",
                  fieldCode: [],
                  fieldResult: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "hit hit" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const matches = findInDocument(fixture, "hit", {
      matchCase: false,
      matchWholeWord: false,
    });
    const onFind = mock(() => ({
      matches,
      totalCount: matches.length,
      currentIndex: 0,
    }));
    const result = onFind();
    const onReplace = mock(() => false);
    const onReplaceAll = mock(() => ({ replacedCount: 0, skippedCount: 2 }));
    const container = document.createElement("div");
    const root = createRoot(container);
    try {
      await act(async () =>
        root.render(
          wrap(
            <FindReplaceDialog
              isOpen
              replaceMode
              readOnly={readOnly}
              initialSearchText="hit"
              currentSearch={keyedResult(
                createFindQueryKey("hit", {
                  matchCase: false,
                  matchWholeWord: false,
                }),
                result,
              )}
              onClose={noop}
              onFind={onFind}
              onFindNext={noMatch}
              onFindPrevious={noMatch}
              onReplace={onReplace}
              onReplaceAll={onReplaceAll}
            />,
          ),
        ),
      );
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 140));
      });
      const buttons = [
        ...container.querySelectorAll<HTMLButtonElement>("button"),
      ];
      const replaceCurrent = buttons.find(
        (button) => button.textContent === "Replace current match",
      );
      const replaceAll = buttons.find(
        (button) => button.textContent === "Replace all",
      );
      expect(replaceCurrent?.disabled).toBe(true);
      expect(replaceAll?.disabled).toBe(readOnly);
      if (!readOnly) {
        await act(async () => {
          replaceAll?.click();
        });
        expect(onReplaceAll).toHaveBeenCalledWith("hit", "", {
          matchCase: false,
          matchWholeWord: false,
        });
        expect(
          container.querySelector('[role="status"]')?.textContent,
        ).toContain("2 skipped");
      }
      expect(onReplace).not.toHaveBeenCalled();
    } finally {
      await act(async () => root.unmount());
    }
  },
);

test("find initializes selected text, searches, clears on close and refreshes external results", async () => {
  const container = document.createElement("div");
  const root = createRoot(container);
  const onFind = mock(() => ({ matches: [], totalCount: 0, currentIndex: -1 }));
  const onClearHighlights = mock(noop);
  const props = {
    onClose: noop,
    onFind,
    onFindNext: () => null,
    onFindPrevious: () => null,
    onReplace: () => false,
    onReplaceAll: () => ({ replacedCount: 0, skippedCount: 0 }),
    onClearHighlights,
  };
  await act(async () =>
    root.render(
      wrap(
        <FindReplaceDialog {...props} isOpen initialSearchText="selected" />,
      ),
    ),
  );
  expect(container.querySelector("input")?.value).toBe("selected");
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 140));
  });
  expect(onFind).toHaveBeenCalledWith("selected", {
    matchCase: false,
    matchWholeWord: false,
  });
  await act(async () =>
    root.render(
      wrap(
        <FindReplaceDialog
          {...props}
          isOpen
          initialSearchText="selected"
          currentSearch={keyedResult(selectedQueryKey, externalResult)}
        />,
      ),
    ),
  );
  expect(container.textContent).toContain("2 / 3");
  // Rendering a host result must not schedule another identical search.
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 140));
  });
  expect(onFind).toHaveBeenCalledTimes(1);
  await act(async () =>
    root.render(wrap(<FindReplaceDialog {...props} isOpen={false} />)),
  );
  expect(onClearHighlights).toHaveBeenCalled();
  await act(async () =>
    root.render(
      wrap(
        <FindReplaceDialog {...props} isOpen initialSearchText="reopened" />,
      ),
    ),
  );
  expect(container.querySelector("input")?.value).toBe("reopened");
  await act(async () => root.unmount());
});

test("query edits invalidate unchanged host results and reopening an empty query has no matches", async () => {
  const container = document.createElement("div");
  const root = createRoot(container);
  const onFindNext = mock(() => externalResult.matches.at(0) ?? null);
  const onFindPrevious = mock(() => externalResult.matches.at(0) ?? null);
  const onFind = mock(() => externalResult);
  const props = {
    onClose: noop,
    onFind,
    onFindNext,
    onFindPrevious,
    onReplace: () => false,
    onReplaceAll: () => ({ replacedCount: 0, skippedCount: 0 }),
    currentSearch: { result: externalResult, queryKey: selectedQueryKey },
  };
  const render = (isOpen: boolean, initialSearchText: string) =>
    wrap(
      <FindReplaceDialog
        {...props}
        isOpen={isOpen}
        initialSearchText={initialSearchText}
      />,
    );
  const navigation = () => [
    ...container.querySelectorAll<HTMLButtonElement>(
      'button[aria-label="Previous match"], button[aria-label="Next match"]',
    ),
  ];
  const assertReset = () => {
    expect(container.textContent).not.toMatch(/\d+ \/ \d+/u);
    expect(navigation()).toHaveLength(2);
    expect(navigation().every((button) => button.disabled)).toBe(true);
  };
  try {
    await act(async () => root.render(render(true, "selected")));
    assertReset();
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 140));
    });
    expect(container.textContent).toContain("2 / 3");
    const input = container.querySelector("input");
    if (!input) panic("Find input missing");
    // A new nonempty query must not navigate matches from the previous query
    // during the debounce interval, even when currentResult is unchanged.
    await act(async () => {
      input.value = "different";
      input.dispatchEvent(new Event("input", { bubbles: true }));
    });
    expect(input.value).toBe("different");
    assertReset();
    await act(async () =>
      root.render(
        wrap(
          <FindReplaceDialog
            {...props}
            isOpen
            initialSearchText="selected"
            currentSearch={keyedResult(selectedQueryKey, lateExternalResult)}
          />,
        ),
      ),
    );
    // A new host identity for the old query cannot revive a cleared result.
    assertReset();
    await act(async () => {
      input.value = "";
      input.dispatchEvent(new Event("input", { bubbles: true }));
    });
    expect(input.value).toBe("");
    expect(onFind).toHaveBeenCalledWith("", {
      matchCase: false,
      matchWholeWord: false,
    });
    assertReset();
    await act(async () => {
      for (const button of navigation()) button.click();
    });
    expect(onFindNext).not.toHaveBeenCalled();
    expect(onFindPrevious).not.toHaveBeenCalled();
    await act(async () => root.render(render(false, "")));
    await act(async () => root.render(render(true, "")));
    expect(container.querySelector("input")?.value).toBe("");
    assertReset();
    await act(async () => {
      for (const button of navigation()) button.click();
    });
    expect(onFindNext).not.toHaveBeenCalled();
    expect(onFindPrevious).not.toHaveBeenCalled();
  } finally {
    await act(async () => root.unmount());
  }
});

test.each(["matchCase", "matchWholeWord"] as const)(
  "find publishes %s edits before the pending search",
  async (option) => {
    const container = document.createElement("div");
    document.body.append(container);
    const root = createRoot(container);
    const onFind = mock(() => externalResult);
    const onQueryChange = mock(noop);
    const props = {
      onClose: noop,
      onFind,
      onQueryChange,
      onFindNext: noMatch,
      onFindPrevious: noMatch,
      onReplace: () => false,
      onReplaceAll: () => ({ replacedCount: 0, skippedCount: 0 }),
    };
    try {
      await act(async () =>
        root.render(
          wrap(
            <FindReplaceDialog
              {...props}
              isOpen
              initialSearchText="selected"
            />,
          ),
        ),
      );
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 140));
      });
      expect(onFind).toHaveBeenCalledTimes(1);
      const checkbox = container
        .querySelectorAll<HTMLInputElement>("input[type='checkbox']")
        .item(option === "matchCase" ? 0 : 1);
      expect(checkbox).not.toBeNull();
      await act(async () => checkbox.click());
      expect(onQueryChange).toHaveBeenLastCalledWith("selected", {
        matchCase: option === "matchCase",
        matchWholeWord: option === "matchWholeWord",
      });
      expect(onFind).toHaveBeenCalledTimes(1);
    } finally {
      await act(async () => root.unmount());
      container.remove();
    }
  },
);

test("a host result for another query cannot enable replacement of the dialog query", async () => {
  const container = document.createElement("div");
  const root = createRoot(container);
  const onReplace = mock(() => true);
  const props = {
    onClose: noop,
    onFind: () => externalResult,
    onFindNext: noMatch,
    onFindPrevious: noMatch,
    onReplace,
    onReplaceAll: () => ({ replacedCount: 0, skippedCount: 0 }),
  };
  const render = (currentQueryKey: string, currentResult = externalResult) =>
    wrap(
      <FindReplaceDialog
        {...props}
        isOpen
        replaceMode
        initialSearchText="selected"
        currentSearch={keyedResult(currentQueryKey, currentResult)}
      />,
    );
  const replaceButton = () =>
    Array.from(container.querySelectorAll<HTMLButtonElement>("button")).find(
      (button) => button.textContent === "Replace current match",
    );
  try {
    await act(async () => root.render(render(selectedQueryKey)));
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 140));
    });
    expect(replaceButton()?.disabled).toBe(false);
    await act(async () =>
      root.render(
        render(
          createFindQueryKey("another query", {
            matchCase: false,
            matchWholeWord: false,
          }),
          lateExternalResult,
        ),
      ),
    );
    expect(container.querySelector("input")?.value).toBe("selected");
    expect(replaceButton()?.disabled).toBe(true);
    await act(async () => replaceButton()?.click());
    expect(onReplace).not.toHaveBeenCalled();
  } finally {
    await act(async () => root.unmount());
  }
});

test("popup resets edit mode when the link changes and after closing", async () => {
  const container = document.createElement("div");
  document.body.append(container);
  const anchorEl = document.createElement("a");
  document.body.append(anchorEl);
  const root = createRoot(container);
  const props = {
    onNavigate: noop,
    onCopy: noop,
    onEdit: noop,
    onRemove: noop,
    onClose: noop,
  };
  const first = popupData(anchorEl, "first");
  const second = popupData(anchorEl, "second");
  await act(async () =>
    root.render(wrap(<HyperlinkPopup {...props} data={first} />)),
  );
  const edit = container.querySelector<HTMLButtonElement>(
    'button[title="Edit link"]',
  );
  expect(edit).not.toBeNull();
  await act(async () => edit?.click());
  expect(container.querySelector("input")?.value).toBe("first");
  await act(async () =>
    root.render(wrap(<HyperlinkPopup {...props} data={second} />)),
  );
  expect(container.querySelector("input")).toBeNull();
  expect(container.textContent).toContain("https://second.example");
  await act(async () =>
    root.render(wrap(<HyperlinkPopup {...props} data={null} />)),
  );
  await act(async () =>
    root.render(wrap(<HyperlinkPopup {...props} data={first} />)),
  );
  expect(container.querySelector("input")).toBeNull();
  await act(async () => root.unmount());
  anchorEl.remove();
  container.remove();
});

test("recent symbols persist after the editor unmounts the symbol dialog", async () => {
  const container = document.createElement("div");
  const onInsert = mock((_symbol: string) => applied());
  const symbolDialog = (
    <InsertSymbolDialog isOpen onClose={noop} onInsert={onInsert} />
  );
  const recentSymbols = () => {
    const label = Array.from(container.querySelectorAll("span")).find(
      (span) => span.textContent === "Recent",
    );
    return Array.from(
      label?.parentElement?.querySelectorAll("button") ?? [],
      (button) => button.textContent,
    );
  };
  let root = createRoot(container);
  await act(async () => root.render(wrap(symbolDialog)));
  expect(recentSymbols()).toEqual([]);
  const symbol = container.querySelector<HTMLButtonElement>(".grid button");
  await act(async () => {
    symbol?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
  });
  const inserted = onInsert.mock.calls.map(([char]) => char);
  expect(inserted).toEqual([symbol?.textContent ?? ""]);
  await act(async () => root.unmount());

  // The editor mounts a new dialog on the next opening.
  root = createRoot(container);
  await act(async () => root.render(wrap(symbolDialog)));
  expect(recentSymbols()).toEqual(inserted);
  await act(async () => root.unmount());
});

test("a symbol the editor refused to insert does not become a recent one", async () => {
  const container = document.createElement("div");
  const onInsert = mock((_symbol: string): DocumentEditOutcome => ({
    type: "refused",
    edit: DOCUMENT_EDIT_KIND.insertSymbol,
    reason: { condition: CANONICAL_CONDITION.notReady },
  }));
  const recentBefore = getRecentSymbols();
  const root = createRoot(container);
  await act(async () =>
    root.render(
      wrap(<InsertSymbolDialog isOpen onClose={noop} onInsert={onInsert} />),
    ),
  );
  const symbol =
    container.querySelector<HTMLButtonElement>(".grid button") ??
    panic("Expected a symbol");
  await act(async () => {
    symbol.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
  });
  expect(onInsert).toHaveBeenCalledTimes(1);
  expect(getRecentSymbols()).toBe(recentBefore);
  await act(async () => root.unmount());
});

/** A link dialog on `currentData`, and what it submitted. */
const mountLinkDialog = async (
  currentData: { href: string; displayText: string } | undefined,
  refused: string | undefined,
) => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const submitted: HyperlinkDialogData[] = [];
  const close = mock(() => {});
  const submit = mock((data: HyperlinkDialogData) => {
    submitted.push(data);
    return refused === undefined ? undefined : { refused };
  });
  await act(async () =>
    root.render(
      wrap(
        <HyperlinkDialog
          isOpen
          onClose={close}
          onSubmit={submit}
          {...(currentData && { currentData })}
        />,
      ),
    ),
  );
  const field = (label: string) =>
    [...container.querySelectorAll("label")]
      .find((candidate) => candidate.textContent?.startsWith(label))
      ?.querySelector("input") ?? null;
  return {
    submitted,
    closed: () => close.mock.calls.length,
    alert: () => container.querySelector('[role="alert"]')?.textContent,
    field,
    type: async (label: string, value: string) => {
      const input = field(label) ?? panic(`Expected the ${label} field`);
      await act(async () => {
        // happy-dom has no `oninput`, so React reads the focused field on keyup.
        input.focus();
        Reflect.set(HTMLInputElement.prototype, "value", value, input);
        input.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));
      });
    },
    submit: async () => {
      const button = [...container.querySelectorAll("button")].find(
        ({ textContent }) =>
          textContent === "Insert" || textContent === "Update",
      );
      await act(async () => button?.click());
    },
    unmount: async () => {
      await act(async () => root.unmount());
      container.remove();
    },
  };
};

test("the link dialog takes the addresses the document takes", async () => {
  for (const [typed, href] of [
    ["example.com/terms", "https://example.com/terms"],
    ["mailto:a@example.com", "mailto:a@example.com"],
    ["ftp://example.com/file", null],
    ["javascript:alert(1)", null],
  ] as const) {
    const form = await mountLinkDialog(undefined, undefined);
    await form.type("Address", typed);
    await form.submit();
    expect(
      form.submitted.map((data) => data.href),
      typed,
    ).toEqual(href === null ? [] : [href]);
    await form.unmount();
  }
});

test("a refused link keeps the dialog open with its text and the reason", async () => {
  const form = await mountLinkDialog(undefined, "Not now.");
  await form.type("Address", "example.com");
  await form.type("Text to display", "Terms");
  await form.submit();
  expect(form.submitted).toHaveLength(1);
  expect(form.closed()).toBe(0);
  expect(form.field("Address")?.value).toBe("example.com");
  expect(form.field("Text to display")?.value).toBe("Terms");
  expect(form.alert()).toBe("Not now.");
  await form.unmount();
});

test("the dialog of a linked picture has no text to give it", async () => {
  const form = await mountLinkDialog(
    { href: "https://example.com/", displayText: "" },
    undefined,
  );
  expect(form.field("Text to display")).toBeNull();
  await form.type("Address", "example.org");
  await form.submit();
  expect(form.submitted).toEqual([
    { href: "https://example.org/", displayText: "" },
  ]);
  expect(form.closed()).toBe(1);
  await form.unmount();
});

const OPEN_LINK = { href: "https://example.com/", displayText: "Terms" };

test("the link dialog closes on whatever a host answers but a refusal", async () => {
  for (const onSubmit of [
    async () => {},
    async () => true,
    () => true,
    () => null,
    () => ({ saved: true }),
  ] satisfies HyperlinkDialogProps["onSubmit"][]) {
    const container = document.createElement("div");
    const root = createRoot(container);
    const close = mock(() => {});
    await act(async () =>
      root.render(
        wrap(
          <HyperlinkDialog
            currentData={OPEN_LINK}
            isOpen
            onClose={close}
            onRemove={onSubmit}
            onSubmit={onSubmit}
          />,
        ),
      ),
    );
    for (const name of ["Update", "Remove"]) {
      const button = [...container.querySelectorAll("button")].find(
        ({ textContent }) => textContent === name,
      );
      await act(async () => button?.click());
    }
    expect(close).toHaveBeenCalledTimes(2);
    expect(container.querySelector('[role="alert"]')).toBeNull();
    await act(async () => root.unmount());
  }
});
