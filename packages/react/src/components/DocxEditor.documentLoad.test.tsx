import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register();

import {
  act,
  Activity,
  createRef,
  Fragment,
  StrictMode,
  useCallback,
  useLayoutEffect,
  useRef,
} from "react";
import { createRoot } from "react-dom/client";

import { panic } from "better-result";
import { afterAll, expect, test } from "bun:test";
import { IntlProvider } from "use-intl";

import { getFolioMessages } from "@stll/folio-core/i18n/messages";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

import { delayedPasswordFixture } from "../../../../test/passwordRetries";
import { DocxEditor } from "./DocxEditor";
import type { DocxEditorProps, DocxEditorRef } from "./DocxEditor.props";

const previousActEnvironment = Reflect.get(
  globalThis,
  "IS_REACT_ACT_ENVIRONMENT",
);
Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", true);
afterAll(() => {
  Reflect.set(globalThis, "IS_REACT_ACT_ENVIRONMENT", previousActEnvironment);
  GlobalRegistrator.unregister();
});

type Fixture = Awaited<ReturnType<typeof delayedPasswordFixture>>;

/** Holds the opening of `input` until `release`. */
const holdOpening = (fixture: Fixture, input: ArrayBuffer) => {
  const open =
    fixture.open.getMockImplementation() ?? panic("Expected a mocked opening");
  const gate = Promise.withResolvers<void>();
  fixture.open.mockImplementation(async (opened, options) => {
    if (opened === input) await gate.promise;
    return open(opened, options);
  });
  return { release: gate.resolve };
};

const settle = () =>
  act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 150));
  });

type HostProps = {
  mode?: "visible" | "hidden";
  strict?: boolean;
  /** Runs in the host's layout effect, before the editor's passive ones. */
  onLayout?: (editor: DocxEditorRef) => void;
  /** Runs when the editor's ref attaches. */
  onAttach?: (editor: DocxEditorRef) => void;
  editorProps?: Partial<DocxEditorProps>;
};

const mountHost = () => {
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  const editor = createRef<DocxEditorRef>();
  const Host = ({ onLayout, onAttach, editorProps }: HostProps) => {
    const ran = useRef<HostProps["onLayout"]>(undefined);
    const attached = useRef(false);
    useLayoutEffect(() => {
      if (!onLayout || ran.current === onLayout) return;
      ran.current = onLayout;
      onLayout(editor.current ?? panic("Expected the editor's ref"));
    }, [onLayout]);
    const attach = useCallback(
      (current: DocxEditorRef | null) => {
        editor.current = current;
        if (!current || attached.current) return;
        attached.current = true;
        onAttach?.(current);
      },
      [onAttach],
    );
    return (
      <DocxEditor
        ref={attach}
        accessibleName="Document editor"
        showToolbar={false}
        {...editorProps}
      />
    );
  };
  const tree = ({ mode = "visible", strict = false, ...props }: HostProps) => {
    const Mode = strict ? StrictMode : Fragment;
    return (
      <Mode>
        <IntlProvider
          locale="en"
          timeZone="UTC"
          messages={getFolioMessages("en")}
        >
          <Activity mode={mode}>
            <Host {...props} />
          </Activity>
        </IntlProvider>
      </Mode>
    );
  };
  return {
    container,
    editor,
    render: (props: HostProps) => act(async () => root.render(tree(props))),
    /** Renders and runs the effects without letting a load go on. */
    renderAtOnce: (props: HostProps) => {
      act(() => root.render(tree(props)));
    },
    text: async () => {
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      return editor.current?.getEditor()?.getView()?.state.doc.textContent;
    },
    type: async (data: string) => {
      await act(async () => editor.current?.ensureEditorView({ focus: false }));
      const view =
        editor.current?.getEditor()?.getView() ?? panic("Expected editor view");
      await act(async () => {
        view.dom.dispatchEvent(
          new InputEvent("beforeinput", {
            bubbles: true,
            cancelable: true,
            inputType: "insertText",
            data,
          }),
        );
      });
    },
    close: async () => {
      await act(async () => root.unmount());
      container.remove();
    },
  };
};

test.each(["layout effect", "callback ref", "strict layout effect"] as const)(
  "a load started from a %s opens in an editor without a source",
  async (from) => {
    const fixture = await delayedPasswordFixture();
    const host = mountHost();
    try {
      const load = (editor: DocxEditorRef) => {
        void editor.loadDocumentBuffer(fixture.next);
      };
      await host.render({
        strict: from === "strict layout effect",
        ...(from === "callback ref" ? { onAttach: load } : { onLayout: load }),
      });
      await settle();
      expect(await host.text()).toBe("New document");
    } finally {
      fixture.dispose();
      await host.close();
    }
  },
  15000,
);

test("a load started as the source is cleared opens", async () => {
  const fixture = await delayedPasswordFixture();
  const host = mountHost();
  try {
    await host.render({ editorProps: { documentBuffer: fixture.previous } });
    await settle();
    expect(await host.text()).toBe("Earlier work");
    await host.render({
      editorProps: { documentBuffer: null },
      onLayout: (editor) => {
        void editor.loadDocumentBuffer(fixture.next);
      },
    });
    await settle();
    expect(await host.text()).toBe("New document");
  } finally {
    fixture.dispose();
    await host.close();
  }
}, 15000);

test.each(["plain buffer", "protected buffer", "model"] as const)(
  "clearing a %s while it opens keeps the open document",
  async (kind) => {
    const fixture = await delayedPasswordFixture();
    const host = mountHost();
    const errors: Error[] = [];
    const signals: AbortSignal[] = [];
    const answer = Promise.withResolvers<string | null>();
    const common = {
      onError: (error: Error) => {
        errors.push(error);
      },
      requestPassword: ({ signal }: { signal: AbortSignal }) => {
        signals.push(signal);
        return answer.promise;
      },
    };
    const model = createEmptyDocument({ initialText: "Withdrawn" });
    const paragraph = model.package.document.content.at(0);
    if (paragraph?.type !== "paragraph") panic("Expected a paragraph");
    // A model without ids takes a moment to prepare.
    delete paragraph.paraId;
    const held = holdOpening(fixture, fixture.next);
    try {
      await host.render({
        editorProps: { ...common, documentBuffer: fixture.previous },
      });
      await settle();
      await host.type("More ");
      const source = {
        "plain buffer": { documentBuffer: fixture.next },
        "protected buffer": { documentBuffer: fixture.locked },
        model: { document: model },
      }[kind];
      if (kind === "protected buffer") {
        await host.render({ editorProps: { ...common, ...source } });
        expect(signals).toHaveLength(1);
      } else {
        host.renderAtOnce({ editorProps: { ...common, ...source } });
      }
      host.renderAtOnce({ editorProps: common });
      held.release();
      answer.resolve(fixture.secret);
      // From here on nothing holds a late answer back.
      fixture.dispose();
      await settle();
      expect(errors).toEqual([]);
      expect(signals.every((signal) => signal.aborted)).toBe(true);
      expect(await host.text()).toContain("More ");
    } finally {
      fixture.dispose();
      await host.close();
    }
  },
  15000,
);

test.each([
  { opened: "open", kind: "plain" },
  { opened: "open", kind: "protected" },
  { opened: "no", kind: "plain" },
  { opened: "no", kind: "protected" },
] as const)(
  "a $kind load through the ref outlasts hiding the editor with $opened document",
  async ({ opened, kind }) => {
    const fixture = await delayedPasswordFixture();
    const host = mountHost();
    const held = holdOpening(fixture, fixture.next);
    const editorProps =
      opened === "open" ? { documentBuffer: fixture.previous } : {};
    try {
      await host.render({ editorProps });
      await settle();
      if (opened === "open") {
        await host.type("More ");
        expect(await host.text()).toContain("More ");
      }
      const input = kind === "plain" ? fixture.next : fixture.locked;
      await act(async () => {
        void host.editor.current?.loadDocumentBuffer(input);
      });
      if (kind === "protected") {
        await settle();
        expect(host.container.querySelector("dialog input")).not.toBeNull();
      }
      await host.render({ editorProps, mode: "hidden" });
      await host.render({ editorProps });
      await settle();
      // The source the host gave first does not come back over the edits.
      if (opened === "open" && kind === "protected")
        expect(await host.text()).toContain("More ");
      held.release();
      await settle();
      if (kind === "plain") expect(await host.text()).toBe("New document");
      else expect(host.container.querySelector("dialog input")).not.toBeNull();
    } finally {
      fixture.dispose();
      await host.close();
    }
  },
  15000,
);
