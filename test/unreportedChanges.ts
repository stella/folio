/**
 * What a host hears of the edits made in an editor that is hidden, shown,
 * given other documents and closed: each one exactly once, through `onChange`
 * or `onUnreportedChange`, which names the document's own source.
 */
import { expect } from "bun:test";
import * as fc from "fast-check";

import type { FolioEditor } from "@stll/folio-core/controller/folioEditor";
import { createDocx } from "@stll/folio-core/docx/rezip";
import type { Document } from "@stll/folio-core/types/document";
import { createEmptyDocument } from "@stll/folio-core/utils/createDocument";

const WAYS = ["props", "loadDocument", "loadDocumentBuffer"] as const;
type Way = (typeof WAYS)[number];

type Step =
  | { type: "edit" | "compose" | "wait" | "hide" | "show" }
  | { type: "switch"; way: Way; supersedes: boolean };

const stepArb: fc.Arbitrary<Step> = fc.oneof(
  { weight: 5, arbitrary: fc.constant<Step>({ type: "edit" }) },
  {
    weight: 4,
    arbitrary: fc
      .constantFrom("compose", "wait", "hide", "show")
      .map((type): Step => ({ type })),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("switch"),
      way: fc.constantFrom(...WAYS),
      supersedes: fc.boolean(),
    }),
  },
);

export const hostStepsArb = fc.array(stepArb, { minLength: 1, maxLength: 7 });

export type UnreportedChange = {
  document: Document;
  source: unknown;
};

/** The host's two listeners, and what they heard. */
export const createChangeRecorder = () => {
  const reports: { text: string; source: unknown; isLast: boolean }[] = [];
  return {
    reports,
    onChange: (document: Document) => {
      reports.push({ text: textOf(document), source: null, isLast: false });
    },
    onUnreportedChange: ({ document, source }: UnreportedChange) => {
      reports.push({ text: textOf(document), source, isLast: true });
    },
  };
};

export const textOf = (document: Document): string =>
  document.package.document.content
    .flatMap((block) => (block.type === "paragraph" ? block.content : []))
    .flatMap((inline) => (inline.type === "run" ? inline.content : []))
    .map((content) => (content.type === "text" ? content.text : ""))
    .join("");

export type HostDriver = {
  /** Type into the shown document, or leave a composition of it open. */
  type: (text: string, input: "typed" | "composed") => Promise<void>;
  /** Longer than every notification waits. */
  settle: () => Promise<void>;
  hide: () => Promise<void>;
  show: () => Promise<void>;
  /** Hand over `document`, or its bytes; resolves before the bytes open. */
  open: (
    way: Way,
    source: { document: Document; bytes: ArrayBuffer },
  ) => Promise<void>;
  /** Wait until the shown document's text contains `text`. */
  opened: (text: string) => Promise<void>;
  close: () => Promise<void>;
};

type HostedDocument = {
  name: string;
  document: Document;
  bytes: ArrayBuffer;
  source: unknown;
  edits: string[];
};

const createHostedDocument = async (index: number): Promise<HostedDocument> => {
  // Lower case: an edit is one capital letter.
  const name = `document ${index}.`;
  const document = createEmptyDocument({ initialText: name });
  const bytes = await createDocx(document);
  return { name, document, bytes, source: document, edits: [] };
};

/** `mount` shows the document it is given through the host's props. */
export const expectEachEditReportedOnce = async (
  steps: readonly Step[],
  mount: (
    first: Document,
    recorder: ReturnType<typeof createChangeRecorder>,
  ) => Promise<HostDriver>,
): Promise<void> => {
  const recorder = createChangeRecorder();
  const documents = [await createHostedDocument(0)];
  let shown = documents[0]!;
  let edits = 0;
  let isHidden = false;
  let isComposing = false;
  const host = await mount(shown.document, recorder);
  try {
    await host.opened(shown.name);
    for (const step of steps) {
      switch (step.type) {
        case "edit":
        case "compose": {
          // Nobody types into a hidden editor or beside an open composition.
          if (isHidden || isComposing) break;
          const letter = String.fromCodePoint(65 + edits);
          edits += 1;
          shown.edits.push(letter);
          isComposing = step.type === "compose";
          await host.type(letter, isComposing ? "composed" : "typed");
          break;
        }
        case "wait":
          await host.settle();
          break;
        case "hide":
          if (isHidden) break;
          isHidden = true;
          await host.hide();
          break;
        case "show":
          if (!isHidden) break;
          isHidden = false;
          isComposing = false;
          await host.show();
          break;
        case "switch": {
          if (isHidden) break;
          isComposing = false;
          const next = await createHostedDocument(documents.length);
          documents.push(next);
          if (step.supersedes) {
            const dropped = await createHostedDocument(documents.length);
            documents.push(dropped);
            await host.open("loadDocumentBuffer", dropped);
          }
          if (step.way === "loadDocumentBuffer") next.source = next.bytes;
          await host.open(step.way, next);
          shown = next;
          await host.opened(next.name);
          break;
        }
        default:
          step satisfies never;
      }
    }
  } finally {
    await host.close();
  }
  const heardAtClose = recorder.reports.length;
  await new Promise((resolve) => setTimeout(resolve, 300));
  expect(recorder.reports).toHaveLength(heardAtClose);

  for (const { name, source, edits: made } of documents) {
    const about = recorder.reports.filter(({ text }) => text.includes(name));
    const heard = new Set<string>();
    for (const report of about) {
      const news = made.filter(
        (letter) => report.text.includes(letter) && !heard.has(letter),
      );
      // A report of nothing new repeats an earlier one.
      expect(news, `${name} ${report.text}`).not.toEqual([]);
      for (const letter of news) heard.add(letter);
      if (report.isLast) expect(report.source).toBe(source);
    }
    expect([...heard], name).toEqual(made);
  }
};

type EditorView = NonNullable<ReturnType<FolioEditor["getView"]>>;

export const typeText = (dom: HTMLElement, text: string): void => {
  dom.dispatchEvent(
    new InputEvent("beforeinput", {
      inputType: "insertText",
      data: text,
      cancelable: true,
      bubbles: true,
    }),
  );
};

/** Starts a composition of `text` and leaves it open. */
export const composeText = (
  view: Pick<EditorView, "dom" | "state" | "dispatch">,
  text: string,
): void => {
  view.dom.dispatchEvent(
    new CompositionEvent("compositionstart", { bubbles: true }),
  );
  view.dispatch(
    view.state.tr
      .insertText(text, view.state.selection.from)
      .setMeta("composition", 1),
  );
};
