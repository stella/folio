/**
 * Every list gesture × every package shape × both editing modes, through a
 * save and a reparse.
 *
 * A list command's result is only real once it is saved: the paragraph can
 * paint as a list item while the model references a numbering instance the
 * package does not define, and the first sign is a save that throws (#1091).
 * It can also join a list it has no business joining, which the save accepts
 * and a reader only notices as renumbered clauses (#1092). So each cell here
 * applies one gesture the way the editor applies it (the command, or the typed
 * marker fed through the text-input funnel with the editor's plugin order),
 * saves with `repackDocx`, parses the bytes back, and checks the invariants
 * that hold for every list in every package:
 *
 * - the save succeeds and every `w:numPr` names an instance the package defines;
 * - the paragraph is a list item of the requested kind, showing the requested
 *   first marker (a new list; the target never touches another list);
 * - every other paragraph keeps its label (no list, heading numbering included,
 *   is renumbered by a gesture elsewhere);
 * - while suggesting, the change is a tracked paragraph-property change.
 *
 * New gestures and package shapes are rows in the tables below; the
 * invariants apply to them unchanged.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import {
  type Command,
  EditorState,
  TextSelection,
  type Transaction,
} from "prosemirror-state";

import {
  finalizeParagraphFormatting,
  paragraphNumberingReference,
} from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import { createReferenceEditorKit } from "../../../__tests__/createReferenceEditorKit";
import { rejectAllChanges } from "../../../__tests__/reference-editor/comments";
import { getChangeTrackerState } from "../../../__tests__/reference-editor/ParagraphChangeTrackerExtension";
import { createSuggestionModePlugin } from "../../../__tests__/reference-editor/suggestionMode";
import { FolioDocxReviewer } from "../../../ai-edits/headless";
import { ensureParaIds } from "../../../docx/ensureParaIds";
import { paragraphNumberingReferenceId } from "../../../docx/numberingReference";
import { paragraphFormattingWithAuthoredIndentation } from "../../../docx/paragraphPropertySource";
import { parseDocx } from "../../../docx/parser";
import { createDocx, repackDocx } from "../../../docx/rezip";
import { attemptSelectiveSave } from "../../../docx/selectiveSave";
import { fromMarkdown } from "../../../markdown/fromMarkdown";
import type {
  BlockContent,
  Document,
  Paragraph,
} from "../../../types/document";
import { expectParagraphAttrs } from "../../attrs";
import { fromProseDoc } from "../../conversion/fromProseDoc";
import { toProseDoc } from "../../conversion/toProseDoc";
import {
  continueNumbering,
  restartNumbering,
  setNumberingValue,
} from "../../listNumbering";
import { paragraphIndentationFromFormatting } from "../../paragraphIndentation";
import { createDocumentNumberingPlugin } from "../../plugins/documentNumbering";
import { createDocumentStylesPlugin } from "../../plugins/documentStyles";
import { dispatchEditorTextInput } from "../../textInput";
import { ExtensionManager } from "../ExtensionManager";
import { toggleBulletList, toggleNumberedList } from "./ListExtension";

setDefaultTimeout(60_000);

const TARGET = "Target paragraph";

// ============================================================================
// PACKAGE SHAPES
// ============================================================================

type PackageShape = {
  name: string;
  build: () => Document;
};

/** Headings numbered through their paragraph style, the only decimal list. */
const styleNumberedHeadings = (): Document => {
  const model = fromMarkdown(
    `# Agreement\n\n## Scope\n\nThe Supplier delivers the goods.\n\n${TARGET}\n\n## Payment\n\nPayment is due in ten days.`,
  );
  model.package.numbering = {
    abstractNums: [
      {
        abstractNumId: 5,
        multiLevelType: "multilevel",
        levels: [
          {
            ilvl: 0,
            start: 1,
            numFmt: "decimal",
            lvlText: "%1.",
            suffix: "space",
          },
          {
            ilvl: 1,
            start: 1,
            numFmt: "decimal",
            lvlText: "%1.%2.",
            suffix: "space",
          },
        ],
      },
    ],
    nums: [{ numId: 5, abstractNumId: 5 }],
  };
  const heading = model.package.styles?.styles.find(
    ({ styleId }) => styleId === "Heading2",
  );
  if (!heading) {
    throw new Error("the markdown style set must define Heading2");
  }
  heading.pPr = {
    ...heading.pPr,
    numPr: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
  };
  return model;
};

const HOST_DECIMAL_NUM_ID = 901;
const HOST_BULLET_NUM_ID = 902;
const TOGGLE_BACK_KINDS = ["bullet", "decimal"] as const;
const TOGGLE_BACK_FORMATTING = [
  "absent",
  "direct-zero",
  "direct",
  "styled",
] as const;

/**
 * A host-prepared package: an unused decimal and an unused bullet instance,
 * first in `w:numbering`, that no paragraph references yet.
 */
const hostPreparedLists = (markdown: string): Document => {
  const model = fromMarkdown(markdown);
  const existing = model.package.numbering ?? { abstractNums: [], nums: [] };
  model.package.numbering = {
    abstractNums: [
      {
        abstractNumId: 900,
        levels: [{ ilvl: 0, start: 1, numFmt: "decimal", lvlText: "%1." }],
      },
      {
        abstractNumId: 901,
        levels: [{ ilvl: 0, start: 1, numFmt: "bullet", lvlText: "•" }],
      },
      ...existing.abstractNums,
    ],
    nums: [
      { numId: HOST_DECIMAL_NUM_ID, abstractNumId: 900 },
      { numId: HOST_BULLET_NUM_ID, abstractNumId: 901 },
      ...existing.nums,
    ],
  };
  return model;
};

const PACKAGE_SHAPES: readonly PackageShape[] = [
  {
    name: "unused host lists 901 decimal + 902 bullet first",
    build: () => hostPreparedLists(`Intro paragraph.\n\n${TARGET}\n\nTail.`),
  },
  {
    name: "no numbering part",
    build: () => fromMarkdown(`Intro paragraph.\n\n${TARGET}\n\nTail.`),
  },
  {
    name: "bullet list only",
    build: () => fromMarkdown(`- Alpha\n- Beta\n\nPlain text.\n\n${TARGET}`),
  },
  {
    name: "decimal list only",
    build: () => fromMarkdown(`1. Alpha\n2. Beta\n\nPlain text.\n\n${TARGET}`),
  },
  { name: "style-numbered headings", build: styleNumberedHeadings },
  {
    name: "several lists",
    build: () =>
      fromMarkdown(
        `1. Alpha\n2. Beta\n\nMiddle prose.\n\n- Gamma\n- Delta\n\nPlain text.\n\n${TARGET}`,
      ),
  },
];

// ============================================================================
// GESTURES
// ============================================================================

type Expected = {
  kind: "bullet" | "numbered";
  /** The marker the target shows after the save. */
  label: string;
};

type Gesture =
  | { type: "command"; name: string; command: Command; expected: Expected }
  | { type: "typed"; marker: string; expected: Expected };

const BULLET: Expected = { kind: "bullet", label: "•" };

const LIST_GESTURES: readonly Gesture[] = [
  {
    type: "command",
    name: "Bullet List",
    command: toggleBulletList,
    expected: BULLET,
  },
  {
    type: "command",
    name: "Numbered List",
    command: toggleNumberedList,
    expected: { kind: "numbered", label: "1." },
  },
  { type: "typed", marker: "- ", expected: BULLET },
  { type: "typed", marker: "* ", expected: BULLET },
  { type: "typed", marker: "1. ", expected: { kind: "numbered", label: "1." } },
  { type: "typed", marker: "1) ", expected: { kind: "numbered", label: "1)" } },
  { type: "typed", marker: "3. ", expected: { kind: "numbered", label: "3." } },
  { type: "typed", marker: "a. ", expected: { kind: "numbered", label: "a." } },
  { type: "typed", marker: "a) ", expected: { kind: "numbered", label: "a)" } },
  { type: "typed", marker: "A. ", expected: { kind: "numbered", label: "A." } },
  { type: "typed", marker: "i. ", expected: { kind: "numbered", label: "i." } },
  { type: "typed", marker: "I. ", expected: { kind: "numbered", label: "I." } },
];

const gestureName = (gesture: Gesture): string =>
  gesture.type === "command" ? gesture.name : `typed "${gesture.marker}"`;

// ============================================================================
// EDITOR
// ============================================================================

const EDITING_MODES = ["editing", "suggesting"] as const;
type EditingMode = (typeof EDITING_MODES)[number];

/** A document as `createDocx` + `ensureParaIds` + `parseDocx` hand it to an editor. */
const packageOf = async (model: Document): Promise<Document> => {
  const { docx } = await ensureParaIds(new Uint8Array(await createDocx(model)));
  return parseDocx(docx, { preloadFonts: false, detectVariables: false });
};

type Editor = {
  state: EditorState;
  composing: false;
  dispatch: (tr: Transaction) => void;
  someProp: (
    name: "handleTextInput",
    f: (handler: never) => unknown,
  ) => unknown;
};

/**
 * An editor with the plugins the real one runs, in its order: the host's
 * suggestion plugin first, then the extension plugins, then the document's
 * styles and numbering (see `createHiddenEditorState`).
 */
const editorFor = (document: Document, mode: EditingMode): Editor => {
  const manager = new ExtensionManager(createReferenceEditorKit());
  manager.buildSchema();
  manager.initializeRuntime();
  const { styles, numbering, theme } = document.package;
  const editor: Editor = {
    state: EditorState.create({
      doc: toProseDoc(document, { styles, theme }),
      plugins: [
        createDocumentNumberingPlugin(numbering),
        createSuggestionModePlugin(mode === "suggesting", "Reviewer"),
        ...manager.getPlugins(),
        createDocumentStylesPlugin(styles),
      ],
    }),
    composing: false,
    dispatch(tr) {
      editor.state = editor.state.apply(tr);
    },
    someProp(name, f) {
      for (const plugin of editor.state.plugins) {
        const prop = plugin.props[name];
        if (prop) {
          // SAFETY: `handleTextInput` is the only prop this stand-in routes.
          const handled = f(prop.bind(plugin) as never);
          if (handled) {
            return handled;
          }
        }
      }
      return undefined;
    },
  };
  return editor;
};

const paragraphStart = (state: EditorState, text: string): number => {
  let found: number | null = null;
  state.doc.descendants((node, pos) => {
    if (found !== null) {
      return false;
    }
    if (node.type.name === "paragraph" && node.textContent === text) {
      found = pos + 1;
    }
    return node.type.name !== "paragraph";
  });
  if (found === null) {
    throw new Error(`no paragraph reads "${text}"`);
  }
  return found;
};

/** Type `text` one character at a time through the editor's text-input funnel. */
const typeText = (editor: Editor, text: string): void => {
  for (const character of text) {
    dispatchEditorTextInput(editor, character);
  }
};

const applyGesture = (editor: Editor, gesture: Gesture): void => {
  const start = paragraphStart(editor.state, TARGET);
  editor.dispatch(
    editor.state.tr.setSelection(TextSelection.create(editor.state.doc, start)),
  );
  if (gesture.type === "command") {
    expect(gesture.command(editor.state, editor.dispatch)).toBe(true);
    return;
  }
  typeText(editor, gesture.marker);
};

// ============================================================================
// INVARIANTS
// ============================================================================

const paragraphsOf = (blocks: readonly BlockContent[]): Paragraph[] =>
  blocks.flatMap((block) => {
    switch (block.type) {
      case "paragraph":
        return [block];
      case "table":
        return block.rows.flatMap((row) =>
          row.cells.flatMap((cell) => paragraphsOf(cell.content)),
        );
      default:
        return [];
    }
  });

/** Every `w:numPr` in the body, live or recorded as a tracked change's previous state. */
const expectEveryReferenceDefined = (document: Document): void => {
  const defined = new Set(
    (document.package.numbering?.nums ?? []).map(({ numId }) => numId),
  );
  for (const paragraph of paragraphsOf(document.package.document.content)) {
    const references = [
      paragraph.formatting?.numPr,
      ...(paragraph.propertyChanges ?? []).map(
        (change) => change.previousFormatting?.numPr,
      ),
    ];
    for (const numPr of references) {
      const numId = paragraphNumberingReferenceId(numPr ?? undefined);
      if (numId !== undefined) {
        expect(defined.has(numId)).toBe(true);
      }
    }
  }
};

type Label = { text: string; label: string };

const labelsOf = async (bytes: ArrayBuffer): Promise<Label[]> =>
  (await FolioDocxReviewer.fromBuffer(bytes))
    .getContent()
    .map(({ text, displayLabel }) => ({ text, label: displayLabel ?? "" }));

const targetParagraph = (document: Document): Paragraph => {
  const paragraph = paragraphsOf(document.package.document.content).find(
    (candidate) =>
      candidate.content.some(
        (child) =>
          child.type === "run" &&
          child.content.some(
            (part) => part.type === "text" && part.text.includes("Target"),
          ),
      ),
  );
  if (!paragraph) {
    throw new Error("the saved package lost the target paragraph");
  }
  return paragraph;
};

// ============================================================================
// MATRIX
// ============================================================================

describe("list gestures × package shapes × editing modes", () => {
  for (const shape of PACKAGE_SHAPES) {
    for (const mode of EDITING_MODES) {
      describe(`${shape.name}, ${mode}`, () => {
        for (const gesture of LIST_GESTURES) {
          test(gestureName(gesture), async () => {
            const document = await packageOf(shape.build());
            const before = await labelsOf(await repackDocx(document));
            const editor = editorFor(document, mode);

            applyGesture(editor, gesture);

            for (const saved of await savesOf(editor, document)) {
              await expectListInvariants({ saved, before, gesture, mode });
            }
          });
        }
      });
    }
  }
});

type ListInvariantsOptions = {
  saved: ArrayBuffer;
  before: readonly Label[];
  gesture: Gesture;
  mode: EditingMode;
};

/**
 * Both packages the editor may write: the full repack, and the selective save
 * that patches only the changed parts of the source package when it can.
 */
const savesOf = async (
  editor: Editor,
  document: Document,
): Promise<ArrayBuffer[]> => {
  const model = fromProseDoc(editor.state.doc, document, {
    stylesheetSource: { type: "package" },
  });
  const tracker = getChangeTrackerState(editor.state);
  const { originalBuffer } = document;
  if (!tracker || !originalBuffer) {
    throw new Error("the editor must track changes against a source package");
  }
  const selective = await attemptSelectiveSave(model, originalBuffer, tracker);
  return [await repackDocx(model), ...(selective ? [selective] : [])];
};

const expectListInvariants = async ({
  saved,
  before,
  gesture,
  mode,
}: ListInvariantsOptions): Promise<void> => {
  const reparsed = await parseDocx(saved, {
    preloadFonts: false,
    detectVariables: false,
  });
  expectEveryReferenceDefined(reparsed);

  const target = targetParagraph(reparsed);
  expect(target.listRendering?.isBullet ?? false).toBe(
    gesture.expected.kind === "bullet",
  );

  const after = await labelsOf(saved);
  expect(after.map(({ text }) => text)).toEqual(before.map(({ text }) => text));
  expect(after.find(({ text }) => text === TARGET)?.label).toBe(
    gesture.expected.label,
  );
  expect(after.filter(({ text }) => text !== TARGET)).toEqual(
    before.filter(({ text }) => text !== TARGET),
  );

  // A new list: no other paragraph shares the target's instance.
  const targetNumId = paragraphNumberingReferenceId(target.formatting?.numPr);
  const sharing = paragraphsOf(reparsed.package.document.content).filter(
    (paragraph) =>
      paragraph !== target &&
      paragraphNumberingReferenceId(paragraph.formatting?.numPr) ===
        targetNumId,
  );
  expect(sharing).toHaveLength(0);

  // Suggesting records exactly one change whose previous state is
  // the plain paragraph, so a reject restores it.
  const changes = target.propertyChanges ?? [];
  expect(changes).toHaveLength(mode === "suggesting" ? 1 : 0);
  expect(
    paragraphNumberingReferenceId(
      changes.at(0)?.previousFormatting?.numPr ?? undefined,
    ),
  ).toBeUndefined();
};

// ============================================================================
// WHICH LIST A GESTURE JOINS
// ============================================================================

type Session = {
  document: Document;
  editor: Editor;
};

const sessionOf = async (
  model: Document,
  mode: EditingMode = "editing",
): Promise<Session> => {
  const document = await packageOf(model);
  return { document, editor: editorFor(document, mode) };
};

const caretAt = (editor: Editor, text: string): void => {
  const start = paragraphStart(editor.state, text);
  editor.dispatch(
    editor.state.tr.setSelection(TextSelection.create(editor.state.doc, start)),
  );
};

const run = (editor: Editor, text: string, command: Command): boolean => {
  caretAt(editor, text);
  return command(editor.state, editor.dispatch);
};

const typeAt = (editor: Editor, text: string, marker: string): void => {
  caretAt(editor, text);
  typeText(editor, marker);
};

/** Save, check every reference is defined, and read the labels back. */
const savedLabels = async ({
  document,
  editor,
}: Session): Promise<string[]> => {
  const saved = await repackDocx(
    fromProseDoc(editor.state.doc, document, {
      stylesheetSource: { type: "package" },
    }),
  );
  expectEveryReferenceDefined(
    await parseDocx(saved, { preloadFonts: false, detectVariables: false }),
  );
  return (await labelsOf(saved)).map(({ text, label }) =>
    `${label} ${text}`.trim(),
  );
};

const paragraphAttrsOf = (
  editor: Editor,
  text: string,
): Record<string, unknown> => {
  const node = editor.state.doc.nodeAt(paragraphStart(editor.state, text) - 1);
  if (!node) {
    throw new Error(`no paragraph reads "${text}"`);
  }
  return node.attrs;
};

// The portable schema omits absent distances; the extension schema uses null.
// Compare only that numeric absence consistently, preserving explicit zero.
const numericIndentationForComparison = (
  attrs: Readonly<Record<string, unknown>>,
) => ({
  indentLeft: attrs["indentLeft"] ?? null,
  indentRight: attrs["indentRight"] ?? null,
  indentFirstLine: attrs["indentFirstLine"] ?? null,
});

type Gesturer = (editor: Editor, text: string) => void;

const clickNumbered: Gesturer = (editor, text) => {
  run(editor, text, toggleNumberedList);
};

const typeOne: Gesturer = (editor, text) => {
  typeAt(editor, text, "1. ");
};

describe("which list a gesture joins", () => {
  const secondList =
    "1. Alpha\n2. Beta\n\nUnrelated prose between the lists.\n\nNew list one\n\nNew list two";

  test.each([
    ["Numbered List", clickNumbered],
    ["typed 1.", typeOne],
  ] as const)(
    "%s after prose starts a new list, and the next paragraph continues it",
    async (_name, gesture) => {
      const session = await sessionOf(fromMarkdown(secondList));
      gesture(session.editor, "New list one");
      gesture(session.editor, "New list two");

      expect(await savedLabels(session)).toEqual([
        "1. Alpha",
        "2. Beta",
        "Unrelated prose between the lists.",
        "1. New list one",
        "2. New list two",
      ]);
    },
  );

  test("a paragraph directly under a list of the requested kind continues it", async () => {
    const session = await sessionOf(fromMarkdown("1. Alpha\n2. Beta\n\nGamma"));
    run(session.editor, "Gamma", toggleNumberedList);

    expect(await savedLabels(session)).toEqual([
      "1. Alpha",
      "2. Beta",
      "3. Gamma",
    ]);
  });

  test("a paragraph directly under a list of the other kind starts its own", async () => {
    const session = await sessionOf(fromMarkdown("1. Alpha\n2. Beta\n\nGamma"));
    run(session.editor, "Gamma", toggleBulletList);

    expect(await savedLabels(session)).toEqual([
      "1. Alpha",
      "2. Beta",
      "• Gamma",
    ]);
  });

  test("a typed value continues the list above when the format matches, else starts one", async () => {
    const session = await sessionOf(fromMarkdown("1. Alpha\n\nBeta\n\nGamma"));
    typeAt(session.editor, "Beta", "2. ");
    typeAt(session.editor, "Gamma", "a) ");

    expect(await savedLabels(session)).toEqual([
      "1. Alpha",
      "2. Beta",
      "a) Gamma",
    ]);
  });

  test("an ambiguous letter continues the letters above it", async () => {
    const items = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8", "P9"];
    const session = await sessionOf(fromMarkdown(items.join("\n\n")));
    for (const [index, text] of items.entries()) {
      typeAt(session.editor, text, `${String.fromCodePoint(97 + index)}. `);
    }

    expect((await savedLabels(session)).at(-1)).toBe("i. P9");
  });

  test("an ambiguous letter with no list above is a roman numeral", async () => {
    const session = await sessionOf(fromMarkdown("Intro.\n\nFirst\n\nSecond"));
    typeAt(session.editor, "First", "i. ");
    typeAt(session.editor, "Second", "ii. ");

    expect(await savedLabels(session)).toEqual([
      "Intro.",
      "i. First",
      "ii. Second",
    ]);
  });

  test("a first list takes the host's unused instance of its kind; a second list does not join it", async () => {
    const session = await sessionOf(
      hostPreparedLists(
        "First\n\nProse between.\n\nSecond\n\nPoint\n\nOther prose.\n\nMore",
      ),
    );
    run(session.editor, "First", toggleNumberedList);
    typeAt(session.editor, "Second", "1. ");
    run(session.editor, "Point", toggleBulletList);
    typeAt(session.editor, "More", "- ");

    const numIdOf = (text: string): number | undefined => {
      const node = session.editor.state.doc.nodeAt(
        paragraphStart(session.editor.state, text) - 1,
      );
      return node
        ? paragraphNumberingReferenceId(expectParagraphAttrs(node).numPr)
        : undefined;
    };
    expect(numIdOf("First")).toBe(HOST_DECIMAL_NUM_ID);
    expect(numIdOf("Second")).not.toBe(HOST_DECIMAL_NUM_ID);
    expect(numIdOf("Point")).toBe(HOST_BULLET_NUM_ID);
    expect(numIdOf("More")).not.toBe(HOST_BULLET_NUM_ID);
    expect(await savedLabels(session)).toEqual([
      "1. First",
      "Prose between.",
      "1. Second",
      "• Point",
      "Other prose.",
      "• More",
    ]);
  });

  test("a body paragraph never joins heading numbering its style supplies", async () => {
    const session = await sessionOf(styleNumberedHeadings());
    run(session.editor, TARGET, toggleNumberedList);
    typeAt(session.editor, "Payment is due in ten days.", "1. ");

    const labels = await savedLabels(session);
    expect(labels).toContain("1. Scope");
    expect(labels).toContain("2. Payment");
    expect(labels).toContain(`1. ${TARGET}`);
    expect(labels).toContain("1. Payment is due in ten days.");
  });
});

// ============================================================================
// RESTART / CONTINUE / SET VALUE
// ============================================================================

describe("restart, continue and set numbering value", () => {
  const threeItems = "1. Alpha\n2. Beta\n3. Gamma";

  for (const mode of EDITING_MODES) {
    test(`restart at 1, ${mode}`, async () => {
      const session = await sessionOf(fromMarkdown(threeItems), mode);
      expect(run(session.editor, "Beta", restartNumbering)).toBe(true);

      expect(await savedLabels(session)).toEqual([
        "1. Alpha",
        "1. Beta",
        "2. Gamma",
      ]);
    });

    test(`set numbering value, ${mode}`, async () => {
      const session = await sessionOf(fromMarkdown(threeItems), mode);
      expect(run(session.editor, "Beta", setNumberingValue(5))).toBe(true);

      expect(await savedLabels(session)).toEqual([
        "1. Alpha",
        "5. Beta",
        "6. Gamma",
      ]);
    });
  }

  for (const mode of EDITING_MODES) {
    test(`continue undoes a restart, ${mode}`, async () => {
      const session = await sessionOf(fromMarkdown(threeItems), mode);
      run(session.editor, "Beta", restartNumbering);
      expect(run(session.editor, "Beta", continueNumbering)).toBe(true);

      expect(await savedLabels(session)).toEqual([
        "1. Alpha",
        "2. Beta",
        "3. Gamma",
      ]);
    });
  }

  test("continue carries a second list on from the first", async () => {
    const session = await sessionOf(
      fromMarkdown("1. Alpha\n2. Beta\n\nProse.\n\nGamma\n\nDelta"),
    );
    run(session.editor, "Gamma", toggleNumberedList);
    run(session.editor, "Delta", toggleNumberedList);
    expect(run(session.editor, "Gamma", continueNumbering)).toBe(true);

    expect(await savedLabels(session)).toEqual([
      "1. Alpha",
      "2. Beta",
      "Prose.",
      "3. Gamma",
      "4. Delta",
    ]);
  });

  test("are not applicable outside a list, or with no earlier list to continue", async () => {
    const { editor } = await sessionOf(fromMarkdown("Plain.\n\n1. Alpha"));
    caretAt(editor, "Plain.");
    expect(restartNumbering(editor.state)).toBe(false);
    expect(setNumberingValue(3)(editor.state)).toBe(false);
    caretAt(editor, "Alpha");
    expect(continueNumbering(editor.state)).toBe(false);
    expect(restartNumbering(editor.state)).toBe(true);
  });
});

// ============================================================================
// SUGGESTING
// ============================================================================

describe("list changes while suggesting", () => {
  test("a second toggle is a further tracked change whose reject restores the original", async () => {
    const session = await sessionOf(
      fromMarkdown("1. A\n2. B\n\nPlain one\n\nPlain two"),
      "suggesting",
    );
    const { editor } = session;
    expect(run(editor, "Plain one", toggleBulletList)).toBe(true);
    expect(run(editor, "Plain one", toggleNumberedList)).toBe(true);

    const changes = paragraphAttrsOf(editor, "Plain one")["_propertyChanges"];
    expect(Array.isArray(changes) ? changes : []).toHaveLength(1);
    expect(paragraphAttrsOf(editor, "Plain one")["listIsBullet"]).toBeNull();
    // Directly under the numbered list, so it continues it.
    expect(await savedLabels(session)).toContain("3. Plain one");

    rejectAllChanges()(editor.state, editor.dispatch);
    expect(paragraphAttrsOf(editor, "Plain one")["numPr"]).toBeNull();
    expect(
      paragraphAttrsOf(editor, "Plain one")["_propertyChanges"],
    ).toBeNull();
    expect(await savedLabels(session)).toContain("Plain one");
  });

  test("another author's pending change keeps its author and still restores the original", async () => {
    const session = await sessionOf(fromMarkdown("Plain one"), "suggesting");
    const { editor } = session;
    const pos = paragraphStart(editor.state, "Plain one") - 1;
    editor.dispatch(
      editor.state.tr.setNodeAttribute(pos, "_propertyChanges", [
        {
          type: "paragraphPropertyChange",
          info: { id: 900, author: "Alice", date: "2026-01-01T00:00:00Z" },
          previousFormatting: {},
        },
      ]),
    );
    run(editor, "Plain one", toggleBulletList);
    run(editor, "Plain one", toggleBulletList);

    const changes = paragraphAttrsOf(editor, "Plain one")["_propertyChanges"];
    expect(
      Array.isArray(changes) ? changes.map(({ info }) => info.author) : [],
    ).toEqual(["Alice"]);
  });

  test("toggling a list off leaves the plain paragraphs of the selection untouched", async () => {
    const session = await sessionOf(
      fromMarkdown("1. Alpha\n\nPlain"),
      "suggesting",
    );
    const { editor } = session;
    const from = paragraphStart(editor.state, "Alpha");
    const to = paragraphStart(editor.state, "Plain") + 2;
    editor.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, from, to),
      ),
    );
    expect(toggleNumberedList(editor.state, editor.dispatch)).toBe(true);

    expect(paragraphAttrsOf(editor, "Alpha")["numPr"]).toBeNull();
    expect(paragraphAttrsOf(editor, "Plain")["_propertyChanges"]).toBeNull();
  });

  for (const mode of EDITING_MODES) {
    for (const [kind, toggle] of [
      ["bullet", toggleBulletList],
      ["numbered", toggleNumberedList],
    ] as const) {
      for (const source of ["direct", "style"] as const) {
        for (const indentation of [
          undefined,
          { indentLeft: 0, indentFirstLine: 0 },
          { indentLeft: 480, indentRight: 240, indentFirstLine: 120 },
          { indentLeft: 480, indentFirstLine: -120, hangingIndent: true },
        ]) {
          test(`two ${kind} toggles preserve indentation ${source} ${JSON.stringify(indentation)}, ${mode}`, async () => {
            const model = fromMarkdown(TARGET);
            const paragraph = targetParagraph(model);
            if (source === "direct") {
              paragraph.formatting = finalizeParagraphFormatting({
                ...paragraph.formatting,
                ...indentation,
              });
            } else {
              model.package.styles = {
                ...model.package.styles,
                styles: [
                  ...(model.package.styles?.styles ?? []),
                  {
                    styleId: "ToggleBaseline",
                    type: "paragraph",
                    pPr: indentation,
                  },
                ],
              };
              paragraph.formatting = {
                ...paragraph.formatting,
                styleId: "ToggleBaseline",
              };
            }
            const session = await sessionOf(model, mode);
            const { editor, document } = session;
            const before = paragraphAttrsOf(editor, TARGET);
            const originalIndentation = paragraphIndentationFromFormatting(
              targetParagraph(document).formatting,
            );

            const clearedMarginZero =
              source === "direct" &&
              indentation?.indentLeft === 0 &&
              indentation?.indentFirstLine === 0;

            expect(run(editor, TARGET, toggle)).toBe(true);
            expect(run(editor, TARGET, toggle)).toBe(true);

            const after = paragraphAttrsOf(editor, TARGET);
            expect(after["numPr"]).toBeNull();
            if (clearedMarginZero) {
              expect(after["indentLeft"]).toBeNull();
              expect(after["indentFirstLine"]).toBeNull();
              expect(after["hangingIndent"]).toBe(false);
              if (mode === "editing") {
                expect(after["_propertyChanges"]).toBeNull();
              } else {
                expect(after["_propertyChanges"]).not.toBeNull();
              }
              return;
            }
            expect(after["_propertyChanges"]).toBeNull();
            for (const key of [
              "indentLeft",
              "indentRight",
              "indentFirstLine",
              "hangingIndent",
            ]) {
              expect(after[key]).toEqual(before[key]);
            }
            const savedModel = fromProseDoc(editor.state.doc, document, {
              stylesheetSource: { type: "package" },
            });
            expect(
              paragraphIndentationFromFormatting(
                targetParagraph(savedModel).formatting,
              ),
            ).toEqual(originalIndentation);
            const reopened = await parseDocx(await repackDocx(savedModel), {
              preloadFonts: false,
              detectVariables: false,
            });
            expect(
              paragraphIndentationFromFormatting(
                targetParagraph(reopened).formatting,
              ),
            ).toEqual(originalIndentation);
            const reopenedNode = toProseDoc(reopened, {
              styles: reopened.package.styles,
              theme: reopened.package.theme,
            }).firstChild;
            if (reopenedNode === null)
              throw new TypeError("Reopened toggle fixture lost paragraph.");
            const reopenedAttrs = expectParagraphAttrs(reopenedNode);
            expect(numericIndentationForComparison(reopenedAttrs)).toEqual(
              numericIndentationForComparison(before),
            );
            expect(reopenedAttrs.hangingIndent).toEqual(
              before["hangingIndent"],
            );
          });
        }
      }
    }
  }

  test(
    "toggle-on then toggle-off preserves authored indentation without tracking a net change",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.integer({ min: 100, max: 10_000 }),
          async (base) => {
            for (const kind of TOGGLE_BACK_KINDS) {
              for (const formatting of TOGGLE_BACK_FORMATTING) {
                const model = hostPreparedLists(
                  "Intro paragraph.\n\nTarget paragraph\n\nTail.",
                );
                const numbering = model.package.numbering;
                if (!numbering)
                  throw new Error("host list definitions must be present");
                const abstractNumId = kind === "bullet" ? 901 : 900;
                const abstract = numbering.abstractNums.find(
                  ({ abstractNumId: id }) => id === abstractNumId,
                );
                const level = abstract?.levels.find(({ ilvl }) => ilvl === 0);
                if (!level)
                  throw new Error("host list level zero must be present");
                level.pPr = {
                  indentLeft: base + 100,
                  indentFirstLine: -(base + 110),
                  hangingIndent: true,
                };

                const target = targetParagraph(model);
                if (formatting === "direct-zero") {
                  target.formatting = {
                    ...target.formatting,
                    indentLeft: 0,
                    indentFirstLine: 0,
                  };
                } else if (formatting === "direct") {
                  target.formatting = {
                    ...target.formatting,
                    indentLeft: base + 200,
                    indentFirstLine: base + 210,
                  };
                } else if (formatting === "styled") {
                  const styles = model.package.styles;
                  if (!styles)
                    throw new Error("Markdown styles must be present");
                  model.package.styles = {
                    ...styles,
                    styles: [
                      ...styles.styles,
                      {
                        type: "paragraph",
                        styleId: "ToggleIndent",
                        pPr: {
                          indentLeft: base + 300,
                          indentFirstLine: base + 310,
                        },
                      },
                    ],
                  };
                  target.formatting = {
                    ...target.formatting,
                    styleId: "ToggleIndent",
                  };
                }

                const session = await sessionOf(model, "suggesting");
                const { editor } = session;
                const beforeAttrs = paragraphAttrsOf(
                  editor,
                  "Target paragraph",
                );
                const toggle =
                  kind === "bullet" ? toggleBulletList : toggleNumberedList;
                expect(run(editor, "Target paragraph", toggle)).toBe(true);
                expect(run(editor, "Target paragraph", toggle)).toBe(true);

                expect(
                  paragraphAttrsOf(editor, "Target paragraph")["numPr"],
                ).toBeNull();
                if (formatting === "direct-zero") {
                  // Toggling a plain list on clears explicit margin-zero w:ind
                  // so the list level's indentation applies rather than being
                  // overridden by left=0/firstLine=0.
                  expect(
                    paragraphAttrsOf(editor, "Target paragraph")["indentLeft"],
                  ).toBeNull();
                  expect(
                    paragraphAttrsOf(editor, "Target paragraph")[
                      "indentFirstLine"
                    ],
                  ).toBeNull();
                  continue;
                }
                expect(
                  paragraphAttrsOf(editor, "Target paragraph")[
                    "_propertyChanges"
                  ],
                ).toBeNull();
                expect(
                  paragraphAttrsOf(editor, "Target paragraph")["indentLeft"],
                ).toBe(beforeAttrs["indentLeft"]);

                const saved = fromProseDoc(editor.state.doc, session.document, {
                  stylesheetSource: { type: "package" },
                });
                const reopened = await parseDocx(await repackDocx(saved), {
                  preloadFonts: false,
                  detectVariables: false,
                });
                const paragraph = targetParagraph(reopened);
                expect(paragraph.propertyChanges).toBeUndefined();
                expect(
                  paragraphNumberingReferenceId(paragraph.formatting?.numPr),
                ).toBeUndefined();
                const authored =
                  paragraphFormattingWithAuthoredIndentation(paragraph);
                expect(authored?.indentLeft).toBe(
                  target.formatting?.indentLeft,
                );
                expect(authored?.indentFirstLine).toBe(
                  target.formatting?.indentFirstLine,
                );
                const reopenedAttrs = expectParagraphAttrs(
                  toProseDoc(reopened, {
                    styles: reopened.package.styles,
                    theme: reopened.package.theme,
                  }).child(1),
                );
                // Node schemas use null or undefined for an absent effective value.
                expect(reopenedAttrs.indentLeft ?? undefined).toBe(
                  beforeAttrs["indentLeft"] ?? undefined,
                );
                expect(reopenedAttrs.indentFirstLine ?? undefined).toBe(
                  beforeAttrs["indentFirstLine"] ?? undefined,
                );
                expect(reopenedAttrs.hangingIndent ?? false).toBe(
                  beforeAttrs["hangingIndent"] ?? false,
                );
              }
            }
          },
        ),
        {
          numRuns: 8,
          id: "toggle-on then toggle-off preserves authored indentation without tracking a net change",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("a typed marker becomes a list and leaves no typing behind", async () => {
    const session = await sessionOf(fromMarkdown("Plain two"), "suggesting");
    typeAt(session.editor, "Plain two", "1. ");

    expect(await savedLabels(session)).toEqual(["1. Plain two"]);
  });
});

// ============================================================================
// AUTOFORMAT: UNDO, AND WHAT STAYS TEXT
// ============================================================================

const pressBackspace = (editor: Editor): boolean => {
  const event = {
    type: "keydown",
    key: "Backspace",
    keyCode: 8,
    altKey: false,
    ctrlKey: false,
    metaKey: false,
    shiftKey: false,
    // SAFETY: the key handlers read only these fields.
  } as unknown as KeyboardEvent;
  return editor.state.plugins.some((plugin) =>
    // SAFETY: the stand-in view carries the state and dispatch the handlers read.
    Boolean(plugin.props.handleKeyDown?.call(plugin, editor as never, event)),
  );
};

describe("list autoformat", () => {
  for (const mode of EDITING_MODES) {
    test(`Backspace right after the conversion puts the marker back, ${mode}`, async () => {
      const { editor } = await sessionOf(fromMarkdown("Plain"), mode);
      typeAt(editor, "Plain", "1. ");
      expect(editor.state.doc.firstChild?.attrs["numPr"]).not.toBeNull();

      expect(pressBackspace(editor)).toBe(true);
      expect(editor.state.doc.firstChild?.textContent).toBe("1. Plain");
      expect(editor.state.doc.firstChild?.attrs["numPr"]).toBeNull();
    });
  }

  test.each([
    ["a four-digit number", "2024. "],
    ["zero", "0. "],
    ["an abbreviation", "No. "],
    ["mixed case", "Ab. "],
    ["a word spelled in roman digits", "mix. "],
    ["a large roman numeral", "cm. "],
    ["a malformed roman numeral", "iiii. "],
    ["a dotted number", "1.1. "],
  ])("%s stays text", async (_name, marker) => {
    const { editor } = await sessionOf(fromMarkdown("Plain"));
    typeAt(editor, "Plain", marker);

    expect(editor.state.doc.firstChild?.textContent).toBe(`${marker}Plain`);
    expect(editor.state.doc.firstChild?.attrs["numPr"]).toBeNull();
  });

  test("a marker typed mid-paragraph stays text", async () => {
    const { editor } = await sessionOf(fromMarkdown("See clause"));
    const end =
      paragraphStart(editor.state, "See clause") + "See clause".length;
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, end)),
    );
    typeText(editor, " 1. ");

    expect(editor.state.doc.firstChild?.textContent).toBe("See clause 1. ");
    expect(editor.state.doc.firstChild?.attrs["numPr"]).toBeNull();
  });
});
