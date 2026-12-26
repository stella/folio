import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { applyIndentStep } from "../prosemirror/commands/indentStep";
import {
  INDENT_STEP_TWIPS,
  type IndentStepDirection,
} from "../prosemirror/paragraphIndentStep";
import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";
import type { Document, ParagraphFormatting } from "../types/document";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const DEEPEST_LEVEL = 8;

/** One paragraph with `formatting`, and a nine-level list it can refer to. */
const source = (formatting: ParagraphFormatting): Document => ({
  package: {
    numbering: {
      abstractNums: [
        {
          abstractNumId: 1,
          multiLevelType: "hybridMultilevel",
          levels: Array.from({ length: DEEPEST_LEVEL + 1 }, (_, ilvl) => ({
            ilvl,
            start: 1,
            numFmt: "decimal" as const,
            lvlText: `%${ilvl + 1}.`,
          })),
        },
      ],
      nums: [{ numId: 1, abstractNumId: 1 }],
    },
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "12345678",
          formatting,
          content: [{ type: "run", content: [{ type: "text", text: "Text" }] }],
        },
      ],
    },
  },
});

const listItem = (ilvl: number): ParagraphFormatting => ({
  numPr: paragraphNumberingReference({ numId: 1, ilvl }),
});

/** Step the indent in a canonical editor; read it from the session's document. */
const stepped = (
  formatting: ParagraphFormatting,
  direction: IndentStepDirection,
) => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const documentSource = source(formatting);
  const refused: CanonicalRefusalGround[] = [];
  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => documentSource,
    getStyles: () => null,
    getEmbeddedFontFamilyMap: () => undefined,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: () => false,
    getDocumentIdentity: () => "indent-fixture",
    getDocumentContext: () => documentSource,
    onTransaction: () => undefined,
    onCanonicalCompositionLayout: () => undefined,
    onSelectionChange: () => undefined,
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => undefined,
    onEditorViewReady: () => undefined,
    onEditorViewDestroy: () => undefined,
    onRemoteSelectionsChange: () => undefined,
    onSessionRefusal: (_message, ground) => refused.push(ground),
  } satisfies HiddenEditorManagerDeps);
  try {
    manager.ensureView();
    const view = manager.getView() ?? panic("The canonical view did not mount");
    const changed = applyIndentStep(view, direction);
    const [paragraph] =
      manager.api.getCanonicalDocument()?.package.document.content ?? [];
    if (paragraph?.type !== "paragraph") return panic("Expected a paragraph");
    const { indentLeft, numPr } = paragraph.formatting ?? {};
    return {
      changed,
      indentLeft: indentLeft ?? null,
      level: numPr?.kind === "reference" ? numPr.ilvl : null,
      canUndo: manager.api.canUndo(),
      refused,
    };
  } finally {
    manager.destroyView();
    host.remove();
    releaseDom();
  }
};

describe("Increase and Decrease Indent in a canonical session", () => {
  test("outside a list, they step the paragraph's left indent", () => {
    expect(stepped({}, "increase")).toEqual({
      changed: true,
      indentLeft: INDENT_STEP_TWIPS,
      level: null,
      canUndo: true,
      refused: [],
    });
    expect(
      stepped({ indentLeft: 2 * INDENT_STEP_TWIPS }, "decrease"),
    ).toMatchObject({ changed: true, indentLeft: INDENT_STEP_TWIPS });
  });

  test("in a list, they change the level", () => {
    expect(stepped(listItem(1), "increase")).toMatchObject({
      changed: true,
      level: 2,
    });
    expect(stepped(listItem(1), "decrease")).toMatchObject({
      changed: true,
      level: 0,
    });
  });

  test("a list item at the deepest level takes no paragraph indent instead", () => {
    expect(stepped(listItem(DEEPEST_LEVEL), "increase")).toEqual({
      changed: false,
      indentLeft: null,
      level: DEEPEST_LEVEL,
      canUndo: false,
      refused: [],
    });
  });
});
