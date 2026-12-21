import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { canonicalSnapshotId } from "../canonical/canonicalRoomBase";
import { parseFieldType } from "../docx/fieldParser";
import { createDocx } from "../docx/rezip";
import { DEFAULT_FIELD_CLOCK } from "../fields/fieldClock";
import type {
  ComplexField,
  Document,
  Paragraph,
  ParagraphContent,
  SimpleField,
  Table,
} from "../types/document";
import { readModel } from "../types/documentModel";
import { settle } from "./__tests__/canonicalRoomPeers";
import type { CanonicalRoomCollaboration } from "./canonicalRoomEditor";
import {
  type CanonicalMemoryRoom,
  createCanonicalMemoryRoom,
} from "./canonicalRoomTransport";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

const simpleField = (
  instruction: string,
  displayText: string,
  options: { locked?: boolean; lang?: string } = {},
): SimpleField => ({
  type: "simpleField",
  instruction,
  fieldType: parseFieldType(instruction),
  ...(options.locked !== undefined ? { fldLock: options.locked } : {}),
  content: [
    {
      type: "run",
      ...(options.lang !== undefined
        ? { formatting: { language: { val: options.lang } } }
        : {}),
      content: [{ type: "text", text: displayText }],
    },
  ],
});

const para = (
  paraId: string,
  content: ParagraphContent[],
  formatting?: Paragraph["formatting"],
): Paragraph => ({
  type: "paragraph",
  paraId,
  ...(formatting !== undefined ? { formatting } : {}),
  content,
});

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const fixedNow = new Date("2026-06-15T14:30:00.000Z");

type MountOptions = {
  document: Document;
  readOnly?: boolean;
  editingMode?: "editing" | "suggesting";
  suggestionAuthor?: string;
  canonicalRoom?: CanonicalRoomCollaboration;
  now?: Date;
};

const mount = ({
  document: doc,
  readOnly = false,
  editingMode = "editing",
  suggestionAuthor = "Reviewer",
  canonicalRoom,
  now = fixedNow,
}: MountOptions) => {
  const releaseDom = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const refusals: string[] = [];
  let readOnlyAttempts = 0;
  let onEdit: (() => void) | undefined;

  const manager = createHiddenEditorManager({
    getHost: () => host,
    getDocument: () => doc,
    getDocumentContext: () => doc,
    getDocumentIdentity: () => "update-fields-test",
    getStyles: () => doc.package.styles ?? null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: () => readOnly,
    getEditingMode: () => editingMode,
    getSuggestionAuthor: () => suggestionAuthor,
    getCanonicalRoom: () => canonicalRoom,
    getFieldClock: () => ({ ...DEFAULT_FIELD_CLOCK, instant: now }),
    onTransaction: ({ docChanged }) => {
      if (docChanged) onEdit?.();
    },
    onCanonicalCompositionLayout: () => {},
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => {},
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => {
      readOnlyAttempts += 1;
    },
    onEditorViewReady: () => {},
    onEditorViewDestroy: () => {},
    onRemoteSelectionsChange: () => {},
    onSessionRefusal: (message) => refusals.push(message),
  } satisfies HiddenEditorManagerDeps);

  manager.ensureView();
  const view = manager.getView() ?? panic("Expected mounted editor");

  const fieldTexts = (): string[] => {
    const texts: string[] = [];
    view.state.doc.descendants((node) => {
      if (node.type.name === "field") {
        texts.push(String(node.attrs["displayText"]));
      }
      return true;
    });
    return texts;
  };

  const canonicalDocument = (): Document => {
    const model = manager.readCanonicalDocument();
    if (!model) panic("Expected canonical document");
    return readModel(model);
  };

  const pressF9 = async (): Promise<boolean> => {
    const edited = new Promise<void>((resolve) => {
      onEdit = resolve;
    });
    const event = new KeyboardEvent("keydown", {
      key: "F9",
      code: "F9",
      cancelable: true,
    });
    const handled = view.someProp("handleKeyDown", (fn) => fn(view, event));
    if (!handled || !event.defaultPrevented) return false;
    await edited;
    onEdit = undefined;
    return true;
  };

  return {
    api: manager.api,
    view,
    refusals,
    readOnlyAttempts: () => readOnlyAttempts,
    fieldTexts,
    canonicalDocument,
    pressF9,
    destroy: () => {
      manager.destroyView();
      host.remove();
      releaseDom();
    },
  };
};

describe("Update Fields command (F9)", () => {
  test("recomputes table formula =SUM(ABOVE) after editing a cell and triggers via F9", async () => {
    const table: Table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para("10000001", [run("Item")])] },
            { type: "tableCell", content: [para("10000002", [run("Price")])] },
          ],
        },
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para("10000003", [run("A")])] },
            { type: "tableCell", content: [para("10000004", [run("10")])] },
          ],
        },
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para("10000005", [run("B")])] },
            { type: "tableCell", content: [para("10000006", [run("25")])] },
          ],
        },
        {
          type: "tableRow",
          cells: [
            { type: "tableCell", content: [para("10000007", [run("Total")])] },
            {
              type: "tableCell",
              content: [
                para("10000008", [
                  simpleField('=SUM(ABOVE) \\# "$#,##0.00"', "$0.00"),
                ]),
              ],
            },
          ],
        },
      ],
    };

    const doc: Document = {
      package: {
        document: {
          content: [table],
        },
      },
    };

    const editor = mount({ document: doc });
    try {
      expect(editor.fieldTexts()).toEqual(["$0.00"]);
      // Press F9 to recompute table total.
      expect(await editor.pressF9()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["$35.00"]);

      // Edit cell "25" -> "40" using ProseMirror text input.
      let cell25Pos = -1;
      editor.view.state.doc.descendants((node, pos) => {
        if (node.isText && node.text === "25") {
          cell25Pos = pos;
          return false;
        }
        return true;
      });
      expect(cell25Pos).toBeGreaterThan(0);
      editor.api.setSelection(cell25Pos, cell25Pos + 2);
      editor.view.dom.dispatchEvent(
        new InputEvent("beforeinput", {
          inputType: "insertText",
          data: "40",
          cancelable: true,
          bubbles: true,
        }),
      );
      expect(editor.view.state.doc.textBetween(cell25Pos, cell25Pos + 2)).toBe(
        "40",
      );
      expect(editor.refusals).toEqual([]);

      // Re-run updateFields() and verify new sum 10 + 40 = $50.00.
      expect(await editor.api.updateFields()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["$50.00"]);
    } finally {
      editor.destroy();
    }
  });

  test("addresses merged and omitted table columns in both directional and A1 formulas", async () => {
    const table: Table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              formatting: { gridSpan: 2 },
              content: [para("10000010", [run("5")])],
            },
            {
              type: "tableCell",
              content: [
                {
                  type: "blockSdt",
                  properties: { sdtType: "richText", id: 12 },
                  content: [para("10000011", [run("8")])],
                },
              ],
            },
          ],
        },
        {
          type: "tableRow",
          formatting: { gridBefore: 2 },
          cells: [
            {
              type: "tableCell",
              content: [
                para("10000012", [
                  simpleField("=SUM(ABOVE)", "?"),
                  simpleField("=SUM(A1:C1)", "?"),
                ]),
              ],
            },
          ],
        },
      ],
    };
    const editor = mount({
      document: { package: { document: { content: [table] } } },
    });
    try {
      expect(await editor.api.updateFields()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["8", "13"]);
      expect(await editor.api.updateFields()).toBe(false);
    } finally {
      editor.destroy();
    }
  });

  test("recomputes PAGEREF \\p localized by field language and after target moves to another page", async () => {
    const docSamePage: Document = {
      package: {
        document: {
          content: [
            para("20000001", [
              simpleField("PAGEREF target \\p", "stale", { lang: "de-DE" }),
            ]),
            para("20000002", [
              { type: "bookmarkStart", id: 1, name: "target" },
              run("Target section"),
              { type: "bookmarkEnd", id: 1 },
            ]),
            para("20000003", [
              simpleField("PAGEREF target \\p", "stale", { lang: "de-DE" }),
            ]),
          ],
        },
      },
    };

    const editor1 = mount({ document: docSamePage });
    try {
      expect(await editor1.api.updateFields()).toBe(true);
      // First field is above target -> "unten" (below); third field is below target -> "oben" (above).
      expect(editor1.fieldTexts()).toEqual(["unten", "oben"]);
    } finally {
      editor1.destroy();
    }

    // Target moved onto page 2 via hard page break: PAGEREF \p shows localized "on page 2".
    const docMovedPage: Document = {
      package: {
        document: {
          content: [
            para("20000011", [
              simpleField("PAGEREF target \\p", "unten", { lang: "de-DE" }),
              run(" / "),
              simpleField("PAGEREF target \\p", "below", { lang: "fr-FR" }),
            ]),
            para("20000012", [
              {
                type: "run",
                content: [{ type: "break", breakType: "page" }],
              },
            ]),
            para("20000013", [
              { type: "bookmarkStart", id: 1, name: "target" },
              run("Moved target"),
              { type: "bookmarkEnd", id: 1 },
            ]),
          ],
        },
      },
    };

    const editor2 = mount({ document: docMovedPage });
    try {
      expect(await editor2.api.updateFields()).toBe(true);
      expect(editor2.fieldTexts()).toEqual(["auf Seite 2", "page 2"]);
    } finally {
      editor2.destroy();
    }
  });

  test("recomputes IF, COMPARE, nested fields, SEQ, REF, STYLEREF, DOCPROPERTY, DOCVARIABLE, counts, and dates", async () => {
    const nestedIfField: ComplexField = {
      type: "complexField",
      instruction: 'IF  = "Final" "Approved" "Draft"',
      fieldType: "IF",
      fieldCode: [
        { type: "run", content: [{ type: "instrText", text: "IF " }] },
        {
          type: "run",
          content: [{ type: "fieldChar", charType: "begin" }],
        },
        {
          type: "run",
          content: [{ type: "instrText", text: "DOCPROPERTY Status" }],
        },
        {
          type: "run",
          content: [{ type: "fieldChar", charType: "separate" }],
        },
        { type: "run", content: [{ type: "text", text: "Old" }] },
        {
          type: "run",
          content: [{ type: "fieldChar", charType: "end" }],
        },
        {
          type: "run",
          content: [
            { type: "instrText", text: ' = "Final" "Approved" "Draft"' },
          ],
        },
      ],
      fieldResult: [
        { type: "run", content: [{ type: "text", text: "Draft" }] },
      ],
    };

    const doc: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "Heading1",
              name: "Heading 1",
              type: "paragraph",
            },
          ],
        },
        settings: {
          defaultTabStop: 720,
          docVars: {
            ClientCode: "ACME-42",
          },
        },
        properties: {
          title: "Master Services Agreement",
          creator: "Jane Doe",
          company: "Stella Legal",
          custom: {
            Status: "Final",
          },
        },
        document: {
          content: [
            para("30000001", [run("Introduction")], { styleId: "Heading1" }),
            para("30000002", [
              { type: "bookmarkStart", id: 1, name: "fig1" },
              run("Figure "),
              simpleField("SEQ Figure", "0"),
              { type: "bookmarkEnd", id: 1 },
            ]),
            para("30000003", [
              simpleField("REF fig1", "Figure 0"),
              run(" | "),
              simpleField('STYLEREF "Heading 1"', "Old Heading"),
              run(" | "),
              simpleField("DOCPROPERTY Title", "Untitled"),
              run(" | "),
              simpleField("DOCPROPERTY Company", "None"),
              run(" | "),
              simpleField("DOCVARIABLE ClientCode", "UNKNOWN"),
              run(" | "),
              nestedIfField,
              run(" | "),
              simpleField("COMPARE 5 > 2", "0"),
              run(" | "),
              simpleField('DATE \\@ "yyyy-MM-dd"', "2000-01-01"),
              run(" | "),
              simpleField("NUMPAGES", "99"),
            ]),
          ],
        },
      },
    };

    const editor = mount({ document: doc });
    try {
      expect(await editor.api.updateFields()).toBe(true);
      expect(editor.fieldTexts()).toEqual([
        "1",
        "Figure 1",
        "Introduction",
        "Master Services Agreement",
        "Stella Legal",
        "ACME-42",
        "Approved",
        "1",
        "2026-06-15",
        "1",
      ]);
    } finally {
      editor.destroy();
    }
  });

  test("a nested calculation uses inner results in place of their cached text", async () => {
    const field: ComplexField = {
      type: "complexField",
      instruction: 'IF  = 2 "Yes" "No"',
      fieldType: "IF",
      fieldCode: [
        {
          type: "run",
          content: [
            { type: "instrText", text: "IF " },
            { type: "fieldChar", charType: "begin" },
            { type: "instrText", text: "= 1 + " },
            { type: "fieldChar", charType: "begin" },
            { type: "instrText", text: "= 1" },
            { type: "fieldChar", charType: "separate" },
            { type: "text", text: "7" },
            { type: "fieldChar", charType: "end" },
            { type: "fieldChar", charType: "separate" },
            { type: "text", text: "8" },
            { type: "fieldChar", charType: "end" },
            { type: "instrText", text: ' = 2 "Yes" "No"' },
          ],
        },
      ],
      fieldResult: [{ type: "run", content: [{ type: "text", text: "No" }] }],
    };
    const editor = mount({
      document: {
        package: { document: { content: [para("31000001", [field])] } },
      },
    });
    try {
      expect(await editor.api.updateFields()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["Yes"]);
      expect(await editor.api.updateFields()).toBe(false);
    } finally {
      editor.destroy();
    }
  });

  test("a pending update cannot publish after its editor closes", async () => {
    const editor = mount({
      document: {
        package: {
          document: {
            content: [para("31000002", [simpleField("COMPARE 3 = 3", "0")])],
          },
        },
      },
    });
    const pending = editor.api.updateFields();
    editor.destroy();
    expect(await pending).toBe(false);
  });

  test("preserves locked fields and undoes/redoes all updates in a single step", async () => {
    const doc: Document = {
      package: {
        settings: {
          defaultTabStop: 720,
          docVars: { A: "UpdatedA", B: "UpdatedB" },
        },
        document: {
          content: [
            para("40000001", [
              simpleField("DOCVARIABLE A", "OldA"),
              run(" "),
              simpleField("DOCVARIABLE B", "LockedB", { locked: true }),
            ]),
            para("40000002", [simpleField("DOCVARIABLE B", "OldB")]),
          ],
        },
      },
    };

    const editor = mount({ document: doc });
    try {
      expect(await editor.api.updateFields()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["UpdatedA", "LockedB", "UpdatedB"]);

      // Calling updateFields again when nothing changed returns false.
      expect(await editor.api.updateFields()).toBe(false);

      // Single undo step restores BOTH paragraphs' unlocked fields together.
      expect(editor.api.undo()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["OldA", "LockedB", "OldB"]);

      // Single redo step reapplies BOTH paragraphs' unlocked fields together.
      expect(editor.api.redo()).toBe(true);
      expect(editor.fieldTexts()).toEqual(["UpdatedA", "LockedB", "UpdatedB"]);
    } finally {
      editor.destroy();
    }
  });

  test("records field updates as tracked revisions in suggesting mode", async () => {
    const doc: Document = {
      package: {
        settings: {
          defaultTabStop: 720,
          docVars: { Rate: "15%" },
        },
        document: {
          content: [para("50000001", [simpleField("DOCVARIABLE Rate", "10%")])],
        },
      },
    };

    const editor = mount({
      document: doc,
      editingMode: "suggesting",
      suggestionAuthor: "Counsel",
    });
    try {
      expect(await editor.api.updateFields()).toBe(true);
      const updated = editor.canonicalDocument();
      const firstPara = updated.package.document.content.at(0);
      expect(firstPara?.type).toBe("paragraph");
      if (firstPara?.type !== "paragraph") return;

      const del = firstPara.content.find((item) => item.type === "deletion");
      const ins = firstPara.content.find((item) => item.type === "insertion");
      expect(del?.type).toBe("deletion");
      expect(ins?.type).toBe("insertion");
      if (del?.type === "deletion" && ins?.type === "insertion") {
        expect(del.info.author).toBe("Counsel");
        expect(ins.info.author).toBe("Counsel");
        const oldField = del.content.at(0);
        const newField = ins.content.at(0);
        expect(oldField?.type).toBe("simpleField");
        expect(newField?.type).toBe("simpleField");
      }

      // Single undo reverts the tracked field update.
      expect(editor.api.undo()).toBe(true);
      const reverted = editor.canonicalDocument();
      const revertedPara = reverted.package.document.content.at(0);
      if (revertedPara?.type === "paragraph") {
        expect(
          revertedPara.content.some(
            (item) => item.type === "deletion" || item.type === "insertion",
          ),
        ).toBe(false);
      }
      expect(editor.fieldTexts()).toEqual(["10%"]);
    } finally {
      editor.destroy();
    }
  });

  test("respects readOnly and documentProtection settings", async () => {
    const makeDoc = (
      protection?: NonNullable<
        Document["package"]["settings"]
      >["documentProtection"],
    ): Document => ({
      package: {
        settings: {
          defaultTabStop: 720,
          docVars: { Key: "NewVal" },
          ...(protection !== undefined
            ? { documentProtection: protection }
            : {}),
        },
        document: {
          content: [
            para("60000001", [simpleField("DOCVARIABLE Key", "OldVal")]),
          ],
        },
      },
    });

    // 1. Runtime readOnly blocks updateFields.
    const roEditor = mount({ document: makeDoc(), readOnly: true });
    try {
      expect(await roEditor.api.updateFields()).toBe(false);
      expect(roEditor.readOnlyAttempts()).toBe(1);
      expect(roEditor.fieldTexts()).toEqual(["OldVal"]);
    } finally {
      roEditor.destroy();
    }

    // 2. Enforced documentProtection edit="readOnly" blocks updateFields.
    const protectedEditor = mount({
      document: makeDoc({ edit: "readOnly", enforcement: true }),
    });
    try {
      expect(await protectedEditor.api.updateFields()).toBe(false);
      expect(protectedEditor.refusals.length).toBe(1);
      expect(protectedEditor.fieldTexts()).toEqual(["OldVal"]);
    } finally {
      protectedEditor.destroy();
    }

    // 3. Enforced documentProtection edit="trackedChanges" forces tracked updates even in editing mode.
    const trackedProtectedEditor = mount({
      document: makeDoc({ edit: "trackedChanges", enforcement: true }),
      editingMode: "editing",
      suggestionAuthor: "Auditor",
    });
    try {
      expect(await trackedProtectedEditor.api.updateFields()).toBe(true);
      const updated = trackedProtectedEditor.canonicalDocument();
      const p = updated.package.document.content.at(0);
      expect(p?.type).toBe("paragraph");
      if (p?.type === "paragraph") {
        expect(p.content.some((i) => i.type === "deletion")).toBe(true);
        expect(p.content.some((i) => i.type === "insertion")).toBe(true);
      }
    } finally {
      trackedProtectedEditor.destroy();
    }
  });

  test("converges field updates cleanly between two peers in a canonical room", async () => {
    const seedDoc: Document = {
      package: {
        readerCaptures: NO_READER_CAPTURES,
        settings: {
          defaultTabStop: 720,
          docVars: { Project: "Apollo" },
        },
        document: {
          content: [
            para("70000001", [
              simpleField("DOCVARIABLE Project", "Legacy"),
              run(" "),
              simpleField("COMPARE 3 = 3", "0"),
            ]),
          ],
        },
      },
    };
    const bytes = new Uint8Array(await createDocx(seedDoc));
    const snapshot = await canonicalSnapshotId(bytes);
    let memoryRoom: CanonicalMemoryRoom | undefined;

    const makeRoomCollab = (actor: string): CanonicalRoomCollaboration => ({
      snapshot,
      actor,
      user: { name: actor, color: "#3b82f6" },
      connect: (base) => {
        memoryRoom ??= createCanonicalMemoryRoom({
          document: base.document,
          snapshot: base.snapshot,
        });
        const connection = memoryRoom.connect();
        return Object.assign(connection, { close: connection.disconnect });
      },
    });

    const peerA = mount({
      document: structuredClone(seedDoc),
      canonicalRoom: makeRoomCollab("peer-a"),
    });
    const peerB = mount({
      document: structuredClone(seedDoc),
      canonicalRoom: makeRoomCollab("peer-b"),
    });
    try {
      await settle();
      expect(await peerA.api.updateFields()).toBe(true);
      await settle();

      expect(peerA.fieldTexts()).toEqual(["Apollo", "1"]);
      expect(peerB.fieldTexts()).toEqual(["Apollo", "1"]);
    } finally {
      peerA.destroy();
      peerB.destroy();
    }
  });
});
