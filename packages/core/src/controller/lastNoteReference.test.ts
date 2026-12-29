import { panic } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import {
  createClient,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type SequencedBatch,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { createCanonicalEditorHarness } from "../../../../test/canonicalEditorHarness";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { ensureParaIds } from "../docx/ensureParaIds";
import { schema } from "../prosemirror/schema";
import { readModel } from "../types/documentModel";

const kinds = ["footnote", "endnote"] as const;
type Kind = (typeof kinds)[number];
const by = 'w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const p = (inner: string) => `<w:p>${inner}</w:p>`;
const ref = (kind: Kind) => `<w:r><w:${kind}Reference w:id="7"/></w:r>`;
const separators = (kind: Kind) =>
  `<w:${kind} w:id="-1" w:type="separator">${p("<w:r><w:separator/></w:r>")}</w:${kind}>` +
  `<w:${kind} w:id="0" w:type="continuationSeparator">${p("<w:r><w:continuationSeparator/></w:r>")}</w:${kind}>`;
const fixture = async (
  parts: readonly Kind[],
  change: "ins" | "del" | "plain" | "separators",
  extra: "other" | "shared" | "none" = "none",
) => {
  const refs = parts.map(ref).join("");
  const marked =
    change === "plain"
      ? refs
      : `<w:${change} w:id="1" ${by}>${refs}</w:${change}>`;
  return buildRawPackage({
    styles: null,
    body:
      p(run("Start") + (change === "separators" ? "" : marked)) +
      p(run("End") + (extra === "shared" ? refs : "")) +
      SECTION(),
    parts: parts.map((kind, index) => {
      const note = (id: number, inner: string) =>
        `<w:${kind} w:id="${id}">${p(inner)}</w:${kind}>`;
      return {
        path: `word/${kind}s.xml`,
        contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
        relationshipType: kind + "s",
        relationshipId: "rId" + kind,
        body:
          `<w:${kind}s xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
          separators(kind) +
          (change === "separators"
            ? ""
            : note(
                7,
                run("Original") +
                  `<w:ins w:id="${77 + index}" ${by}>${run("Inserted")}</w:ins>`,
              )) +
          (extra === "other" ? note(91, run("Unreferenced")) : "") +
          `</w:${kind}s>`,
      };
    }),
  });
};
const check = async (
  buffer: ArrayBuffer,
  parts: readonly Kind[],
  present: boolean,
  other = false,
) => {
  const zip = await ZipArchive.read(new Uint8Array(buffer));
  const reopened = await FolioDocxReviewer.fromBuffer(buffer);
  for (const kind of parts) {
    const xml = await zip.entry(`word/${kind}s.xml`)?.text();
    expect(
      xml?.replaceAll(/ w14:(?:paraId|textId)="[A-F0-9]{8}"/gu, ""),
    ).toContain(separators(kind));
    expect(xml?.includes(`<w:${kind} w:id="7"`)).toBe(present);
    expect(xml?.includes("Original")).toBe(present);
    expect(xml?.includes(`<w:${kind} w:id="91"`)).toBe(other);
    expect(xml?.includes("Unreferenced")).toBe(other);
    expect(reopened.snapshotStory({ type: kind, noteId: 7 }) !== null).toBe(
      present,
    );
  }
  return reopened;
};

for (const kind of kinds) {
  for (const change of ["ins", "del"] as const) {
    for (const scope of ["one", "all"] as const) {
      test(`${kind} follows the last ${change} reference through ${scope} decision and repeated saves`, async () => {
        const bytes = await fixture([kind], change);
        const reviewer = await FolioDocxReviewer.fromBuffer(
          bytes.slice().buffer,
        );
        await check(await reviewer.toBuffer(), [kind], true);
        if (scope === "one")
          expect(
            change === "ins"
              ? reviewer.rejectChange(1)
              : reviewer.acceptChange(1),
          ).toBe(true);
        else
          expect(
            (change === "ins" ? reviewer.rejectAll() : reviewer.acceptAll())
              .skipped,
          ).toEqual([]);
        expect(reviewer.getChanges()).toEqual([]);
        for (let i = 0; i < 2; i++) {
          const saved = await check(await reviewer.toBuffer(), [kind], false);
          expect(saved.getChanges()).toEqual(reviewer.getChanges());
        }
      });
    }
  }
  for (const extra of ["other", "shared"] as const) {
    test(`${kind} keeps ${extra} notes while rejecting a reference`, async () => {
      const r = await FolioDocxReviewer.fromBuffer(
        (await fixture([kind], "ins", extra)).slice().buffer,
      );
      expect(r.rejectChange(1)).toBe(true);
      const saved = await check(
        await r.toBuffer(),
        [kind],
        extra === "shared",
        extra === "other",
      );
      expect(saved.getChanges()).toEqual(r.getChanges());
    });
  }
  test(`deleting the ${kind} reference directly and undoing after save`, async () => {
    const r = await FolioDocxReviewer.fromBuffer(
      (await fixture([kind], "plain")).slice().buffer,
    );
    const before = r.getChanges();
    const blockId = r.getContent()[0]?.id ?? panic("missing reference");
    const result = r.applyDocumentOperations(
      {
        version: 1,
        mode: "direct",
        operations: [{ id: "delete", type: "deleteBlock", blockId }],
      },
      { snapshot: r.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.applied).toHaveLength(1);
    await check(await r.toBuffer(), [kind], false);
    expect(
      r.undoDocumentOperations(result.undoHandle ?? panic("missing undo"))
        .status,
    ).toBe("undone");
    const saved = await check(await r.toBuffer(), [kind], true);
    expect(saved.getChanges()).toEqual(before);
  });
}

test("a package with only separator notes keeps their exact markup", async () => {
  const r = await FolioDocxReviewer.fromBuffer(
    (await fixture(kinds, "separators")).slice().buffer,
  );
  r.rejectAll();
  await check(await r.toBuffer(), kinds, false);
});

test("editor undo after saving restores both reference kinds and all their revisions", async () => {
  const bytes = (await ensureParaIds(await fixture(kinds, "ins"))).docx;
  const driver = createCanonicalEditorHarness(
    await parseShapeDocument(bytes),
    "editing",
  );
  try {
    const api = driver.history;
    const save = async (present: boolean) => {
      const snapshot = api.captureCanonicalSave() ?? panic("no snapshot");
      const saved = await serializeCanonicalSave({ snapshot });
      api.markCanonicalSaved(saved.version, saved);
      const reader = await check(saved.buffer, kinds, present);
      expect(
        reader
          .getChanges()
          .map((c) => c.id)
          .sort(),
      ).toEqual(present ? [1, 77, 78] : []);
    };
    expect(api.resolveCanonicalRevisions([1], "reject")).toBe(true);
    await save(false);
    await save(false);
    expect(api.undo()).toBe(true);
    await save(true);
    expect(api.redo()).toBe(true);
    await save(false);
  } finally {
    driver.dispose();
  }
});

test("server journal replay and a joining tab save the same decision", async () => {
  const bytes = (await ensureParaIds(await fixture(kinds, "ins"))).docx;
  const batch: SequencedBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    actor: "reviewer",
    opId: "review",
    baseRev: 0,
    revision: 1,
    ops: [
      {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [1],
        decision: REVISION_DECISIONS.REJECT,
      },
    ],
  };
  const server = await FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
  server.applyRoomJournal([batch]);
  const serverFile = await check(await server.toBuffer(), kinds, false);
  expect(serverFile.getChanges()).toEqual([]);
  const tab = createCanonicalSession(await parseShapeDocument(bytes)).unwrap();
  let state = EditorState.create({
    schema,
    doc: tab.projectStory(OP_STORIES.MAIN).unwrap().doc,
  });
  const client = createClient(readModel(tab.document));
  for (const change of client.receiveBroadcast(batch).unwrap()) {
    const commit = tab.prepareRemote(state, change).unwrap();
    state = publishCanonicalProjection({ session: tab, state, commit }).unwrap()
      .state;
  }
  const saved = await serializeCanonicalSave({
    snapshot: tab.captureSaveSnapshot(),
    options: { mode: "full" },
  });
  const tabFile = await check(saved.buffer, kinds, false);
  expect(tabFile.getChanges()).toEqual(serverFile.getChanges());
});

test("a comment anchored only in the retired note goes with it", async () => {
  const bytes = await fixture(["footnote"], "ins");
  const zip = await ZipArchive.read(bytes);
  const notes =
    (await zip.entry("word/footnotes.xml")?.text()) ?? panic("missing notes");
  const source = await buildRawPackage({
    styles: null,
    body:
      p(run("Start") + `<w:ins w:id="1" ${by}>${ref("footnote")}</w:ins>`) +
      SECTION(),
    parts: [
      {
        path: "word/footnotes.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        relationshipType: "footnotes",
        relationshipId: "rIdNotes",
        body: notes.replace(
          run("Original"),
          '<w:commentRangeStart w:id="8"/>' +
            run("Original") +
            '<w:commentRangeEnd w:id="8"/><w:r><w:commentReference w:id="8"/></w:r>',
        ),
      },
      {
        path: "word/comments.xml",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        relationshipType: "comments",
        relationshipId: "rIdComments",
        body: `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="8" ${by}>${p(run("About the note"))}</w:comment></w:comments>`,
      },
    ],
  });
  const r = await FolioDocxReviewer.fromBuffer(source.slice().buffer);
  expect(r.getComments()).toHaveLength(1);
  expect(r.rejectChange(1)).toBe(true);
  expect(r.getComments()).toEqual([]);
  const reopened = await check(await r.toBuffer(), ["footnote"], false);
  expect(reopened.getComments()).toEqual([]);
});
