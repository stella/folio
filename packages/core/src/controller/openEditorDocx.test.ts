import { expect, spyOn, test } from "bun:test";
import { readFileSync } from "node:fs";
import { EditorState } from "prosemirror-state";

import { serializeDocumentToDocx } from "@stll/docx-core";
import { ProtectedDocumentError } from "@stll/docx-core/model";
import * as ops from "@stll/docx-core/ops";
import { DOCX_MAX_INPUT_BYTES, ZipArchive } from "@stll/docx-core/zip";

import {
  editorAccess,
  sessionAccess,
  standaloneAccess,
} from "../../typecheck/protectedAccess.typecheck";
import {
  createCanonicalSession,
  createCanonicalSessionTaking,
} from "../canonical/canonicalSession";
import {
  removeContentControl,
  setContentControlContent,
  setContentControlValue,
} from "../content-controls/index";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import {
  CANONICAL_DOCX_PARSE_OPTIONS,
  openCanonicalDocx,
  openOwnedCanonicalDocx,
} from "../docx/canonicalSessionInput";
import { compoundFileWithoutPackage } from "../docx/encryption/__tests__/compoundFiles";
import { openCompoundFile } from "../docx/encryption/compoundFile";
import { DOCX_ENCRYPTION_ERROR_CODES as codes } from "../docx/encryption/errors";
import { decryptPackage } from "../docx/encryption/openEncryptedDocx";
import { openEditorDocx, openingBudget } from "../docx/openEditorDocx";
import {
  isProtectedDocument,
  protectDocument,
  PROTECTED_READ_ONLY,
} from "../docx/protectedDocument";
import {
  collectHeaderFooterUpdates,
  createDocx,
  createEmptyDocx,
  patchNotePartXml,
  publishCanonicalImageResources,
  repackDocx,
  repackDocxFromRaw,
  withNotePartsFromSource,
} from "../docx/rezip";
import { attemptSelectiveSave } from "../docx/selectiveSave";
import {
  serializeDocument,
  serializeDocumentPart,
} from "../docx/serializer/documentSerializer";
import { changeListFormat } from "../docx/server/changeListFormat";
import { createBilingualDocument } from "../docx/server/createBilingualDocument";
import { unzipDocx } from "../docx/unzip";
import { readModel } from "../types/documentModel";
import { mergeDocumentContent } from "../utils/mergeDocumentContent";
import {
  ensureWatermarkHeaderCoverage,
  setDocumentWatermark,
} from "../watermark/index";
import { createFolioEditor } from "./folioEditor";
import { createFolioEditorEmitter } from "./folioEditorEvents";
import { createHiddenEditorApi } from "./hiddenEditorApi";

// The licensed example from decryptDocx.integration.test.ts.
const fixture = () =>
  readFileSync(
    new URL(
      "../docx/encryption/fixtures/encrypted-agile-example.docx",
      import.meta.url,
    ),
  );
const options = { ...CANONICAL_DOCX_PARSE_OPTIONS, password: "Password1234_" };

// Keep the fixture assertions independent of the host's scheduling load.
// The budget test below advances the clock across the production limit.
const openFixture = async (...args: Parameters<typeof openEditorDocx>) => {
  const clock = spyOn(performance, "now").mockReturnValue(0);
  try {
    return await openEditorDocx(...args);
  } finally {
    clock.mockRestore();
  }
};

test("only the editor can request a protected session, including on a second mount", async () => {
  const bytes = fixture();
  expect((await openCanonicalDocx(bytes, options)).isErr()).toBe(true);
  const { document } = (await openFixture(bytes, options)).unwrap();
  expect(document.originalBuffer).toBeUndefined();
  expect(JSON.stringify(document)).not.toContain(options.password);
  for (const seed of [createCanonicalSessionTaking, createCanonicalSession]) {
    const session = seed(document).unwrap();
    for (const key of Object.keys(sessionAccess))
      expect(key in session).toBe(true);
    expect(session.isProtected).toBe(true);
    expect(session.document.originalBuffer).toBeUndefined();
    const state = EditorState.create({ doc: session.projection.doc });
    expect(state.doc.textContent.length).toBeGreaterThan(0);
    session.setMode({ type: "editing" });
    expect(
      session.prepareReplace(state, { from: 1, to: 1, text: "a" }).isErr(),
    ).toBe(true);
    expect(session.beginComposition().isErr()).toBe(true);
    expect(session.fork().isErr()).toBe(true);
    expect(session.beginSaveBaseline(0)).toBe(false);
    expect(() => session.captureSaveSnapshot()).toThrow(PROTECTED_READ_ONLY);
    expect(session.version).toBe(0);
    await expect(createDocx(readModel(session.document))).rejects.toThrow(
      PROTECTED_READ_ONLY,
    );
    await expect(repackDocx(document)).rejects.toThrow(PROTECTED_READ_ONLY);
    const api = createHiddenEditorApi({
      getView: () => null,
      getDocumentContext: () => document,
      getCanonicalDocument: () => session.document,
      isDestroying: () => false,
      ensureView: () => {},
      ensureViewIfLoaded: () => {},
      isViewRequested: () => false,
      isCanonicalComposing: () => false,
      mountedBy: () => false,
    });
    const editor = createFolioEditor({
      getEditorApi: () => api,
      getLayout: () => null,
      runLayout: () => {},
      emitter: createFolioEditorEmitter(),
    });
    expect(Object.keys(editor).sort()).toEqual(
      Object.keys(editorAccess).sort(),
    );
    expect(await editor.getDocx()).toBeNull();
    const copy = editor.getCanonicalDocument();
    if (!copy) expect.unreachable("Missing editor model");
    expect(isProtectedDocument(copy)).toBe(true);
    await expect(createDocx(copy)).rejects.toThrow(PROTECTED_READ_ONLY);
  }
}, 120_000);

test("plain input with a password keeps the same package and edit rights", async () => {
  const bytes = await createEmptyDocx();
  const plain = (
    await openOwnedCanonicalDocx(bytes, CANONICAL_DOCX_PARSE_OPTIONS)
  ).unwrap();
  const opened = (await openEditorDocx(bytes, options)).unwrap();
  expect(opened.document.originalBuffer).toEqual(plain.document.originalBuffer);
  const session = createCanonicalSession(opened.document).unwrap();
  expect(session.isProtected).toBe(false);
  expect(session.captureSaveSnapshot()).toBeDefined();
});

test("protected load errors are typed and omit secrets and nested errors", async () => {
  for (const [input, password, code] of [
    [fixture(), undefined, codes.PASSWORD_REQUIRED],
    [fixture(), "unrelated input", codes.PASSWORD_INVALID],
    [compoundFileWithoutPackage(), options.password, codes.LEGACY_FORMAT],
    [fixture().subarray(0, 16), undefined, codes.DECRYPTION_FAILED],
  ] as const) {
    const result = await openFixture(input, { password });
    if (result.isOk()) expect.unreachable("Expected an opening refusal");
    expect(result.error).toMatchObject({ code });
    expect(result.error.cause).toBeUndefined();
    if (password) expect(JSON.stringify(result.error)).not.toContain(password);
  }
}, 120_000);

test("opening budgets are distinct from a wrong password", async () => {
  class Large extends Blob {
    override get size() {
      return DOCX_MAX_INPUT_BYTES + 1;
    }
    override async arrayBuffer(): Promise<ArrayBuffer> {
      return expect.unreachable("Must check length before reading");
    }
  }
  const opened = await openEditorDocx(
    new Large([new Uint8Array(fixture())]),
    options,
  );
  if (opened.isOk()) expect.unreachable("Expected a size refusal");
  expect(opened.error).toMatchObject({ code: codes.RESOURCE_LIMIT });
});
test("long foreground batches exhaust the opening budget at exactly 30 seconds", () => {
  let now = 0;
  const { checkBudget: check } = openingBudget(() => now);
  for (let i = 0; i < 19; i++) {
    now += 1500;
    check();
  }
  now = 29_999;
  check();
  now = 30_000;
  expect(check).toThrow(expect.objectContaining({ code: codes.TIME_LIMIT }));
});
test("a hidden interval between checks does not consume active time", () => {
  let now = 0;
  const page = Object.assign(new EventTarget(), { hidden: false });
  const { checkBudget: check, dispose } = openingBudget(() => now, page);
  now += 250;
  page.hidden = true;
  page.dispatchEvent(new Event("visibilitychange"));
  now += 60000;
  page.hidden = false;
  page.dispatchEvent(new Event("visibilitychange"));
  check();
  for (let i = 0; i < 59; i++) {
    now += 500;
    check();
  }
  now += 250;
  dispose();
  expect(check).toThrow(expect.objectContaining({ code: codes.TIME_LIMIT }));
});

const failure = (value: Awaited<ReturnType<typeof openEditorDocx>>) =>
  value.isErr()
    ? value.error
    : expect.unreachable("Expected an opening refusal");

test("encrypted byte views are owned before the first yield", async () => {
  const bytes = new Uint8Array(fixture());
  const pending = openEditorDocx(bytes);
  bytes.fill(0);
  expect(failure(await pending)).toMatchObject({
    code: codes.PASSWORD_REQUIRED,
  });
});

test("check the actual size after reading a protected Blob", async () => {
  class Larger extends Blob {
    override async arrayBuffer() {
      return new ArrayBuffer(DOCX_MAX_INPUT_BYTES + 1);
    }
  }
  const input = new Larger([new Uint8Array(fixture())]);
  expect(failure(await openEditorDocx(input))).toMatchObject({
    code: codes.RESOURCE_LIMIT,
  });
});

test("descriptor bounds apply before joining the stream", () => {
  const reader = openCompoundFile(fixture());
  expect(() => reader.readStream("/EncryptionInfo", 1)).toThrow(
    expect.objectContaining({ code: codes.RESOURCE_LIMIT }),
  );
});

test("plain Blobs use the ordinary reader even with a password", async () => {
  class Unreadable extends Blob {
    override arrayBuffer(): Promise<ArrayBuffer> {
      return Promise.reject(new TypeError("Unreadable"));
    }
  }
  const input = new Unreadable(["plain"]);
  const ordinary = failure(await openOwnedCanonicalDocx(input));
  expect(failure(await openEditorDocx(input, options))).toMatchObject({
    message: ordinary.message,
    name: ordinary.name,
  });
});
test("ordinary oversized input keeps its canonical refusal", async () => {
  const input = new Uint8Array(DOCX_MAX_INPUT_BYTES + 1);
  input.set([80, 75, 3, 4]);
  const ordinary = failure(await openOwnedCanonicalDocx(input));
  expect(failure(await openEditorDocx(input, options))).toMatchObject({
    message: ordinary.message,
    name: ordinary.name,
  });
});
test("a plain Blob reaches the scheduler as owned input", async () => {
  const yields: number[] = [];
  const scheduler = {
    now: () => performance.now() + 1000 * yields.length,
    yield: async () => {
      yields.push(1);
    },
  };
  let time = 0;
  scheduler.now = () => (time += 20);
  const input = new Blob([await createEmptyDocx()]);
  await openEditorDocx(input, options, scheduler);
  expect(yields.length).toBeGreaterThan(0);
});
test("the budget is consulted before and after the integrity operation", async () => {
  const signed = spyOn(crypto.subtle, "sign");
  const checks: number[] = [];
  try {
    await decryptPackage(fixture(), {
      password: options.password,
      checkBudget: () => {
        checks.push(signed.mock.calls.length);
      },
    });
    expect(checks).toContain(0);
    expect(checks.filter((n) => n === 1).length).toBeGreaterThan(1);
  } finally {
    signed.mockRestore();
  }
}, 120_000);

test("the last decrypted segment still consumes the budget", async () => {
  const decrypt = spyOn(crypto.subtle, "decrypt");
  try {
    let checked = 0;
    await decryptPackage(fixture(), {
      password: options.password,
      checkBudget: () => {
        checked = decrypt.mock.calls.length;
      },
    });
    expect(checked).toBeGreaterThan(0);
    expect(checked).toBe(decrypt.mock.calls.length);
  } finally {
    decrypt.mockRestore();
  }
}, 120_000);

test("time spent parsing counts before a protected model is published", async () => {
  let time = 0;
  const clock = spyOn(performance, "now").mockImplementation(() => time);
  try {
    let elapsed = 0;
    const result = await openEditorDocx(fixture(), options, {
      now: () => (elapsed += 20),
      yield: async () => {
        time += 30_000;
      },
    });
    expect(time).toBeGreaterThanOrEqual(30_000);
    expect(failure(result)).toMatchObject({ code: codes.TIME_LIMIT });
  } finally {
    clock.mockRestore();
  }
}, 120_000);

test("copies, combinations and direct writers retain the protected document policy", async () => {
  const plain = (await openOwnedCanonicalDocx(await createEmptyDocx())).unwrap()
    .document;
  const locked = structuredClone(plain);
  protectDocument(locked);
  for (const model of [
    { ...locked },
    structuredClone(locked),
    JSON.parse(JSON.stringify(locked)),
    mergeDocumentContent(plain, locked),
    mergeDocumentContent(locked, plain),
    createBilingualDocument(locked, {
      targetStyleSuffix: "de",
      editableParagraphIds: new Set(),
    }).document,
  ]) {
    expect(isProtectedDocument(model)).toBe(true);
    await expect(serializeDocumentToDocx(model)).rejects.toThrow(
      PROTECTED_READ_ONLY,
    );
  }
});
test("the portable writer declines a protected model", async () => {
  const { document } = (
    await openOwnedCanonicalDocx(await createEmptyDocx())
  ).unwrap();
  protectDocument(document);
  await expect(serializeDocumentToDocx(document)).rejects.toThrow(
    PROTECTED_READ_ONLY,
  );
});
test("protected sessions keep their original mode", async () => {
  const { document } = (
    await openOwnedCanonicalDocx(await createEmptyDocx())
  ).unwrap();
  protectDocument(document);
  const session = createCanonicalSession(document).unwrap();
  session.setMode({ type: "suggesting", author: "Editor" });
  expect(session.editingMode).toBe("editing");
});

const exercise = async (
  access: Record<string, string>,
  calls: Record<string, () => unknown>,
) => {
  const required = Object.keys(access).filter(
    (key) => access[key] === "edit" || access[key] === "save",
  );
  expect(Object.keys(calls).sort()).toEqual(required.sort());
  for (const call of Object.values(calls)) await call();
};
test("classified standalone edits and output paths refuse protected models", async () => {
  const bytes = await createEmptyDocx();
  const raw = await unzipDocx(bytes);
  const plain = (await openOwnedCanonicalDocx(bytes)).unwrap().document;
  const snapshot = createCanonicalSession(plain).unwrap().captureSaveSnapshot();
  const doc = ops.normalizeForOps(structuredClone(plain));
  protectDocument(doc);
  const paragraph = doc.package.document.content.at(0);
  if (paragraph?.type !== "paragraph") expect.unreachable("Expected paragraph");
  paragraph.paraId = "12345678";
  const op = {
    type: "insertText",
    at: { story: "main", blockId: "12345678", offset: 0 },
    text: "added",
    runProps: {},
  } as const;
  const batch = { kind: "edit", ops: [op] } as const;
  ops.applyDocumentOp({ ...plain, package: doc.package }, op).unwrap();
  const blocked = (result: { isErr: () => boolean; error?: unknown }) => {
    expect(result.isErr()).toBe(true);
    expect(result.error).toMatchObject({ message: PROTECTED_READ_ONLY });
  };
  const writer = (output: Promise<unknown>) =>
    expect(output).rejects.toBeInstanceOf(ProtectedDocumentError);
  const sync = (write: () => unknown) =>
    expect(write).toThrow(ProtectedDocumentError);
  const notes = {
    source: bytes,
    saved: bytes,
    changedNoteParaIds: new Set<string>(),
  };
  const saved = await withNotePartsFromSource({ document: plain, ...notes });
  expect((await openOwnedCanonicalDocx(saved)).isOk()).toBe(true);
  const sourceZip = new ZipArchive();
  await exercise(standaloneAccess, {
    collectHeaderFooterUpdates: () =>
      writer(collectHeaderFooterUpdates(doc, { sourceZip })),
    publishCanonicalImageResources: () =>
      writer(
        publishCanonicalImageResources({
          document: doc,
          zip: new ZipArchive(),
          sourceZip,
          rebind: true,
          compressionLevel: 6,
        }),
      ),
    patchNotePartXml: () =>
      sync(() =>
        patchNotePartXml({
          doc,
          elementName: "footnote",
          originalXml: "<w:footnotes/>",
          changedParaIds: new Set(),
        }),
      ),
    withNotePartsFromSource: () =>
      writer(withNotePartsFromSource({ document: doc, ...notes })),
    applyBatch: () => blocked(ops.applyBatch(doc, [op])),
    applyClientBatch: () => blocked(ops.applyClientBatch(doc, batch)),
    applyClientBatches: () => blocked(ops.applyClientBatches(doc, [batch])),
    applyDocumentOp: () => blocked(ops.applyDocumentOp(doc, op)),
    applyDocumentOpEnvelope: () =>
      blocked(
        ops.applyDocumentOpEnvelope(doc, {
          schema: ops.DOCUMENT_OP_SCHEMA_VERSION,
          op,
        }),
      ),
    applyDocumentOps: () => blocked(ops.applyDocumentOps(doc, [op])),
    applyDocumentBatches: () => blocked(ops.applyDocumentBatches(doc, [[op]])),
    changeListFormat: () =>
      blocked(
        changeListFormat(doc, {
          sourceNumId: 1,
          level: 0,
          numFmt: "decimal",
          mode: { type: "editing" },
        }),
      ),
    removeContentControl: () =>
      sync(() => removeContentControl(doc, { tag: "name" })),
    setContentControlContent: () =>
      sync(() => setContentControlContent(doc, { tag: "name" }, "updated")),
    setContentControlValue: () =>
      sync(() =>
        setContentControlValue(
          doc,
          { tag: "name" },
          { kind: "checkbox", checked: true },
        ),
      ),
    ensureWatermarkHeaderCoverage: () =>
      sync(() =>
        ensureWatermarkHeaderCoverage(doc, { kind: "text", text: "Draft" }),
      ),
    setDocumentWatermark: () =>
      sync(() => setDocumentWatermark(doc, undefined)),
    createDocx: () => writer(createDocx(doc)),
    repackDocx: () => writer(repackDocx(doc)),
    repackDocxFromRaw: () => writer(repackDocxFromRaw(doc, raw)),
    serializeDocumentToDocx: () => writer(serializeDocumentToDocx(doc)),
    serializeCanonicalSave: () =>
      writer(
        serializeCanonicalSave({ snapshot: { ...snapshot, document: doc } }),
      ),
    attemptSelectiveSave: () =>
      writer(
        attemptSelectiveSave(doc, bytes, {
          structuralChange: false,
          changedParaIds: new Set(),
          hasUntrackedChanges: false,
        }),
      ),
    serializeDocument: () => sync(() => serializeDocument(doc)),
    serializeDocumentPart: () => sync(() => serializeDocumentPart(doc)),
  });
});
test("combined edits keep protection from any input", async () => {
  const plain = (await openOwnedCanonicalDocx(await createEmptyDocx())).unwrap()
    .document;
  const locked = structuredClone(plain);
  protectDocument(locked);
  const edit = ops.combineEditEffects(plain, []);
  const protectedEdit = ops.combineEditEffects(locked, []);
  for (const combined of [
    ops.combineEdits(locked, [edit]),
    ops.combineEdits(plain, [protectedEdit, edit]),
  ]) {
    expect(isProtectedDocument(combined.document)).toBe(true);
    expect(combined.document.originalBuffer).toBeUndefined();
  }
  expect(isProtectedDocument(plain)).toBe(false);
});

test("classified session operations cannot publish edits or capture a save", async () => {
  const { document } = (
    await openOwnedCanonicalDocx(await createEmptyDocx())
  ).unwrap();
  protectDocument(document);
  const session = createCanonicalSession(document).unwrap();
  const state = EditorState.create({ doc: session.projection.doc });
  const selection = session.projection.selectionAt(state).unwrap();
  const at = selection.head;
  const insert = {
    type: "insertText",
    at,
    text: "test",
    runProps: {},
  } as const;
  const intent = {
    type: "joinParagraphs",
    story: at.story,
    blockId: at.blockId,
    nextBlockId: "11111111",
  } as const;
  const refused = (result: { isErr: () => boolean }) =>
    expect(result.isErr()).toBe(true);
  await exercise(sessionAccess, {
    fork: () => refused(session.fork()),
    captureSaveSnapshot: () =>
      expect(() => session.captureSaveSnapshot()).toThrow(PROTECTED_READ_ONLY),
    beginSaveBaseline: () => expect(session.beginSaveBaseline(0)).toBe(false),
    completeSaveBaseline: () =>
      expect(session.completeSaveBaseline(0, document)).toBe(false),
    setMode: () => {
      session.setMode({ type: "suggesting", author: "Editor" });
      expect(session.editingMode).toBe("editing");
    },
    adoptIdLease: () => refused(session.adoptIdLease({ blocks: [] })),
    extendIdLease: () => refused(session.extendIdLease({ blocks: [] })),
    beginComposition: () => refused(session.beginComposition()),
    prepareReplace: () =>
      refused(session.prepareReplace(state, { from: 1, to: 1, text: "edit" })),
    prepareCellSelectionStructure: () =>
      refused(session.prepareCellSelectionStructure(state, () => intent)),
    prepareIntent: () => refused(session.prepareIntent(state, intent)),
    prepareIntents: () =>
      refused(session.prepareIntents(state, { intents: [intent] })),
    prepareOps: () => refused(session.prepareOps(state, [insert], selection)),
    beginVerifiedOperationStaging: () =>
      expect(() =>
        session.beginVerifiedOperationStaging(Symbol(), "edit"),
      ).toThrow("Only the public-operation compiler"),
    prepareDerivedUpdate: () =>
      refused(session.prepareDerivedUpdate(state, [insert])),
    prepareSplit: () => refused(session.prepareSplit(state)),
    prepareJoin: () => refused(session.prepareJoin(state, "forward")),
    prepareResolve: () =>
      refused(
        session.prepareResolve(state, {
          revisionIds: [1],
          resolution: "accept",
        }),
      ),
    prepareSuggestion: () =>
      refused(
        session.prepareSuggestion(state, {
          suggestionId: "s",
          author: "Editor",
          date: "2026-01-01",
          resolution: "reject",
        }),
      ),
    prepareBatches: () => refused(session.prepareBatches(state, [[insert]])),
    prepareOperations: () =>
      refused(session.prepareOperations(state, [insert])),
    prepareRemote: () =>
      refused(session.prepareRemote(state, { type: "rebased", batches: [] })),
    prepareReturnedText: () =>
      refused(
        session.prepareReturnedText(state, {
          at,
          runs: [{ text: "returned" }],
        }),
      ),
    prepareUndo: () => refused(session.prepareUndo(state)),
    prepareRedo: () => refused(session.prepareRedo(state)),
  });
  expect(session.version).toBe(0);
  expect(session.isComposing).toBe(false);
});
