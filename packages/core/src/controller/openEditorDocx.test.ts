import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { EditorState } from "prosemirror-state";

import { DOCX_MAX_INPUT_BYTES } from "@stll/docx-core/zip";

import {
  editorAccess,
  sessionAccess,
} from "../../typecheck/protectedAccess.typecheck";
import {
  createCanonicalSession,
  createCanonicalSessionTaking,
} from "../canonical/canonicalSession";
import {
  CANONICAL_DOCX_PARSE_OPTIONS,
  openCanonicalDocx,
  openOwnedCanonicalDocx,
} from "../docx/canonicalSessionInput";
import { compoundFileWithoutPackage } from "../docx/encryption/__tests__/compoundFiles";
import { DOCX_ENCRYPTION_ERROR_CODES as codes } from "../docx/encryption/errors";
import { decryptDocxIfNeeded } from "../docx/encryption/openEncryptedDocx";
import { openEditorDocx } from "../docx/openEditorDocx";
import {
  isProtectedDocument,
  PROTECTED_READ_ONLY,
} from "../docx/protectedDocument";
import { createDocx, createEmptyDocx, repackDocx } from "../docx/rezip";
import { readModel } from "../types/documentModel";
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

test("only the editor can request a protected session, including on a second mount", async () => {
  const bytes = fixture();
  expect((await openCanonicalDocx(bytes, options)).isErr()).toBe(true);
  const { document } = (await openEditorDocx(bytes, options)).unwrap();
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
}, 40000);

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
    [fixture().subarray(0, 16), options.password, codes.DECRYPTION_FAILED],
  ] as const) {
    const result = await openEditorDocx(input, { password });
    if (result.isOk()) expect.unreachable("Expected an opening refusal");
    expect(result.error).toMatchObject({ code });
    expect(result.error.cause).toBeUndefined();
    if (password) expect(JSON.stringify(result.error)).not.toContain(password);
  }
}, 40000);

test("opening budgets are distinct from a wrong password", async () => {
  class Large extends Blob {
    override get size() {
      return DOCX_MAX_INPUT_BYTES + 1;
    }
    override async arrayBuffer(): Promise<ArrayBuffer> {
      return expect.unreachable("Must check length before reading");
    }
  }
  const opened = await openEditorDocx(new Large(), options);
  if (opened.isOk()) expect.unreachable("Expected a size refusal");
  expect(opened.error).toMatchObject({ code: codes.RESOURCE_LIMIT });
  await expect(
    decryptDocxIfNeeded(fixture(), { password: options.password, deadline: 0 }),
  ).rejects.toMatchObject({ code: codes.RESOURCE_LIMIT });
});
