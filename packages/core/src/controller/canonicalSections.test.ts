import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";
import { EditorState } from "prosemirror-state";

import {
  applyDocumentOps,
  DOCUMENT_OP_SCHEMA_VERSION,
  type FormattingPatch,
} from "@stll/docx-core/ops";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createCanonicalSectionPropertiesOperation } from "../canonical/canonicalOperations";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { Document, Paragraph, SectionProperties } from "../types/document";
import { readModel } from "../types/documentModel";
import {
  createHiddenEditorManager,
  type HiddenEditorManagerDeps,
} from "./hiddenEditorManager";

setDefaultTimeout(propertyTestTimeout(30_000));

const PRESENCE = ["absent", "undefined", "present"] as const;
const PATCH_KINDS = ["omitted", "undefined", "removed", "numbered"] as const;
type Presence = (typeof PRESENCE)[number];
type PatchKind = (typeof PATCH_KINDS)[number];

type FixtureOptions = {
  endpoints: number;
  finalPresence: Presence;
  notePresence: Presence;
};
const sectionFixture = ({
  endpoints,
  finalPresence,
  notePresence,
}: FixtureOptions): Document => {
  const content: Paragraph[] = Array.from(
    { length: endpoints + 1 },
    (_, index) => ({
      type: "paragraph",
      paraId: (index + 1).toString(16).padStart(8, "0"),
      content: [
        { type: "run", content: [{ type: "text", text: `Section ${index}` }] },
      ],
      ...(index < endpoints
        ? {
            sectionProperties: {
              pageWidth: 10000 + index,
              footnotePr: { numStart: index + 1 },
            },
          }
        : {}),
    }),
  );
  const source: Document = { package: { document: { content } } };
  if (finalPresence === "undefined")
    Reflect.set(source.package.document, "finalSectionProperties", undefined);
  if (finalPresence === "present") {
    const properties: SectionProperties = { pageWidth: 12240, marginLeft: 700 };
    if (notePresence === "undefined") {
      Reflect.set(properties, "footnotePr", undefined);
      Reflect.set(properties, "endnotePr", undefined);
    }
    if (notePresence === "present") {
      properties.footnotePr = {
        position: "pageBottom",
        numFmt: "lowerLetter",
        numStart: 3,
      };
      properties.endnotePr = {
        position: "docEnd",
        numRestart: "eachSect",
        numStart: 5,
      };
    }
    source.package.document.finalSectionProperties = properties;
  }
  return source;
};

const numberedNotes = {
  footnotePr: {
    position: "beneathText",
    numFmt: "decimal",
    numStart: 9,
    numRestart: "continuous",
  },
  endnotePr: { position: "sectEnd", numFmt: "upperRoman", numStart: 4 },
} satisfies FormattingPatch<SectionProperties>;

const notePatch = (
  kind: PatchKind,
  marginLeft: number,
): FormattingPatch<SectionProperties> => {
  switch (kind) {
    case "omitted":
      return { marginLeft };
    case "undefined":
      return { marginLeft, footnotePr: undefined, endnotePr: undefined };
    case "removed":
      return { marginLeft, footnotePr: null, endnotePr: null };
    case "numbered":
      return {
        marginLeft,
        ...numberedNotes,
      };
  }
};

const assertNotePatch = ({
  before,
  after,
  kind,
}: {
  before: SectionProperties | undefined;
  after: SectionProperties | undefined;
  kind: PatchKind;
}) => {
  expect(after).toBeDefined();
  for (const key of ["footnotePr", "endnotePr"] as const) {
    switch (kind) {
      case "omitted":
        expect(Object.hasOwn(after ?? {}, key)).toBe(
          Object.hasOwn(before ?? {}, key),
        );
        expect(after?.[key]).toStrictEqual(before?.[key]);
        break;
      case "undefined":
        expect(Object.hasOwn(after ?? {}, key)).toBe(true);
        expect(after?.[key]).toBeUndefined();
        break;
      case "removed":
        expect(Object.hasOwn(after ?? {}, key)).toBe(false);
        break;
      case "numbered":
        expect(after?.[key]).toStrictEqual(numberedNotes[key]);
        break;
    }
  }
};

test("generated final-section patches preserve earlier endpoints and exact note-property undo/redo", async () => {
  const observed = new Set<PatchKind>();
  await assertProperty(
    fc.property(
      fc.integer({ min: 0, max: 3 }),
      fc.constantFrom(...PRESENCE),
      fc.constantFrom(...PRESENCE),
      fc.array(fc.constantFrom(...PATCH_KINDS), { minLength: 1, maxLength: 8 }),
      (endpoints, finalPresence, notePresence, patches) => {
        const session = createCanonicalSession(
          sectionFixture({ endpoints, finalPresence, notePresence }),
        ).unwrap();
        let state = EditorState.create({ doc: session.projection.doc });
        const original = session.document;
        const originalText = state.doc.textContent;
        for (const [index, kind] of patches.entries()) {
          const before = readModel(session.document);
          const op = createCanonicalSectionPropertiesOperation(
            before,
            notePatch(kind, 800 + index),
          );
          expect(op.sectionIndex).toBe(endpoints);
          const prepared = session.prepareOperations(state, [op]).unwrap();
          const direct = applyDocumentOps(before, [op]).unwrap();
          const directUndo = applyDocumentOps(direct.document, direct.inverse);
          // The canonical journal also exercises its separately retained inverse below.
          expect(directUndo.unwrap().document).toStrictEqual(before);
          state = publishCanonicalProjection({
            state,
            commit: prepared,
            session,
          }).unwrap().state;
          assertNotePatch({
            before: before.package.document.finalSectionProperties,
            after: readModel(session.document).package.document
              .finalSectionProperties,
            kind,
          });
          expect(session.document.package.document.content).toStrictEqual(
            original.package.document.content,
          );
          expect(session.version).toBe(index + 1);
          observed.add(kind);
        }
        const edited = session.document;
        for (let index = 0; index < patches.length; index += 1) {
          const commit = session.prepareUndo(state).unwrap();
          state = publishCanonicalProjection({
            state,
            commit,
            session,
          }).unwrap().state;
        }
        expect(session.document).toStrictEqual(original);
        for (let index = 0; index < patches.length; index += 1) {
          const commit = session.prepareRedo(state).unwrap();
          state = publishCanonicalProjection({
            state,
            commit,
            session,
          }).unwrap().state;
        }
        expect(session.document).toStrictEqual(edited);
        expect(session.projection.doc.textContent).toBe(originalText);
      },
    ),
    {
      seed: 20261012,
      numRuns: 40,
      id: "generated final-section patches preserve earlier endpoints and exact note-property undo/redo",
    },
  );
  expect(observed).toEqual(new Set(PATCH_KINDS));
});

const managerDeps = ({
  host,
  source,
  readOnly,
  onRefusal,
  onDestroy = () => undefined,
}: {
  host: HTMLElement;
  source: Document;
  readOnly: () => boolean;
  onRefusal: (message: string, ground: CanonicalRefusalGround) => void;
  onDestroy?: () => void;
}) =>
  ({
    getHost: () => host,
    getDocument: () => source,
    getStyles: () => null,
    getExtensionManager: () => undefined,
    getExternalPlugins: () => [],
    getReadOnly: readOnly,
    getDocumentIdentity: () => "section-fixture",
    getDocumentContext: () => source,
    onTransaction: () => undefined,
    onCanonicalCompositionLayout: () => undefined,
    getEmbeddedFontFamilyMap: () => undefined,
    onSelectionChange: () => undefined,
    onKeyDown: () => false,
    onReadOnlyEditAttempt: () => undefined,
    onEditorViewReady: () => undefined,
    onEditorViewDestroy: onDestroy,
    onRemoteSelectionsChange: () => undefined,
    onSessionRefusal: onRefusal,
  }) satisfies HiddenEditorManagerDeps;

test("manager section patches refuse read-only and composition without changing model or journal", async () => {
  const release = acquireHarnessDom();
  try {
    await assertProperty(
      fc.property(
        fc.integer({ min: 0, max: 3 }),
        fc.constantFrom(...PATCH_KINDS),
        (endpoints, kind) => {
          const host = document.createElement("div");
          document.body.append(host);
          const source = sectionFixture({
            endpoints,
            finalPresence: "present",
            notePresence: "present",
          });
          let readOnly = false;
          const refused: CanonicalRefusalGround[] = [];
          const manager = createHiddenEditorManager(
            managerDeps({
              host,
              source,
              readOnly: () => readOnly,
              onRefusal: (_message, ground) => refused.push(ground),
            }),
          );
          try {
            manager.ensureView();
            const initial = manager.api.getCanonicalDocument();
            expect(initial).not.toBeNull();
            readOnly = true;
            const readonlyResult = manager.api.applyCanonicalSectionProperties(
              notePatch(kind, 900),
            );
            expect(readonlyResult?.status).toBe("refused");
            if (readonlyResult?.status === "refused")
              expect(readonlyResult.ground).toEqual({
                condition: CANONICAL_CONDITION.notEditable,
              });
            expect(manager.api.getCanonicalDocument()).toStrictEqual(initial);
            expect(manager.api.canUndo()).toBe(false);
            readOnly = false;
            manager.api.updateCanonicalInputLifecycle("beginComposition");
            expect(
              manager.api.applyCanonicalSectionProperties(notePatch(kind, 900))
                ?.status,
            ).toBe("refused");
            expect(manager.api.canUndo()).toBe(false);
            manager.api.updateCanonicalInputLifecycle("endComposition");
            expect(manager.api.getCanonicalDocument()).toStrictEqual(initial);
            expect(
              manager.api.applyCanonicalSectionProperties(notePatch(kind, 900)),
            ).toEqual({
              status: "applied",
              version: 1,
            });
            const edited = manager.api.getCanonicalDocument();
            expect(manager.api.undo()).toBe(true);
            expect(manager.api.getCanonicalDocument()).toStrictEqual(initial);
            expect(manager.api.redo()).toBe(true);
            expect(manager.api.getCanonicalDocument()).toStrictEqual(edited);
            expect(refused).toEqual([
              { condition: CANONICAL_CONDITION.notEditable },
              { condition: CANONICAL_CONDITION.composing },
            ]);
          } finally {
            manager.destroyView();
            host.remove();
          }
        },
      ),
      {
        seed: 20261013,
        numRuns: 12,
        id: "manager section patches refuse read-only and composition without changing model or journal",
      },
    );
  } finally {
    release();
  }
});

test("section API refuses teardown reentry with one typed refusal and no model mutation", () => {
  const release = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  let invokeDuringDestroy: (() => void) | undefined;
  const refused: CanonicalRefusalGround[] = [];
  const manager = createHiddenEditorManager(
    managerDeps({
      host,
      source: sectionFixture({
        endpoints: 2,
        finalPresence: "present",
        notePresence: "present",
      }),
      readOnly: () => false,
      onRefusal: (_message, ground) => refused.push(ground),
      onDestroy: () => invokeDuringDestroy?.(),
    }),
  );
  try {
    manager.ensureView();
    const initial = manager.api.getCanonicalDocument();
    expect(initial).not.toBeNull();
    let attempts = 0;
    invokeDuringDestroy = () => {
      attempts += 1;
      const result = manager.api.applyCanonicalSectionProperties({
        marginLeft: 1900,
      });
      expect(result?.status).toBe("refused");
      if (result?.status === "refused")
        expect(result.ground).toEqual({
          condition: CANONICAL_CONDITION.notEditable,
        });
      expect(manager.api.getCanonicalDocument()).toStrictEqual(initial);
      expect(manager.api.canUndo()).toBe(false);
    };
    manager.destroyView();
    expect(attempts).toBe(1);
    expect(refused).toEqual([{ condition: CANONICAL_CONDITION.notEditable }]);
  } finally {
    manager.destroyView();
    host.remove();
    release();
  }
});

test("section targets are revision-bound and all sections share a single undo step", () => {
  const release = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = sectionFixture({
    endpoints: 2,
    finalPresence: "present",
    notePresence: "present",
  });
  const manager = createHiddenEditorManager(
    managerDeps({ host, source, readOnly: () => false, onRefusal: () => {} }),
  );
  const { api } = manager;
  try {
    manager.ensureView();
    const before = api.getCanonicalDocument();
    const revision = api.getCanonicalCommittedVersion();
    if (!revision) panic("Missing session revision");
    for (const section of [-1, 0.5, 3, NaN]) {
      expect(
        api.applyCanonicalSectionProperties(
          { pageWidth: 9500 },
          { section, revision },
        ),
      ).toMatchObject({
        status: "refused",
        ground: { condition: CANONICAL_CONDITION.invalidRequest },
      });
    }
    expect(api.canUndo()).toBe(false);
    const widths = () => {
      const body = api.getCanonicalDocument()?.package.document;
      return [
        ...(body?.content.flatMap((block) =>
          block.type === "paragraph" && block.sectionProperties
            ? [block.sectionProperties.pageWidth]
            : [],
        ) ?? []),
        body?.finalSectionProperties?.pageWidth,
      ];
    };
    expect(
      api.applyCanonicalSectionProperties(
        { pageWidth: 9500 },
        { section: 1, revision },
      )?.status,
    ).toBe("applied");
    expect(widths()).toEqual([10000, 9500, 12240]);
    expect(
      api.applyCanonicalSectionProperties(
        { pageWidth: 9900 },
        { section: "all", revision },
      )?.status,
    ).toBe("refused");
    const updated = api.getCanonicalCommittedVersion();
    if (!updated) panic("Missing updated revision");
    expect(
      api.applyCanonicalSectionProperties(
        { pageWidth: 9900 },
        { section: "all", revision: updated },
      ),
    ).toEqual({ status: "applied", version: 2 });
    expect(widths()).toEqual([9900, 9900, 9900]);
    expect(api.undo()).toBe(true);
    expect(widths()).toEqual([10000, 9500, 12240]);
    expect(api.undo()).toBe(true);
    expect(api.getCanonicalDocument()).toStrictEqual(before);
    expect(api.redo()).toBe(true);
    expect(api.redo()).toBe(true);
    expect(widths()).toEqual([9900, 9900, 9900]);
  } finally {
    manager.destroyView();
    host.remove();
    release();
  }
});

test("save mirrors detach snapshots, follow the journal and reject stale acknowledgements", async () => {
  const release = acquireHarnessDom();
  const host = document.createElement("div");
  document.body.append(host);
  const source = sectionFixture({
    endpoints: 1,
    finalPresence: "present",
    notePresence: "present",
  });
  const manager = createHiddenEditorManager(
    managerDeps({ host, source, readOnly: () => false, onRefusal: () => {} }),
  );
  const { api } = manager;
  const versions: number[] = [];
  const failures: unknown[] = [];
  const handlers = {
    onCommit: ({ version }: { version: number }) => {
      versions.push(version);
    },
    onError: (reason: unknown) => {
      failures.push(reason);
    },
  };
  try {
    expect(api.observeCanonicalSaves(handlers)).toBeNull();
    manager.ensureView();
    const mirror =
      api.observeCanonicalSaves(handlers) ?? panic("Expected save observer");
    expect(mirror.schema satisfies typeof DOCUMENT_OP_SCHEMA_VERSION).toBe(
      DOCUMENT_OP_SCHEMA_VERSION,
    );
    const failure = new Error("Mirror port disconnected");
    const broken =
      api.observeCanonicalSaves({
        onCommit: () => {
          throw failure;
        },
        onError: handlers.onError,
      }) ?? panic("Expected second mirror");
    const { snapshot } = mirror;
    snapshot.document.package.document.content.length = 0;
    expect(api.getCanonicalDocument()?.package.document.content.length).toBe(2);
    expect(
      api.applyCanonicalSectionProperties({ marginLeft: 1234 })?.status,
    ).toBe("applied");
    await Promise.resolve();
    expect(failures).toEqual([failure]);
    expect(broken.acknowledge(1)).toBe(false);
    expect(mirror.acknowledge(snapshot.version)).toBe(false);
    expect(api.hasCanonicalPendingChanges()).toBe(true);
    const late =
      api.observeCanonicalSaves(handlers) ?? panic("Expected updated snapshot");
    expect(late.snapshot.version).toBe(1);
    api.updateCanonicalInputLifecycle("beginComposition");
    expect(late.acknowledge(1)).toBe(false);
    expect(api.observeCanonicalSaves(handlers)).toBeNull();
    api.updateCanonicalInputLifecycle("endComposition");
    expect(late.acknowledge(1)).toBe(true);
    expect(api.hasCanonicalPendingChanges()).toBe(false);
    late.dispose();
    expect(late.acknowledge(1)).toBe(false);
    expect(api.undo()).toBe(true);
    expect(api.redo()).toBe(true);
    expect(versions).toEqual([1, 2, 3]);
    expect(mirror.isCurrent(3)).toBe(true);
    manager.destroyView();
    expect(mirror.acknowledge(3)).toBe(false);
    manager.ensureView();
    expect(
      api.applyCanonicalSectionProperties({ marginLeft: 1200 })?.status,
    ).toBe("applied");
    expect(api.undo()).toBe(true);
    expect(api.redo()).toBe(true);
    expect(api.captureCanonicalSave()?.version).toBe(3);
    expect(mirror.acknowledge(3)).toBe(false);
    expect(api.hasCanonicalPendingChanges()).toBe(true);
    expect(versions).toEqual([1, 2, 3]);
    expect(failures).toEqual([failure]);
    mirror.dispose();
  } finally {
    manager.destroyView();
    host.remove();
    release();
  }
});
