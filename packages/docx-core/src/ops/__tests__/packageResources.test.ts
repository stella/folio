import { expect, setDefaultTimeout, test } from "bun:test";

setDefaultTimeout(propertyTestTimeout(30_000));
import * as fc from "fast-check";

import { assertExactModel } from "../../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document } from "../../model/document";
import type { MediaFile, Relationship } from "../../model/styles";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { packageResourcesOf, packageResourcesOpOf } from "../packageResources";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type SetPackageResourcesOp,
} from "../types";
import { captureDocumentOp } from "../wire";

const jsonTransport = <Value>(value: Value): Value =>
  JSON.parse(JSON.stringify(value));

const document: Document = {
  package: {
    document: {
      content: [{ type: "paragraph", paraId: "00000001", content: [] }],
    },
  },
};

const CLIPBOARD_MEDIA = "word/media/clipboard.png";
const IMAGE_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

const withImage = (input: Document, bytes: readonly number[]): Document => ({
  ...input,
  package: {
    ...input.package,
    relationships: new Map([
      ...(input.package.relationships ?? []),
      [
        "rId1",
        { id: "rId1", type: IMAGE_RELATIONSHIP, target: "media/clipboard.png" },
      ],
    ]),
    media: new Map([
      ...(input.package.media ?? []),
      [
        CLIPBOARD_MEDIA,
        {
          path: CLIPBOARD_MEDIA,
          mimeType: "image/png",
          data: Uint8Array.from(bytes).buffer,
        },
      ],
    ]),
  },
});

const imageOp = (
  input: Document,
  bytes: readonly number[],
): SetPackageResourcesOp =>
  packageResourcesOpOf({ before: input, after: withImage(input, bytes) });

const unchangedOp = (input: Document): SetPackageResourcesOp =>
  packageResourcesOpOf({ before: input, after: input });

/** The parser stores each media part under its package path and a `word/`-relative alias. */
const parsedImage: MediaFile = {
  path: "word/media/image1.png",
  mimeType: "image/png",
  data: Uint8Array.from([137, 80, 78, 71]).buffer,
};

const withParsedImage = (input: Document): Document => ({
  ...input,
  package: {
    ...input.package,
    relationships: new Map([
      [
        "rId7",
        { id: "rId7", type: IMAGE_RELATIONSHIP, target: "media/image1.png" },
      ],
    ]),
    media: new Map([
      [parsedImage.path, parsedImage],
      ["media/image1.png", parsedImage],
    ]),
  },
});

test("binary resource operations survive JSON and undo restores exact package field presence", async () => {
  await assertProperty(
    fc.property(
      fc.array(fc.uint8Array({ maxLength: 128 }), {
        minLength: 8,
        maxLength: 16,
      }),
      fc.boolean(),
      fc.boolean(),
      fc.boolean(),
      (steps, explicit, nestedUndefined, parsedMedia) => {
        const input: Document = explicit
          ? {
              ...document,
              package: {
                ...document.package,
                styles: undefined,
                numbering: undefined,
                media: undefined,
                relationships: undefined,
              },
            }
          : document;
        const seeded = parsedMedia ? withParsedImage(input) : input;
        const initial: Document = nestedUndefined
          ? {
              ...seeded,
              package: {
                ...seeded.package,
                styles: {
                  styles: [],
                  docDefaults: { rPr: { bold: undefined } },
                },
              },
            }
          : seeded;
        const original = structuredClone(initial);
        let current = initial;
        const journal: {
          before: Document;
          after: Document;
          op: DocumentOp;
          inverse: readonly DocumentOp[];
        }[] = [];
        for (const bytes of steps) {
          const before = current;
          const snapshot = structuredClone(before);
          const op = jsonTransport(
            captureDocumentOp(imageOp(before, [...bytes])),
          );
          if (op.type !== DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES)
            throw new TypeError("Capture changed the resource operation type.");
          // Untouched package entries, including parser aliases, never travel with an import.
          expect(
            op.media.entries.every(({ key }) => key === CLIPBOARD_MEDIA),
          ).toBe(true);
          expect(
            op.relationships.entries.every(({ key }) => key === "rId1"),
          ).toBe(true);
          const forward = applyDocumentOp(before, op).unwrap();
          assertExactModel(before, snapshot);
          const media = forward.document.package.media?.get(CLIPBOARD_MEDIA);
          if (media === undefined)
            throw new TypeError("A valid resource import produced no media.");
          assertExactModel(new Uint8Array(media.data), bytes);
          const inverse = jsonTransport(forward.inverse.map(captureDocumentOp));
          const undo = applyDocumentOps(forward.document, inverse).unwrap();
          assertExactModel(undo.document, before);
          const redo = applyDocumentOps(
            undo.document,
            jsonTransport(undo.inverse.map(captureDocumentOp)),
          ).unwrap();
          assertExactModel(redo.document, forward.document);
          journal.push({ before, after: forward.document, op, inverse });
          current = forward.document;
        }
        const final = current;
        for (const entry of journal.toReversed()) {
          current = applyDocumentOps(current, entry.inverse).unwrap().document;
          assertExactModel(current, entry.before);
        }
        assertExactModel(current, original);
        for (const entry of journal) {
          current = applyDocumentOp(current, entry.op).unwrap().document;
          assertExactModel(current, entry.after);
        }
        assertExactModel(current, final);
        assertExactModel(initial, original);
      },
    ),
    {
      numRuns: 30,
      id: "binary resource operations survive JSON and undo restores exact package field presence",
    },
  );
});

test("byte mutations make a package resource inverse stale", () => {
  const forward = applyDocumentOp(
    document,
    imageOp(document, [1, 2, 3]),
  ).unwrap();
  const media = forward.document.package.media?.get(CLIPBOARD_MEDIA);
  if (media === undefined) throw new Error("Missing test media");
  new Uint8Array(media.data)[1] = 99;
  const undo = applyDocumentOps(forward.document, forward.inverse);
  expect(undo.isErr()).toBe(true);
  if (undo.isErr()) expect(undo.error.reason).toBe("stale");
});

test("invalid or duplicate resource imports and a later content refusal are atomic", () => {
  const valid = imageOp(document, [1]);
  const entry = valid.media.entries.at(0);
  if (entry?.next.type !== "present")
    throw new Error("Missing test media change");
  const bad: SetPackageResourcesOp[] = [
    { ...valid, media: { ...valid.media, entries: [entry, entry] } },
    {
      ...valid,
      media: {
        ...valid.media,
        entries: [
          {
            ...entry,
            next: {
              type: "present",
              value: { ...entry.next.value, data: [-1] },
            },
          },
        ],
      },
    },
    { ...valid, media: { ...valid.media, next: "omitted" } },
    {
      ...valid,
      resources: {
        ...valid.resources,
        numbering: {
          type: "present",
          value: {
            abstractNums: [],
            nums: [{ numId: 1, abstractNumId: 42 }],
          },
        },
      },
    },
  ];
  for (const op of bad)
    expect(applyDocumentOp(document, op).isErr()).toBe(true);
  expect(
    applyDocumentOps(document, [
      valid,
      {
        type: DOCUMENT_OP_TYPES.INSERT_TEXT,
        at: { story: "main", blockId: "00000001", offset: 20 },
        text: "x",
        runProps: "inherit",
      },
    ]).isErr(),
  ).toBe(true);
  expect(document.package.media).toBeUndefined();
  expect(document.package.relationships).toBeUndefined();
});

test("resource undo refuses to strand references introduced by later content edits", () => {
  const forward = applyDocumentOp(document, imageOp(document, [1])).unwrap();
  const changed: Document = {
    ...forward.document,
    package: {
      ...forward.document.package,
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [{ type: "hyperlink", rId: "rId1", children: [] }],
          },
        ],
      },
    },
  };
  const undone = applyDocumentOps(changed, forward.inverse);
  expect(undone.isErr()).toBe(true);
  if (undone.isErr()) expect(undone.error.reason).toBe("stale");
});

test("resource removal checks every typed style-link alias in retained definitions", () => {
  for (const key of ["basedOn", "next", "link"] as const) {
    const retained = {
      styleId: "Consumer",
      type: "paragraph" as const,
      [key]: "Target",
    };
    const input: Document = {
      ...document,
      package: {
        ...document.package,
        styles: {
          styles: [{ styleId: "Target", type: "paragraph" }, retained],
        },
      },
    };
    const expected = packageResourcesOf(input);
    const removed = applyDocumentOp(input, {
      ...unchangedOp(input),
      resources: {
        ...expected,
        styles: { type: "present", value: { styles: [retained] } },
      },
    });
    expect(removed.isErr()).toBe(true);
    if (removed.isErr()) expect(removed.error.reason).toBe("stale");
  }
  for (const key of ["pStyle", "numStyleLink", "styleLink"] as const) {
    const abstract = {
      abstractNumId: 1,
      levels: [
        {
          ilvl: 0,
          numFmt: "decimal" as const,
          lvlText: "%1.",
          ...(key === "pStyle" ? { pStyle: "Target" } : {}),
        },
      ],
      ...(key === "pStyle" ? {} : { [key]: "Target" }),
    };
    const input: Document = {
      ...document,
      package: {
        ...document.package,
        styles: { styles: [{ styleId: "Target", type: "paragraph" }] },
        numbering: {
          abstractNums: [abstract],
          nums: [{ numId: 1, abstractNumId: 1 }],
        },
      },
    };
    const expected = packageResourcesOf(input);
    const removed = applyDocumentOp(input, {
      ...unchangedOp(input),
      resources: { ...expected, styles: { type: "omitted" } },
    });
    expect(removed.isErr()).toBe(true);
    if (removed.isErr()) expect(removed.error.reason).toBe("stale");
  }
});

test("nested image-link references prevent resource undo while header-local identities do not", () => {
  const forward = applyDocumentOp(document, imageOp(document, [1])).unwrap();
  const linked: Document = {
    ...forward.document,
    package: {
      ...forward.document.package,
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              {
                type: "hyperlink",
                href: "https://example.org",
                children: [
                  {
                    type: "run",
                    content: [
                      {
                        type: "drawing",
                        image: { type: "image", hlinkRId: "rId1" },
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    },
  };
  const refused = applyDocumentOps(linked, forward.inverse);
  expect(refused.isErr()).toBe(true);
  if (refused.isErr()) expect(refused.error.reason).toBe("stale");
  const separateScope: Document = {
    ...forward.document,
    package: {
      ...forward.document.package,
      headers: new Map([
        [
          "rIdHeader",
          {
            type: "header",
            hdrFtrType: "default",
            content: [],
            watermark: { kind: "picture", imageRId: "rId1" },
          },
        ],
      ]),
    },
  };
  const restored = applyDocumentOps(separateScope, forward.inverse).unwrap();
  expect(restored.document.package.headers).toBe(separateScope.package.headers);
  expect(restored.document.package.relationships).toBeUndefined();
});

test("new style and numbering imports refuse missing dependencies without importing partial resources", () => {
  for (const key of ["basedOn", "next", "link"] as const) {
    const expected = packageResourcesOf(document);
    const result = applyDocumentOp(document, {
      ...unchangedOp(document),
      resources: {
        ...expected,
        styles: {
          type: "present",
          value: {
            styles: [
              { styleId: "Consumer", type: "paragraph", [key]: "Missing" },
            ],
          },
        },
      },
    });
    expect(result.isErr()).toBe(true);
    if (result.isErr()) expect(result.error.reason).toBe("structureMismatch");
    expect(document.package.styles).toBeUndefined();
  }
  const expected = packageResourcesOf(document);
  const result = applyDocumentOp(document, {
    ...unchangedOp(document),
    resources: {
      ...expected,
      numbering: {
        type: "present",
        value: {
          abstractNums: [
            { abstractNumId: 1, styleLink: "Missing", levels: [] },
          ],
          nums: [{ numId: 1, abstractNumId: 1 }],
        },
      },
    },
  });
  expect(result.isErr()).toBe(true);
  if (result.isErr()) expect(result.error.reason).toBe("structureMismatch");
  expect(document.package.numbering).toBeUndefined();
});

test("a note or comment part's relationships change as one entry, survive JSON and undo exactly", () => {
  const chart = (id: string, target: string): Relationship => ({
    id,
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
    target,
  });
  const seeded: Document = {
    ...document,
    package: {
      ...document.package,
      annotationRelationships: new Map([
        ["footnotes", new Map([["rId1", chart("rId1", "charts/chart1.xml")]])],
      ]),
    },
  };
  const after: Document = {
    ...seeded,
    package: {
      ...seeded.package,
      annotationRelationships: new Map([
        ...(seeded.package.annotationRelationships ?? []),
        ["comments", new Map([["rId2", chart("rId2", "charts/chart2.xml")]])],
      ]),
    },
  };
  const op = jsonTransport(
    captureDocumentOp(packageResourcesOpOf({ before: seeded, after })),
  );
  if (op.type !== DOCUMENT_OP_TYPES.SET_PACKAGE_RESOURCES)
    throw new TypeError("Capture changed the resource operation type.");
  // Only the changed part travels; the footnotes part's entry stays home.
  expect(op.annotationRelationships?.entries.map(({ key }) => key)).toEqual([
    "comments",
  ]);
  expect(unchangedOp(seeded).annotationRelationships).toBeUndefined();
  const forward = applyDocumentOp(seeded, op).unwrap();
  assertExactModel(forward.document, after);
  const undo = applyDocumentOps(
    forward.document,
    jsonTransport(forward.inverse.map(captureDocumentOp)),
  ).unwrap();
  assertExactModel(undo.document, seeded);
  // A part the model does not keep, or a repeated id, refuses.
  const entry = op.annotationRelationships?.entries.at(0);
  if (entry?.next.type !== "present")
    throw new TypeError("Missing the comments part's relationships.");
  const relationship = entry.next.value.at(0);
  if (relationship === undefined)
    throw new TypeError("Missing the comments part's relationship.");
  for (const bad of [
    { ...entry, key: "header1" },
    {
      ...entry,
      next: { ...entry.next, value: [relationship, relationship] },
    },
  ])
    expect(
      applyDocumentOp(seeded, {
        ...op,
        annotationRelationships: {
          expected: "present",
          next: "present",
          entries: [bad],
        },
      }).isErr(),
    ).toBe(true);
  // A header's or a footer's part is keyed by the relationship naming it.
  for (const key of ["header:rIdHeader1", "footer:rIdFooter1"])
    expect(
      applyDocumentOp(seeded, {
        ...op,
        annotationRelationships: {
          expected: "present",
          next: "present",
          entries: [{ ...entry, key }],
        },
      })
        .unwrap()
        .document.package.annotationRelationships?.get(key)
        ?.get(relationship.id),
    ).toEqual(relationship);
});

test("removing a header removes its part's relationships, undo restores them, and a header reusing its id starts with none", () => {
  const chart: Relationship = {
    id: "rId1",
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
    target: "charts/chart1.xml",
  };
  const created = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
    sectionIndex: 0,
    story: { kind: "header", rId: "rIdHeader" },
    referenceType: "default",
    content: [{ type: "paragraph", paraId: "00000002", content: [] }],
  }).unwrap().document;
  const held: Document = {
    ...created,
    package: {
      ...created.package,
      annotationRelationships: new Map([
        ["header:rIdHeader", new Map([["rId1", chart]])],
        ["footnotes", new Map([["rId1", chart]])],
      ]),
    },
  };
  const removed = applyDocumentOp(held, {
    type: DOCUMENT_OP_TYPES.REMOVE_HEADER_FOOTER,
    sectionIndex: 0,
    story: { kind: "header", rId: "rIdHeader" },
    referenceType: "default",
  }).unwrap();
  // The header's table goes with it; another part's stays.
  expect([
    ...(removed.document.package.annotationRelationships?.keys() ?? []),
  ]).toEqual(["footnotes"]);
  const undone = applyDocumentOps(
    removed.document,
    jsonTransport(removed.inverse.map(captureDocumentOp)),
  ).unwrap();
  assertExactModel(undone.document, held);
  // Redone, the table goes again.
  const redone = applyDocumentOps(
    undone.document,
    jsonTransport(undone.inverse.map(captureDocumentOp)),
  ).unwrap();
  assertExactModel(redone.document, removed.document);
  const reused = applyDocumentOp(redone.document, {
    type: DOCUMENT_OP_TYPES.CREATE_HEADER_FOOTER,
    sectionIndex: 0,
    story: { kind: "header", rId: "rIdHeader" },
    referenceType: "default",
    content: [{ type: "paragraph", paraId: "00000003", content: [] }],
  }).unwrap().document;
  expect(reused.package.headers?.has("rIdHeader")).toBe(true);
  expect(reused.package.annotationRelationships?.has("header:rIdHeader")).toBe(
    false,
  );
});
