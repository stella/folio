/**
 * Table operations and a compound suggestion's next mode ask which revision
 * and control ids a package holds through its key index, per key, so their
 * cost follows what they touch, not the document's size: none takes a census
 * of every identity in the package.
 */
import { expect, spyOn, test } from "bun:test";

import type {
  Document,
  Paragraph,
  Table,
  TableRow,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import { nextCompoundMode } from "../compoundIntent";
import { validateOpsDocument } from "../contract";
import * as identities from "../ids";
import { DOCUMENT_OP_TYPES, type DocumentOp, OP_STORIES } from "../types";

const id = (value: number) => identities.formatParaId(value);

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const row = (paraId: string): TableRow => ({
  type: "tableRow",
  cells: [{ type: "tableCell", content: [paragraph(paraId, paraId)] }],
});

const TABLE_ROWS = 3;
const FIRST_TABLE_ROW = 0x1000;
const NEW_ROW = 0x2000;
const NEW_TABLE_ROW = 0x3000;
const TERMINAL = 0x4000;

const stamp = (revision: number) => ({
  id: revision,
  author: "Reviewer",
  date: "2026-12-07T00:00:00Z",
});

const pool = (first: number) => ({
  revision: Array.from({ length: 16 }, (_, at) => first + at),
});

/** A document of `width` paragraphs, a table, and a final paragraph. */
const documentOf = (width: number): Document => {
  const table: Table = {
    type: "table",
    rows: Array.from({ length: TABLE_ROWS }, (_, index) =>
      row(id(FIRST_TABLE_ROW + index)),
    ),
  };
  return {
    package: {
      document: {
        content: [
          ...Array.from({ length: width }, (_, index) =>
            paragraph(id(index + 1), `Text ${String(index)}`),
          ),
          table,
          paragraph(id(width + 1), "Last"),
        ],
      },
    },
  };
};

/** Each operation whose id check reads the package, by the path it takes. */
const OPERATIONS = {
  "a tracked row insertion": () => ({
    type: DOCUMENT_OP_TYPES.INSERT_ROW,
    story: OP_STORIES.MAIN,
    blockId: id(FIRST_TABLE_ROW),
    at: 1,
    row: row(id(NEW_ROW)),
    revision: stamp(100),
    newIds: pool(101),
  }),
  "a tracked row deletion": () => ({
    type: DOCUMENT_OP_TYPES.DELETE_ROW,
    story: OP_STORIES.MAIN,
    blockId: id(FIRST_TABLE_ROW + 1),
    revision: stamp(200),
    newIds: pool(201),
  }),
  "a direct row insertion": () => ({
    type: DOCUMENT_OP_TYPES.INSERT_ROW,
    story: OP_STORIES.MAIN,
    blockId: id(FIRST_TABLE_ROW),
    at: 1,
    row: row(id(NEW_ROW)),
  }),
  "a direct table insertion": () => ({
    type: DOCUMENT_OP_TYPES.INSERT_TABLE,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: id(1) },
    table: { type: "table", rows: [row(id(NEW_TABLE_ROW))] },
  }),
  "a tracked table insertion at the end": (width: number) => ({
    type: DOCUMENT_OP_TYPES.INSERT_TABLE,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: id(width + 1) },
    table: { type: "table", rows: [row(id(NEW_TABLE_ROW))] },
    terminal: { beforeBlockId: id(TERMINAL) },
    revision: stamp(300),
    newIds: pool(301),
  }),
} as const satisfies Record<string, (width: number) => DocumentOp>;

type CensusCount = { calls: number; enumerated: number };

/** How many whole-package identity censuses `run` takes, and their keys. */
const censusesIn = (run: () => void): CensusCount => {
  const packageKeys = identities.packageIdentityKeys;
  let enumerated = 0;
  const census = spyOn(identities, "packageIdentityKeys").mockImplementation(
    (pkg) => {
      const listed = packageKeys(pkg);
      enumerated += listed.length;
      return listed;
    },
  );
  try {
    run();
    return { calls: census.mock.calls.length, enumerated };
  } finally {
    census.mockRestore();
  }
};

const cases = Object.entries(OPERATIONS).flatMap(([name, op]) =>
  [16, 64].map((width) => ({ name, op, width })),
);

test.each(cases)(
  "$name lists no package identities at width $width",
  ({ op, width }) => {
    const document = documentOf(width);
    // Opening the document checks its contract once, a census included.
    if (validateOpsDocument(document).isErr()) throw new Error("invalid seed");
    let applied: Document | undefined;
    const count = censusesIn(() => {
      const result = applyDocumentOp(document, op(width));
      if (result.isErr()) throw result.error;
      applied = result.value.document;
    });
    expect(applied).not.toBe(document);
    expect(count).toEqual({ calls: 0, enumerated: 0 });
  },
);

test.each([16, 64])(
  "a compound suggestion's next mode lists no package identities at width %i",
  (width) => {
    const before = documentOf(width);
    if (validateOpsDocument(before).isErr()) throw new Error("invalid seed");
    const result = applyDocumentOp(
      before,
      OPERATIONS["a tracked row insertion"](),
    );
    if (result.isErr()) throw result.error;
    const after = result.value.document;
    let next: ReturnType<typeof nextCompoundMode> | undefined;
    const count = censusesIn(() => {
      next = nextCompoundMode(
        { type: "suggesting", revision: stamp(100), newIds: pool(101) },
        before,
        after,
      );
    });
    expect(next?.isOk()).toBe(true);
    expect(count).toEqual({ calls: 0, enumerated: 0 });
  },
);
