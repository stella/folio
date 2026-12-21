import { panic } from "better-result";
import {
  afterEach,
  beforeEach,
  describe,
  expect,
  setDefaultTimeout,
  test,
} from "bun:test";
import {
  link,
  mkdir,
  readdir,
  readFile,
  rm,
  symlink,
  writeFile,
} from "node:fs/promises";
import path from "node:path";

import { ZipArchive } from "@stll/docx-core/zip";
import { FolioDocxReviewer } from "@stll/folio-core/server";

import { DISK_SYNC_TEST_TIMEOUT_MS } from "../../../test/disk-sync-timeout";
import {
  CONTRACT_PARAGRAPHS,
  makeTempDir,
  writeDocx,
} from "./__tests__/fixtures";
import { fileVersionOf } from "./document";
import { CLI_READ_BOUNDS, executeReadTool } from "./execute-read";
import { executeWriteTool, type WriteOptions } from "./execute-write";
import { stagePathFor } from "./journal";
import { acquireLease } from "./lock";
import { findFileTool } from "./registry";
import { pruneBackups } from "./transaction";

setDefaultTimeout(DISK_SYNC_TEST_TIMEOUT_MS);

let dir = "";
let cleanup: () => Promise<void> = () => Promise.resolve();
let file = "";

beforeEach(async () => {
  ({ dir, cleanup } = await makeTempDir());
  file = await writeDocx(dir, "contract.docx", CONTRACT_PARAGRAPHS);
});

afterEach(async () => {
  await cleanup();
});

const DATE = "2026-01-02T03:04:05Z";

const options = (overrides: Partial<WriteOptions> = {}): WriteOptions => ({
  destination: { type: "inPlace" },
  scope: { type: "unrestricted" },
  author: "Reviewer",
  date: DATE,
  repack: "refuse",
  force: false,
  sourcePrecondition: "required",
  txId: undefined,
  journalPath: undefined,
  mode: "tracked-changes",
  ...overrides,
});

const versionOf = async (filePath: string): Promise<string> =>
  fileVersionOf(new Uint8Array(await readFile(filePath)));

type WriteCall = {
  overrides?: Partial<WriteOptions>;
  /** `current` (the default) reads the source's version now; `none` names none. */
  fileVersion?: string;
  source?: string;
};

const write = async (
  toolName: string,
  args: Record<string, unknown>,
  { overrides = {}, fileVersion = "current", source = file }: WriteCall = {},
) => {
  const tool = findFileTool(toolName);
  if (!tool) throw new Error(`${toolName} is not registered`);
  let version: string | undefined = fileVersion;
  if (fileVersion === "current") version = await versionOf(source);
  if (fileVersion === "none") version = undefined;
  return await executeWriteTool(
    tool,
    { path: source, fileVersion: version, args },
    options(overrides),
  );
};

const REPLACE_FIFTY = {
  operations: [
    {
      type: "replaceInBlock",
      blockId: "10000002",
      find: "$50",
      replace: "$500",
    },
  ],
};

const reopen = async (filePath: string): Promise<FolioDocxReviewer> => {
  const bytes = new Uint8Array(await readFile(filePath));
  return await FolioDocxReviewer.fromBuffer(bytes.buffer);
};

describe("suggest_changes in place", () => {
  test("commits a selective save with a backup, a journal line, and stamped revisions", async () => {
    const before = await versionOf(file);

    const receipt = (await write("suggest_changes", REPLACE_FIFTY)).unwrap();

    expect(receipt["status"]).toBe("committed");
    expect(receipt["fromVersion"]).toBe(before);
    expect(receipt["fileVersion"]).toBe(await versionOf(file));
    expect(receipt["saveStrategy"]).toBe("selective");
    expect(receipt["changedParts"]).toEqual([
      { part: "word/document.xml", change: "modified" },
    ]);
    expect(await versionOf(String(receipt["backup"]))).toBe(before);
    const changes = (await reopen(file)).getChanges();
    expect(changes.map(({ author, date }) => [author, date])).toEqual([
      ["Reviewer", DATE],
      ["Reviewer", DATE],
    ]);
    const journal = await readFile(
      path.join(dir, ".folio", "journal.jsonl"),
      "utf8",
    );
    expect(journal).toContain(
      `"toVersion":"${String(receipt["fileVersion"])}"`,
    );
    expect((await readdir(dir)).toSorted()).toEqual([
      ".folio",
      "contract.docx",
    ]);
  });

  test("replays a committed txId and refuses its reuse for another request", async () => {
    const first = (
      await write("suggest_changes", REPLACE_FIFTY, {
        overrides: { txId: "tx-1" },
      })
    ).unwrap();
    const after = await versionOf(file);

    const replayed = (
      await write("suggest_changes", REPLACE_FIFTY, {
        overrides: { txId: "tx-1" },
      })
    ).unwrap();
    const conflict = await write(
      "suggest_changes",
      { operations: [{ type: "deleteBlock", blockId: "10000004" }] },
      { overrides: { txId: "tx-1" } },
    );

    expect(replayed).toEqual({ ...first, status: "replayed" });
    expect(await versionOf(file)).toBe(after);
    expect(conflict.isErr() && conflict.error.code).toBe(
      "transaction_conflict",
    );
  });
});

type ReadBlock = { blockId: string; text: string; blockIdSource: string };

const readBlocks = async (filePath: string): Promise<ReadBlock[]> => {
  const tool = findFileTool("read_document");
  if (!tool) throw new Error("read_document is not registered");
  const read = (
    await executeReadTool(tool, { path: filePath, args: {} }, CLI_READ_BOUNDS)
  ).unwrap();
  return (read.result as { blocks: ReadBlock[] }).blocks;
};

describe("block ids of a file without paragraph ids", () => {
  const UNIDENTIFIED = [
    { text: "The Supplier shall deliver." },
    { text: "The Supplier is liable up to $50." },
    { text: "Notices go to the Supplier." },
  ];

  const renameIn = (blockId: string) => ({
    type: "replaceInBlock",
    blockId,
    find: "Supplier",
    replace: "Provider",
  });

  test("survive a tracked edit, so the next call on that paragraph needs no re-read", async () => {
    const source = await writeDocx(dir, "plain.docx", UNIDENTIFIED);
    const before = await readBlocks(source);
    expect(before.map(({ blockIdSource }) => blockIdSource)).toEqual([
      "synthetic",
      "synthetic",
      "synthetic",
    ]);
    const [first, liability] = before;
    if (first === undefined || liability === undefined)
      throw new Error("fixture blocks missing");

    const renamed = (
      await write(
        "suggest_changes",
        { operations: [renameIn(liability.blockId)] },
        { source },
      )
    ).unwrap();
    const commented = await write(
      "add_comment",
      { blockId: liability.blockId, text: "Cap seems low." },
      { source },
    );
    const again = await write(
      "suggest_changes",
      { operations: [renameIn(first.blockId)] },
      { source },
    );

    expect(renamed["saveStrategy"]).toBe("selective");
    expect(commented.isOk()).toBe(true);
    expect(again.isOk()).toBe(true);
    const after = await readBlocks(source);
    expect(after.map(({ blockId }) => blockId)).toEqual(
      before.map(({ blockId }) => blockId),
    );
    expect(
      after.every(({ blockIdSource }) => blockIdSource === "package"),
    ).toBe(true);
  });

  test("survive a paragraph inserted before them", async () => {
    const source = await writeDocx(dir, "plain.docx", UNIDENTIFIED);
    const before = await readBlocks(source);
    const [first, , notices] = before;
    if (first === undefined || notices === undefined)
      throw new Error("fixture blocks missing");

    (
      await write(
        "suggest_changes",
        {
          operations: [
            {
              type: "insertAfterBlock",
              blockId: first.blockId,
              text: "A new clause.",
            },
          ],
        },
        { source, overrides: { repack: "allow" } },
      )
    ).unwrap();
    const renamed = await write(
      "suggest_changes",
      { operations: [renameIn(notices.blockId)] },
      { source },
    );

    expect(renamed.isOk()).toBe(true);
    const after = await readBlocks(source);
    expect(
      after
        .filter(({ text }) => text !== "A new clause.")
        .map(({ blockId }) => blockId),
    ).toEqual(before.map(({ blockId }) => blockId));
  });
});

describe("refusals leave the file untouched", () => {
  const cases: [string, () => ReturnType<typeof write>, string][] = [
    [
      "stale version",
      () =>
        write("suggest_changes", REPLACE_FIFTY, {
          fileVersion: "0".repeat(64),
        }),
      "stale_version",
    ],
    [
      "no fileVersion",
      () => write("suggest_changes", REPLACE_FIFTY, { fileVersion: "none" }),
      "invalid_input",
    ],
    [
      "stale block",
      () =>
        write("suggest_changes", {
          operations: [
            {
              type: "replaceInBlock",
              blockId: "10000002",
              find: "$50",
              replace: "$5",
              precondition: {
                blockContentHash: "55555555555555555555555555555555",
              },
            },
          ],
        }),
      "stale_target",
    ],
    [
      "ambiguous find",
      () =>
        write("suggest_changes", {
          operations: [
            {
              type: "replaceInBlock",
              blockId: "10000002",
              find: "e",
              replace: "E",
            },
          ],
        }),
      "ambiguous_target",
    ],
    [
      "structural edit without --allow-repack",
      () =>
        write("suggest_changes", {
          operations: [
            {
              type: "insertTable",
              blockId: "10000004",
              rows: [["New", "clause"]],
            },
          ],
        }),
      "repack_required",
    ],
    [
      "unknown comment",
      () => write("reply_comment", { commentId: "404", text: "?" }),
      "not_found",
    ],
    [
      "unknown change",
      () => write("resolve_changes", { action: "accept", ids: ["9"] }),
      "not_found",
    ],
    [
      "nothing to accept",
      () => write("resolve_changes", { action: "accept", all: true }),
      "operation_rejected",
    ],
    [
      "tracked acceptance",
      () =>
        write("resolve_changes", {
          action: "accept",
          all: true,
          tracked: true,
        }),
      "invalid_input",
    ],
    [
      "ids and all together",
      () =>
        write("resolve_changes", { action: "accept", all: true, ids: ["1"] }),
      "invalid_input",
    ],
    [
      "unsafe txId",
      () =>
        write("suggest_changes", REPLACE_FIFTY, {
          overrides: { txId: "../escape" },
        }),
      "invalid_input",
    ],
  ];

  test.each(cases)("%s", async (_name, run, code) => {
    const before = await versionOf(file);

    const result = await run();

    expect(result.isErr() && result.error.code).toBe(code);
    expect(await versionOf(file)).toBe(before);
  });

  test("a held lease refuses unless forced", async () => {
    const other = (
      await acquireLease({ documentPath: file, txId: "editor", force: false })
    ).unwrap();

    const refused = await write("suggest_changes", REPLACE_FIFTY);
    const forced = await write("suggest_changes", REPLACE_FIFTY, {
      overrides: { force: true },
    });

    expect(refused.isErr() && refused.error.code).toBe("locked");
    expect(forced.isOk()).toBe(true);
    await other.release();
  });
});

const toFile = (
  target: string,
  extra: { overwrite?: boolean; expectedVersion?: string } = {},
) => ({
  overrides: {
    destination: {
      type: "file" as const,
      path: target,
      overwrite: extra.overwrite ?? false,
      expectedVersion: extra.expectedVersion,
    },
  },
});

test("compare_documents forwards cleared-reference warnings in its file receipt", async () => {
  const leading = { paraId: "11000001", text: "Leading anchor" };
  const middle = { paraId: "11000003", text: "Middle anchor" };
  const trailing = { paraId: "11000005", text: "Trailing anchor" };
  const source = await writeDocx(dir, "warning-base.docx", [
    leading,
    { paraId: "11000002", text: "Removed original" },
    middle,
    trailing,
  ]);
  const styleId = "UndefinedInsertionStyle";
  const baseZip = await ZipArchive.read(await readFile(source));
  const stylesPart =
    baseZip.entry("word/styles.xml") ?? panic("Fixture lost its styles part");
  const stylesXml = await stylesPart.text();
  baseZip.set(
    "word/styles.xml",
    stylesXml.replace(
      "</w:styles>",
      `<w:style w:type="paragraph" w:styleId="${styleId}"><w:name w:val="Collision style"/><w:rPr><w:b/></w:rPr></w:style></w:styles>`,
    ),
  );
  await writeFile(source, await baseZip.generate({ compression: "store" }));
  const revisedPath = await writeDocx(dir, "warning-revised.docx", [
    leading,
    middle,
    { paraId: "12000004", text: "Replacement", style: styleId },
    trailing,
  ]);
  const revised = await reopen(revisedPath);
  const revisedSnapshot = revised.snapshot();
  const insertion =
    revisedSnapshot.blocks.find(({ text }) => text === "Replacement") ??
    panic("Fixture lost its insertion block");
  const anchor =
    revisedSnapshot.anchors[insertion.id] ??
    panic("Fixture lost its insertion anchor");
  const receipt = (
    await write(
      "compare_documents",
      { revisedPath, revisedFileVersion: await versionOf(revisedPath) },
      { source, ...toFile(path.join(dir, "warning-redline.docx")) },
    )
  ).unwrap();
  expect(receipt["result"]).toMatchObject({
    skipped: [],
    referenceWarnings: [
      {
        kind: "style",
        id: styleId,
        paragraphPosition: anchor.from,
        story: { type: "main" },
      },
    ],
  });
});

describe("compare_documents across a table", () => {
  type Row = [string, string];
  const tableOf = (rows: readonly Row[]) => ({
    rows: rows.map((cells) => cells.map((text) => [{ text }])),
  });
  const BASE_ROWS: Row[] = Array.from({ length: 10 }, (_, index) => [
    `Term ${index}`,
    `Definition ${index}.`,
  ]);
  // Rows 3 and 6 removed, two rows added in their place, one cell edited:
  // the row count stays the same.
  const REVISED_ROWS: Row[] = BASE_ROWS.flatMap((row, index): Row[] => {
    if (index === 3 || index === 6) return [];
    const kept: Row = index === 4 ? [row[0], "Definition 4, amended."] : row;
    return index === 1 || index === 7
      ? [kept, [`Added term ${index}`, `Added definition ${index}.`]]
      : [kept];
  });
  const document = (rows: readonly Row[]) => [
    { text: "Definitions" },
    tableOf(rows),
    { text: "Closing paragraph." },
  ];
  const gridsOf = async (reviewer: FolioDocxReviewer) => {
    const zip = await ZipArchive.read(await reviewer.toBuffer());
    const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
    return (xml.match(/<w:tbl[ >][\s\S]*?<\/w:tbl>/g) ?? []).map((table) =>
      (table.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((row) =>
        (row.match(/<w:tc[ >][\s\S]*?<\/w:tc>/g) ?? []).map((cell) =>
          [...cell.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)]
            .map(([, text]) => text)
            .join(""),
        ),
      ),
    );
  };

  test("writes added and removed rows as tracked rows that resolve to each version", async () => {
    const source = await writeDocx(dir, "table-base.docx", document(BASE_ROWS));
    const revisedPath = await writeDocx(
      dir,
      "table-revised.docx",
      document(REVISED_ROWS),
    );
    const out = path.join(dir, "table-redline.docx");
    const receipt = (
      await write(
        "compare_documents",
        { revisedPath, revisedFileVersion: await versionOf(revisedPath) },
        { source, ...toFile(out) },
      )
    ).unwrap();
    expect(receipt["result"]).toMatchObject({
      skipped: [],
      verification: { status: "verified" },
    });

    const redline = await reopen(out);
    const rowChanges = redline
      .getChanges()
      .filter(({ type }) => type === "rowInserted" || type === "rowDeleted")
      .map(({ type }) => type)
      .toSorted();
    expect(rowChanges).toEqual([
      "rowDeleted",
      "rowDeleted",
      "rowInserted",
      "rowInserted",
    ]);
    const accepted = await reopen(out);
    accepted.acceptAll();
    expect(await gridsOf(accepted)).toEqual([REVISED_ROWS]);
    const rejected = await reopen(out);
    rejected.rejectAll();
    expect(await gridsOf(rejected)).toEqual([BASE_ROWS]);
  });
});

describe("destinations", () => {
  test("-o never touches the source", async () => {
    const out = path.join(dir, "out.docx");
    const source = await versionOf(file);

    const receipt = (
      await write("suggest_changes", REPLACE_FIFTY, toFile(out))
    ).unwrap();

    expect(receipt["source"]).toEqual({ path: file, fileVersion: source });
    expect(await versionOf(file)).toBe(source);
    expect((await reopen(out)).getChanges().length).toBe(2);
  });

  test("replacing an existing file needs --overwrite and its version, and backs it up", async () => {
    const out = await writeDocx(dir, "out.docx", [
      { text: "Occupied.", paraId: "20000001" },
    ]);
    const occupied = await versionOf(out);

    const refused = await write("suggest_changes", REPLACE_FIFTY, toFile(out));
    const unversioned = await write(
      "suggest_changes",
      REPLACE_FIFTY,
      toFile(out, { overwrite: true }),
    );
    const stale = await write(
      "suggest_changes",
      REPLACE_FIFTY,
      toFile(out, { overwrite: true, expectedVersion: "0".repeat(64) }),
    );
    expect(refused.isErr() && refused.error.code).toBe("destination_exists");
    expect(unversioned.isErr() && unversioned.error.code).toBe("invalid_input");
    expect(stale.isErr() && stale.error.code).toBe("stale_version");
    expect(await versionOf(out)).toBe(occupied);

    const replaced = (
      await write(
        "suggest_changes",
        REPLACE_FIFTY,
        toFile(out, { overwrite: true, expectedVersion: occupied }),
      )
    ).unwrap();

    expect(replaced["backup"]).toBe(
      path.join(dir, ".folio", "backups", "out.docx", `${occupied}.docx`),
    );
    expect(await versionOf(String(replaced["backup"]))).toBe(occupied);
  });

  test("refuses destinations that are not a plain .docx or that alias an input", async () => {
    await writeFile(path.join(dir, "notes.txt"), "keep");
    const revised = await writeDocx(dir, "revised.docx", CONTRACT_PARAGRAPHS);
    await symlink(file, path.join(dir, "alias.docx"));
    await symlink(
      path.join(dir, "notes.txt"),
      path.join(dir, "disguised.docx"),
    );
    await symlink(revised, path.join(dir, "revised-alias.docx"));
    await link(file, path.join(dir, "hardlink.docx"));
    await mkdir(path.join(dir, ".folio"));

    const cases: [string, string][] = [
      [path.join(dir, "notes.txt"), "invalid_destination"],
      [path.join(dir, ".hidden.docx"), "invalid_destination"],
      [path.join(dir, ".folio", "journal.docx"), "invalid_destination"],
      [path.join(dir, "alias.docx"), "invalid_destination"],
      [path.join(dir, "hardlink.docx"), "invalid_destination"],
      [path.join(dir, "disguised.docx"), "invalid_destination"],
    ];
    for (const [target, code] of cases) {
      const result = await write(
        "suggest_changes",
        REPLACE_FIFTY,
        toFile(target, { overwrite: true }),
      );
      expect([target, result.isErr() && result.error.code]).toEqual([
        target,
        code,
      ]);
    }
    const redlineOntoRevised = await write(
      "compare_documents",
      { revisedPath: revised },
      toFile(path.join(dir, "revised-alias.docx"), { overwrite: true }),
    );
    expect(redlineOntoRevised.isErr() && redlineOntoRevised.error.code).toBe(
      "invalid_destination",
    );
    expect(await readFile(path.join(dir, "notes.txt"), "utf8")).toBe("keep");
  });

  test("refuses an in-place write to a file with other hard links", async () => {
    await link(file, path.join(dir, "second-name.docx"));

    const result = await write("suggest_changes", REPLACE_FIFTY);

    expect(result.isErr() && result.error.code).toBe("unsafe_path");
  });

  test("a full repack is reported when allowed", async () => {
    const receipt = (
      await write(
        "suggest_changes",
        {
          operations: [
            {
              type: "insertTable",
              blockId: "10000004",
              rows: [["New", "clause"]],
            },
          ],
        },
        { overrides: { repack: "allow" } },
      )
    ).unwrap();

    expect(receipt["saveStrategy"]).toBe("full-repack");
    expect(receipt["repackReason"]).toBe("structuralChange");
  });
});

describe("sidecar boundary", () => {
  test("refuses a .folio symlink that points outside, writing nothing", async () => {
    const { dir: elsewhere, cleanup: cleanupElsewhere } = await makeTempDir();
    try {
      await symlink(elsewhere, path.join(dir, ".folio"));
      const before = await versionOf(file);

      const result = await write("suggest_changes", REPLACE_FIFTY);

      expect(result.isErr() && result.error.code).toBe("unsafe_path");
      expect(await versionOf(file)).toBe(before);
      expect(await readdir(elsewhere)).toEqual([]);
    } finally {
      await cleanupElsewhere();
    }
  });

  test("keeps backups per document and caps each document separately", async () => {
    const other = await writeDocx(dir, "other.docx", CONTRACT_PARAGRAPHS);
    (await write("suggest_changes", REPLACE_FIFTY)).unwrap();
    (await write("suggest_changes", REPLACE_FIFTY, { source: other })).unwrap();
    (await write("resolve_changes", { action: "accept", all: true })).unwrap();
    const backups = path.join(dir, ".folio", "backups");

    expect((await readdir(backups)).toSorted()).toEqual([
      "contract.docx",
      "other.docx",
    ]);
    expect((await readdir(path.join(backups, "contract.docx"))).length).toBe(2);
    expect((await readdir(path.join(backups, "other.docx"))).length).toBe(1);

    (await pruneBackups(path.join(backups, "contract.docx"), 1)).unwrap();
    expect((await readdir(path.join(backups, "contract.docx"))).length).toBe(1);
    expect((await readdir(path.join(backups, "other.docx"))).length).toBe(1);
  });
});

describe("resolve_changes", () => {
  test("accepts by id and then all remaining", async () => {
    (await write("suggest_changes", REPLACE_FIFTY)).unwrap();
    const [first] = (await reopen(file)).getChanges();
    if (!first) throw new Error("no change to accept");

    const byId = (
      await write("resolve_changes", {
        action: "accept",
        ids: [String(first.id)],
      })
    ).unwrap();
    const rest = (
      await write("resolve_changes", { action: "reject", all: true })
    ).unwrap();

    expect(byId["result"]).toEqual({
      action: "accept",
      resolved: [String(first.id)],
      remaining: 1,
    });
    expect(rest["result"]).toEqual({
      action: "reject",
      resolved: 1,
      remaining: 0,
    });
    expect((await reopen(file)).getContent().map(({ text }) => text)).toContain(
      "The buyer pays  on signing.",
    );
  });
});

describe("resolve_changes with a change the document keeps", () => {
  const KEPT = {
    id: 900,
    part: { type: "styles" },
    reason: "unsupported",
    element: "w:rPrChange",
    message: expect.any(String),
  };

  beforeEach(async () => {
    const zip = await ZipArchive.read(await readFile(file));
    const styles = await zip.entry("word/styles.xml")?.text();
    if (styles === undefined) throw new Error("The fixture has styles.");
    zip.set(
      "word/styles.xml",
      styles.replace(
        '<w:name w:val="Normal"/>',
        '<w:name w:val="Normal"/><w:rPr><w:b/><w:rPrChange w:id="900" w:author="Other Author"><w:rPr/></w:rPrChange></w:rPr>',
      ),
    );
    await writeFile(file, await zip.generate({ compression: "store" }));
  });

  test("counts it as remaining and says why", async () => {
    (await write("suggest_changes", REPLACE_FIFTY)).unwrap();
    const all = (
      await write("resolve_changes", { action: "accept", all: true })
    ).unwrap();
    expect(all["result"]).toEqual({
      action: "accept",
      resolved: 2,
      remaining: 1,
      skipped: [KEPT],
    });
    expect((await reopen(file)).getChanges()).toMatchObject([
      { id: 900, type: "unsupported", part: { type: "styles" } },
    ]);
  });

  test("does not call the document free of changes when it is all there is", async () => {
    const before = await versionOf(file);
    const all = await write("resolve_changes", { action: "reject", all: true });
    expect(all.isErr() && all.error).toMatchObject({
      code: "operation_rejected",
      message:
        "No pending tracked change can be resolved; nothing was written.",
      details: { skipped: [KEPT] },
    });
    const one = await write("resolve_changes", {
      action: "reject",
      ids: ["900"],
    });
    expect(one.isErr() && one.error).toMatchObject({
      code: "operation_rejected",
      message:
        "Change 900 is kept as it is and cannot be resolved; nothing was written.",
    });
    expect(await versionOf(file)).toBe(before);
  });
});

describe("resolve_changes with an id two parts hold", () => {
  /** Give the package a header whose custom XML range start carries `id`. */
  const addHeaderRange = async (id: number) => {
    const zip = await ZipArchive.read(await readFile(file));
    const text = async (partPath: string) => {
      const found = await zip.entry(partPath)?.text();
      if (found === undefined) throw new Error(`The fixture has ${partPath}.`);
      return found;
    };
    const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    zip.set(
      "word/header1.xml",
      `<w:hdr xmlns:w="${w}"><w:customXmlInsRangeStart w:id="${id}" w:author="Other Author"/>` +
        `<w:customXmlInsRangeEnd w:id="${id}"/><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:hdr>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      (await text("word/_rels/document.xml.rels")).replace(
        "</Relationships>",
        '<Relationship Id="rIdHeaderRange" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>',
      ),
    );
    zip.set(
      "[Content_Types].xml",
      (await text("[Content_Types].xml")).replace(
        "</Types>",
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
      ),
    );
    await writeFile(file, await zip.generate({ compression: "store" }));
  };

  test("refuses the bare id, naming both parts, and writes nothing", async () => {
    (await write("suggest_changes", REPLACE_FIFTY)).unwrap();
    const [first] = (await reopen(file)).getChanges();
    if (!first) throw new Error("no change to resolve");
    await addHeaderRange(first.id);
    const parts = (await reopen(file))
      .getChanges()
      .filter(({ id }) => id === first.id)
      .map(({ part }) => part);
    expect(parts).toEqual([
      { type: "story", story: { type: "main" } },
      {
        type: "story",
        story: { type: "header", relationshipId: "rIdHeaderRange" },
      },
    ]);

    const before = await versionOf(file);
    const accepted = await write("resolve_changes", {
      action: "accept",
      ids: [String(first.id)],
    });
    expect(accepted.isErr() && accepted.error).toMatchObject({
      code: "ambiguous_target",
      message: `Change ${first.id} is in the body and the header rIdHeaderRange; pass the change from getChanges() to name its part. Nothing was written.`,
      details: { id: first.id, parts },
    });
    expect(await versionOf(file)).toBe(before);
  });
});

describe("resolve_changes --tracked", () => {
  test("records each rejection as the author's reversing change", async () => {
    (
      await write("suggest_changes", REPLACE_FIFTY, {
        overrides: { author: "Other Author" },
      })
    ).unwrap();
    const proposed = (await reopen(file)).getChanges();
    expect(proposed.map(({ author }) => author)).toEqual([
      "Other Author",
      "Other Author",
    ]);
    const rejected = (
      await write("resolve_changes", {
        action: "reject",
        ids: proposed.map(({ id }) => String(id)),
        tracked: true,
      })
    ).unwrap();
    expect(rejected["result"]).toEqual({
      action: "reject",
      resolved: proposed.map(({ id }) => String(id)),
      remaining: 2,
    });
    const reviewer = await reopen(file);
    expect(
      reviewer.getChanges().map(({ type, author, date }) => ({
        type,
        author,
        date,
      })),
    ).toEqual([
      { type: "insertion", author: "Reviewer", date: DATE },
      { type: "deletion", author: "Reviewer", date: DATE },
    ]);
    const texts = (document: ReturnType<typeof reviewer.toResolvedDocument>) =>
      JSON.stringify(document.package.document.content);
    expect(texts(reviewer.toResolvedDocument("accept"))).toContain("$50 ");
    expect(texts(reviewer.toResolvedDocument("accept"))).not.toContain("$500");
    expect(texts(reviewer.toResolvedDocument("reject"))).toContain("$500");
  });

  test("rejecting all reverses every pending change", async () => {
    (
      await write("suggest_changes", REPLACE_FIFTY, {
        overrides: { author: "Other Author" },
      })
    ).unwrap();
    const rejected = (
      await write("resolve_changes", {
        action: "reject",
        all: true,
        tracked: true,
      })
    ).unwrap();
    expect(rejected["result"]).toEqual({
      action: "reject",
      resolved: 2,
      remaining: 2,
    });
    const reviewer = await reopen(file);
    expect(reviewer.getChanges().map(({ author }) => author)).toEqual([
      "Reviewer",
      "Reviewer",
    ]);
    const accepted = JSON.stringify(
      reviewer.toResolvedDocument("accept").package.document.content,
    );
    expect(accepted).toContain("$50 ");
    expect(accepted).not.toContain("$500");
  });
});

describe("crash recovery", () => {
  test("a later write rolls a journaled stage forward, then checks its version against the result", async () => {
    const original = await readFile(file);
    (
      await write("suggest_changes", REPLACE_FIFTY, {
        overrides: { txId: "tx-1" },
      })
    ).unwrap();
    const committed = await readFile(file);
    // Simulate a crash between the journal line and the rename.
    await rm(file);
    await writeFile(file, original);
    await writeFile(stagePathFor(file, "tx-1"), committed);
    const comment = { blockId: "10000003", text: "Confirm the rate." };

    const stale = await write("add_comment", comment);
    const next = (await write("add_comment", comment)).unwrap();

    expect(stale.isErr() && stale.error.code).toBe("stale_version");
    expect(stale.isErr() && JSON.stringify(stale.error.details)).toContain(
      '"rolledForward"',
    );
    expect(next["fromVersion"]).toBe(fileVersionOf(new Uint8Array(committed)));
    const reviewer = await reopen(file);
    expect(reviewer.getChanges().length).toBe(2);
    expect(reviewer.getComments().map(({ text }) => text)).toEqual([
      "Confirm the rate.",
    ]);
  });
});
