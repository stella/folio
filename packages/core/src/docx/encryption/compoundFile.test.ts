import { describe, expect, test } from "bun:test";

import {
  buildCompoundFile,
  compoundFileWithoutPackage,
} from "./__tests__/compoundFiles";
import {
  COMPOUND_FILE_CONTENTS,
  compoundFileContents,
  openCompoundFile,
} from "./compoundFile";

describe("openCompoundFile FAT sector list", () => {
  test("opens a file whose FAT sector is listed once", () => {
    const reader = openCompoundFile(buildCompoundFile({ fatSectorRefs: [0] }));
    expect(reader.readStream("/EncryptionInfo")).toBeNull();
  });

  test("refuses a FAT sector listed more than once", () => {
    expect(() =>
      openCompoundFile(buildCompoundFile({ fatSectorRefs: [0, 0] })),
    ).toThrow(/FAT sector 0 listed more than once/);
  });

  test("refuses repeated FAT sectors listed through DIFAT sectors", () => {
    const fatSectorRefs = Array.from({ length: 4 * 1023 }, () => 0);
    expect(() =>
      openCompoundFile(buildCompoundFile({ fatSectorRefs })),
    ).toThrow(/FAT sector/);
  });

  test("refuses a FAT sector count above the sectors the file holds", () => {
    expect(() =>
      openCompoundFile(
        buildCompoundFile({
          fatSectorRefs: [0],
          declaredFatSectors: 0x10_00_00,
        }),
      ),
    ).toThrow(/FAT sector count/);
  });
});

describe("compoundFileContents", () => {
  test("names a compound file that reads whole without the encrypted streams another format", () => {
    expect(compoundFileContents(compoundFileWithoutPackage())).toBe(
      COMPOUND_FILE_CONTENTS.otherFormat,
    );
  });

  test("names a compound file cut off after its signature unreadable", () => {
    expect(compoundFileContents(compoundFileWithoutPackage().slice(0, 8))).toBe(
      COMPOUND_FILE_CONTENTS.unreadable,
    );
  });

  test("names a compound file whose directory siblings loop unreadable", () => {
    const looped = compoundFileWithoutPackage();
    const view = new DataView(looped.buffer);
    // The root entry (sector 1) names itself as its child and left sibling.
    const root = 2 * 4096;
    view.setUint32(root + 68, 0, true);
    view.setUint32(root + 76, 0, true);
    expect(compoundFileContents(looped)).toBe(
      COMPOUND_FILE_CONTENTS.unreadable,
    );
  });
});
