import { expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "../../../model/content";
import type { Document } from "../../../model/document";
import { createClient } from "../client";
import { createSequencer } from "../sequencer";

/*
 * The sequencer and every client validate restored markup against the
 * package's reader captures, so both refuse a package that states none
 * when they are built, not at the first batch that restores markup.
 */

const UNREAD = "reader's captures";

const document = (
  readerCaptures: typeof NO_READER_CAPTURES | undefined,
): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [{ type: "run", content: [{ type: "text", text: "text" }] }],
        },
      ],
    },
    ...(readerCaptures === undefined ? {} : { readerCaptures }),
  },
});

test("a sequencer refuses a package that states no reader captures", () => {
  expect(() => createSequencer(document(undefined))).toThrow(UNREAD);
  expect(createSequencer(document(NO_READER_CAPTURES)).headRev).toBe(0);
});

test("a client refuses a package that states no reader captures", () => {
  expect(() => createClient(document(undefined))).toThrow(UNREAD);
  expect(createClient(document(NO_READER_CAPTURES)).headRev).toBe(0);
});
