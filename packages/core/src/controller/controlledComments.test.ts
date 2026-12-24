import { expect, test } from "bun:test";

import { createControlledComments } from "./controlledComments";

test("a host's first list for a loaded document is reported back, also after edits", () => {
  const controlled = createControlledComments();
  // The host passes no list while the document loads and its user edits it.
  controlled.absent();
  controlled.absent();
  const fetchedEarlier = { committedVersion: "load:3", requested: "[]" };
  expect(controlled.next({ ...fetchedEarlier, current: "[4,5]" })).toEqual({
    type: "report",
  });
  // Rendering it again asks for nothing.
  expect(controlled.next({ ...fetchedEarlier, current: "[4,5]" })).toEqual({
    type: "unchanged",
  });
  // A list built from that report is a request.
  expect(
    controlled.next({
      committedVersion: "load:3",
      current: "[4,5]",
      requested: "[5]",
    }),
  ).toEqual({ type: "write" });
});
