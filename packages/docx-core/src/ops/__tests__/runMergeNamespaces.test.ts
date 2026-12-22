import { expect, test } from "bun:test";

import type { ForeignNamespace, Run } from "../../model/document";
import { runsMergeable } from "../runMerge";

test("merging a run preserves its attribute compatibility independent of prefix spelling", () => {
  const run = (foreignNamespace: ForeignNamespace): Run => ({
    type: "run",
    content: [{ type: "text", text: "A" }],
    preservedAttributes: [
      { name: "f", value: "1", namespace: "urn:f", foreignNamespace },
    ],
  });
  const first = run({ preferredPrefix: "x", compatibility: "required" });
  for (const preferredPrefix of ["x", "other"]) {
    expect(
      runsMergeable(
        first,
        run({ preferredPrefix, compatibility: "ignorable" }),
      ),
    ).toBe(false);
    expect(
      runsMergeable(first, run({ preferredPrefix, compatibility: "required" })),
    ).toBe(true);
  }
});
