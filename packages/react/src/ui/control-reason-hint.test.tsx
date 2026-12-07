import { renderToString } from "react-dom/server";

/**
 * A gated control renders on the server: its reason hint emits only an empty
 * marker there (no portal, no document access) and portals the hint after
 * mount.
 */
import { expect, test } from "bun:test";

import { DefaultButton } from "./defaults/button";

const REASON = "Start editing to use this";

test("a gated button renders on the server without its hint", () => {
  const html = renderToString(
    <DefaultButton aria-label="Bold" aria-disabled disabledReason={REASON}>
      B
    </DefaultButton>,
  );
  expect({
    gated: html.includes('aria-disabled="true"'),
    marker: html.includes("<span hidden"),
    reason: html.includes(REASON),
  }).toEqual({ gated: true, marker: true, reason: false });
});
