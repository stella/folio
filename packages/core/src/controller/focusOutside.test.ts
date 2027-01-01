import { afterEach, beforeEach, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { isFocusOutside, isPressTakenByHost } from "./focusOutside";

let releaseDom = () => {};
beforeEach(() => {
  releaseDom = acquireHarnessDom();
});
afterEach(() => {
  document.body.replaceChildren();
  releaseDom();
});

const field = (parent: Node) =>
  parent.appendChild(document.createElement("input"));

test.each(["page", "shadow root"])(
  "tells an outside field from the editor's own in a %s",
  (place) => {
    const host = document.body.appendChild(document.createElement("div"));
    const parent =
      place === "page" ? host : host.attachShadow({ mode: "open" });
    const container = parent.appendChild(document.createElement("div"));
    const own = field(container);
    const beside = field(parent);
    const elsewhere = field(document.body);

    expect(isFocusOutside(container)).toBe(false);
    own.focus();
    expect(isFocusOutside(container)).toBe(false);
    beside.focus();
    expect(isFocusOutside(container)).toBe(true);
    elsewhere.focus();
    expect(isFocusOutside(container)).toBe(true);
    elsewhere.blur();
    expect(isFocusOutside(container)).toBe(false);
  },
);

test("a press the document answered itself is not the host's", () => {
  const container = document.body.appendChild(document.createElement("div"));
  const own = field(container);
  const elsewhere = field(document.body);
  const press = (defaultPrevented: boolean) =>
    isPressTakenByHost({ defaultPrevented }, [container, null]);

  own.focus();
  expect([press(false), press(true)]).toEqual([false, false]);
  elsewhere.focus();
  expect([press(false), press(true)]).toEqual([false, true]);
});
