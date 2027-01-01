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

test("treats a light-DOM field slotted in the same shadow host as outside", () => {
  const host = document.body.appendChild(document.createElement("div"));
  host.tabIndex = 0;
  const slotted = field(host);
  const shadow = host.attachShadow({ mode: "open" });
  const container = shadow.appendChild(document.createElement("div"));
  const own = field(container);

  slotted.focus();
  expect(isFocusOutside(container)).toBe(true);
  expect(isPressTakenByHost({ defaultPrevented: true }, [container])).toBe(
    true,
  );

  host.focus();
  expect(isFocusOutside(container)).toBe(false);

  own.focus();
  expect(isFocusOutside(container)).toBe(false);
});

test("treats a slotted field in a nested shadow root host as outside", () => {
  const outerHost = document.body.appendChild(document.createElement("div"));
  const outerShadow = outerHost.attachShadow({ mode: "open" });
  const innerHost = outerShadow.appendChild(document.createElement("div"));
  innerHost.tabIndex = 0;
  const innerSlotted = field(innerHost);
  const innerShadow = innerHost.attachShadow({ mode: "open" });
  const container = innerShadow.appendChild(document.createElement("div"));
  const own = field(container);

  // happy-dom's ShadowRoot.activeElement throws when focus lives in an outer
  // shadow root (walks past document where host is undefined); mirror the DOM
  // spec where innerShadow.activeElement is null whenever focus is outside it.
  const origDesc = Object.getOwnPropertyDescriptor(
    Object.getPrototypeOf(innerShadow),
    "activeElement",
  );
  let focusInInnerShadow = false;
  Object.defineProperty(innerShadow, "activeElement", {
    configurable: true,
    get: () => (focusInInnerShadow ? own : null),
  });
  try {
    innerSlotted.focus();
    expect(isFocusOutside(container)).toBe(true);
    expect(isPressTakenByHost({ defaultPrevented: true }, [container])).toBe(
      true,
    );

    innerHost.focus();
    expect(isFocusOutside(container)).toBe(false);

    focusInInnerShadow = true;
    own.focus();
    expect(isFocusOutside(container)).toBe(false);
  } finally {
    if (origDesc) Object.defineProperty(innerShadow, "activeElement", origDesc);
  }
});
