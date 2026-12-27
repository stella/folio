/**
 * A control reason hint describes its control, shows on hover, keyboard focus
 * and a touch press, stays while the pointer rests on it, is dismissed by Escape,
 * sits inside the viewport, and its teardown leaves the control's own
 * descriptions as they were.
 */
import { afterAll, beforeAll, expect, jest, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  attachControlReasonHint,
  placeControlReasonHint,
} from "./controlReasonHint";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const REASON_ID = "reason-under-test";
/** Longer than the grace a leaving pointer gets to reach the hint. */
const PAST_GRACE_MS = 200;
/** How long a touch press's hint stays up. */
const TOUCH_HINT_MS = 4000;

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
const mousePointer = (type: string) =>
  new PointerEvent(type, { pointerType: "mouse", bubbles: true });
const touchPointer = (type: string) =>
  new PointerEvent(type, { pointerType: "touch", bubbles: true });

const pressKey = (key: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));

const mountControl = (describedBy: string | null) => {
  const control = document.createElement("button");
  if (describedBy !== null) {
    control.setAttribute("aria-describedby", describedBy);
  }
  const hint = document.createElement("span");
  hint.hidden = true;
  const reason = document.createElement("span");
  reason.id = REASON_ID;
  hint.append(reason);
  document.body.append(control, hint);
  return {
    control,
    hint,
    remove: () => {
      control.remove();
      hint.remove();
    },
  };
};

test("hover shows the hint, and it stays while the pointer moves onto it", async () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  expect(control.getAttribute("aria-describedby")).toBe(REASON_ID);

  control.dispatchEvent(mousePointer("pointerenter"));
  expect(hint.hidden).toBe(false);
  control.dispatchEvent(mousePointer("pointerleave"));
  hint.dispatchEvent(mousePointer("pointerenter"));
  await wait(PAST_GRACE_MS);
  expect(hint.hidden).toBe(false);
  hint.dispatchEvent(mousePointer("pointerleave"));
  await wait(PAST_GRACE_MS);
  expect(hint.hidden).toBe(true);

  detach();
  control.dispatchEvent(mousePointer("pointerenter"));
  expect({
    describedBy: control.getAttribute("aria-describedby"),
    hidden: hint.hidden,
  }).toEqual({ describedBy: null, hidden: true });
  remove();
});

test("keyboard focus shows the hint; Escape anywhere and blur hide it", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  const states: boolean[] = [];
  const shown = () => states.push(!hint.hidden);

  pressKey("Tab");
  control.focus();
  shown();
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape" }));
  shown();
  control.blur();
  control.focus();
  control.blur();
  shown();
  expect(states).toEqual([true, false, false]);
  detach();
  remove();
});

test("focus that follows a press shows no hint, until a key moves it", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  jest.useFakeTimers();
  try {
    // A menu opened with the mouse focuses its first control, also when the
    // button that opened it had its focus from the keyboard.
    pressKey("Escape");
    document.body.dispatchEvent(mousePointer("pointerdown"));
    control.focus();
    expect(document.activeElement).toBe(control);
    expect(hint.hidden).toBe(true);

    // It still shows on hover, and leaves with the pointer.
    control.dispatchEvent(mousePointer("pointerenter"));
    expect(hint.hidden).toBe(false);
    control.dispatchEvent(mousePointer("pointerleave"));
    jest.advanceTimersByTime(PAST_GRACE_MS);
    expect(hint.hidden).toBe(true);

    control.blur();
    pressKey("Shift");
    control.focus();
    expect(hint.hidden).toBe(true);
    control.blur();
    pressKey("Tab");
    control.focus();
    expect(hint.hidden).toBe(false);
  } finally {
    jest.useRealTimers();
    detach();
    remove();
  }
});

test("a control that mounts with the focus of a press shows no hint", () => {
  // The first hint of a document starts following what the reader uses.
  const earlier = mountControl(null);
  attachControlReasonHint({
    control: earlier.control,
    hint: earlier.hint,
    reasonId: REASON_ID,
  })();
  earlier.remove();
  const { control, hint, remove } = mountControl(null);
  document.body.dispatchEvent(mousePointer("pointerdown"));
  control.focus();
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  expect(hint.hidden).toBe(true);
  detach();
  remove();
});

test("attachment and pointer transitions preserve active focus and hover", () => {
  const { control, hint, remove } = mountControl(null);
  pressKey("Tab");
  control.focus();
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  jest.useFakeTimers();
  try {
    expect(hint.hidden).toBe(false);
    control.dispatchEvent(mousePointer("pointerenter"));
    control.dispatchEvent(mousePointer("pointerleave"));
    jest.advanceTimersByTime(PAST_GRACE_MS);
    expect(hint.hidden).toBe(false);

    hint.dispatchEvent(mousePointer("pointerenter"));
    control.blur();
    expect(hint.hidden).toBe(false);
    hint.dispatchEvent(mousePointer("pointerleave"));
    jest.advanceTimersByTime(PAST_GRACE_MS);
    expect(hint.hidden).toBe(true);
  } finally {
    jest.useRealTimers();
    detach();
    remove();
  }
});

test("a touch press shows the hint until a press elsewhere", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });

  // Touch enter and leave bracket the press; they neither show nor hide.
  control.dispatchEvent(touchPointer("pointerenter"));
  expect(hint.hidden).toBe(true);
  control.dispatchEvent(touchPointer("pointerdown"));
  control.dispatchEvent(touchPointer("pointerleave"));
  expect(hint.hidden).toBe(false);
  hint.dispatchEvent(touchPointer("pointerdown"));
  expect(hint.hidden).toBe(false);
  document.body.dispatchEvent(touchPointer("pointerdown"));
  expect(hint.hidden).toBe(true);
  detach();
  remove();
});

test("a touch press's hint hides after a while, even if focus follows the press", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  jest.useFakeTimers();
  try {
    control.dispatchEvent(touchPointer("pointerdown"));
    control.focus();
    jest.advanceTimersByTime(TOUCH_HINT_MS);
    expect(hint.hidden).toBe(true);

    // A pointer resting on the hint keeps it up.
    control.dispatchEvent(touchPointer("pointerdown"));
    hint.dispatchEvent(mousePointer("pointerenter"));
    jest.advanceTimersByTime(TOUCH_HINT_MS);
    expect(hint.hidden).toBe(false);
  } finally {
    jest.useRealTimers();
    detach();
    remove();
  }
});

test("a press on the hint keeps focus on the control", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  const press = new MouseEvent("mousedown", {
    bubbles: true,
    cancelable: true,
  });
  hint.dispatchEvent(press);
  expect(press.defaultPrevented).toBe(true);
  detach();
  remove();
});

test("the hint takes the theme the control resolves", () => {
  const { control, hint, remove } = mountControl(null);
  // A host theme the hint, in body, does not inherit. In a browser the
  // control inherits it from any ancestor; happy-dom does not inherit custom
  // properties, so the theme sits on the control here.
  const theme = document.createElement("style");
  theme.textContent =
    ".host-theme { --doc-text: rgb(1, 2, 3); --doc-page: rgb(4, 5, 6); }";
  document.head.append(theme);
  control.className = "host-theme";
  const detach = attachControlReasonHint({
    control,
    hint,
    reasonId: REASON_ID,
  });
  pressKey("Tab");
  control.focus();
  expect({
    text: hint.style.getPropertyValue("--doc-text"),
    page: hint.style.getPropertyValue("--doc-page"),
  }).toEqual({ text: "rgb(1, 2, 3)", page: "rgb(4, 5, 6)" });
  detach();
  remove();
  theme.remove();
});

test("teardown keeps the control's own descriptions", () => {
  const own = mountControl("own-description");
  const detachOwn = attachControlReasonHint({
    control: own.control,
    hint: own.hint,
    reasonId: REASON_ID,
  });
  expect(own.control.getAttribute("aria-describedby")).toBe(
    `own-description ${REASON_ID}`,
  );
  detachOwn();
  expect(own.control.getAttribute("aria-describedby")).toBe("own-description");
  own.remove();

  // A description the control already named is not this hint's to remove.
  const named = mountControl(REASON_ID);
  attachControlReasonHint({
    control: named.control,
    hint: named.hint,
    reasonId: REASON_ID,
  })();
  expect(named.control.getAttribute("aria-describedby")).toBe(REASON_ID);
  named.remove();
});

const rect = (left: number, top: number, width: number, height: number) => ({
  left,
  top,
  bottom: top + height,
  width,
});

test.each([
  {
    name: "below the control when it fits",
    control: rect(100, 10, 30, 30),
    expected: { left: 100, top: 44 },
  },
  {
    name: "above the control when there is no room below",
    control: rect(100, 560, 30, 30),
    expected: { left: 100, top: 516 },
  },
  {
    name: "pulled in from the right edge",
    control: rect(780, 10, 30, 30),
    expected: { left: 596, top: 44 },
  },
  {
    name: "pulled in from the left edge",
    control: rect(-50, 10, 30, 30),
    expected: { left: 4, top: 44 },
  },
])("the hint sits $name, inside the viewport", ({ control, expected }) => {
  expect(
    placeControlReasonHint({
      control,
      hint: { width: 200, height: 40 },
      viewport: { width: 800, height: 600 },
    }),
  ).toEqual(expected);
});

test("the hint stays inside the viewport when neither side has room", () => {
  expect(
    placeControlReasonHint({
      control: rect(100, 44, 30, 32),
      hint: { width: 200, height: 60 },
      viewport: { width: 800, height: 120 },
    }),
  ).toEqual({ left: 100, top: 56 });
});
