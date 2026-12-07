/**
 * A control reason hint describes the control right before it, shows on
 * hover and focus, hides on leave, blur and Escape, and its teardown leaves
 * the control's own descriptions as they were.
 */
import { afterAll, beforeAll, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { attachControlReasonHint } from "./controlReasonHint";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

const REASON_ID = "reason-under-test";

const mountControl = (describedBy: string | null) => {
  const host = document.createElement("div");
  const control = document.createElement("button");
  if (describedBy !== null)
    control.setAttribute("aria-describedby", describedBy);
  const hint = document.createElement("span");
  hint.hidden = true;
  const reason = document.createElement("span");
  reason.id = REASON_ID;
  hint.append(reason);
  host.append(control, hint);
  document.body.append(host);
  return { control, hint, remove: () => host.remove() };
};

test("describes the control, shows on hover and focus, hides on leave, blur and Escape", () => {
  const { control, hint, remove } = mountControl(null);
  const detach = attachControlReasonHint(hint, REASON_ID);

  expect(control.getAttribute("aria-describedby")).toBe(REASON_ID);
  const states: boolean[] = [];
  const shown = () => states.push(!hint.hidden);
  control.dispatchEvent(new PointerEvent("pointerenter"));
  shown();
  control.dispatchEvent(new PointerEvent("pointerleave"));
  shown();
  control.dispatchEvent(new FocusEvent("focusin"));
  shown();
  control.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape" }));
  shown();
  control.dispatchEvent(new FocusEvent("focusin"));
  control.dispatchEvent(new FocusEvent("focusout"));
  shown();
  expect(states).toEqual([true, false, true, false, false]);

  detach();
  control.dispatchEvent(new PointerEvent("pointerenter"));
  expect({
    describedBy: control.getAttribute("aria-describedby"),
    hidden: hint.hidden,
  }).toEqual({ describedBy: null, hidden: true });
  remove();
});

test("teardown keeps the control's own descriptions", () => {
  const own = mountControl("own-description");
  const detachOwn = attachControlReasonHint(own.hint, REASON_ID);
  expect(own.control.getAttribute("aria-describedby")).toBe(
    `own-description ${REASON_ID}`,
  );
  detachOwn();
  expect(own.control.getAttribute("aria-describedby")).toBe("own-description");
  own.remove();

  // A description the control already named is not this hint's to remove.
  const named = mountControl(REASON_ID);
  attachControlReasonHint(named.hint, REASON_ID)();
  expect(named.control.getAttribute("aria-describedby")).toBe(REASON_ID);
  named.remove();
});
