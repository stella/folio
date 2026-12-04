import { describe, expect, test } from "bun:test";

import {
  isButtonActivationKey,
  isReadOnlyEditKey,
  refuseReadOnlyKey,
} from "./readOnlyEditAttempt";

const keyEvent = (
  key: string,
  modifiers: Partial<
    Pick<KeyboardEvent, "altKey" | "ctrlKey" | "metaKey">
  > = {},
) => ({
  altKey: modifiers.altKey ?? false,
  ctrlKey: modifiers.ctrlKey ?? false,
  key,
  metaKey: modifiers.metaKey ?? false,
});

describe("readonly edit attempt detection", () => {
  test("treats text input and deletion keys as edit attempts", () => {
    expect(isReadOnlyEditKey(keyEvent("a"))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent(" "))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("Backspace"))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("Delete"))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("Enter"))).toBe(true);
  });

  test("treats formatting and clipboard mutation shortcuts as edit attempts", () => {
    expect(isReadOnlyEditKey(keyEvent("v", { metaKey: true }))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("x", { ctrlKey: true }))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("b", { metaKey: true }))).toBe(true);
    expect(isReadOnlyEditKey(keyEvent("z", { ctrlKey: true }))).toBe(true);
  });

  test("allows navigation, selection, and copy shortcuts", () => {
    expect(isReadOnlyEditKey(keyEvent("ArrowRight"))).toBe(false);
    expect(isReadOnlyEditKey(keyEvent("Escape"))).toBe(false);
    expect(isReadOnlyEditKey(keyEvent("Tab"))).toBe(false);
    expect(isReadOnlyEditKey(keyEvent("c", { metaKey: true }))).toBe(false);
    expect(isReadOnlyEditKey(keyEvent("a", { ctrlKey: true }))).toBe(false);
    expect(isReadOnlyEditKey(keyEvent("e", { altKey: true }))).toBe(false);
  });
});

describe("read-only key refusal", () => {
  test("cancels every keydown of a held key and reports the press once", () => {
    // Two presses: one held through two auto-repeats, then a fresh one.
    const presses = [false, true, true, false];
    let attempts = 0;
    const prevented = presses.map((repeat) => {
      let defaultPrevented = false;
      const event = {
        repeat,
        preventDefault: () => {
          defaultPrevented = true;
        },
      };
      refuseReadOnlyKey(event, () => {
        attempts += 1;
      });
      return defaultPrevented;
    });
    expect(prevented).toEqual([true, true, true, true]);
    expect(attempts).toBe(2);
  });

  test("Enter and Space are the button activation keys", () => {
    expect(isButtonActivationKey({ key: "Enter" })).toBe(true);
    expect(isButtonActivationKey({ key: " " })).toBe(true);
    expect(isButtonActivationKey({ key: "Spacebar" })).toBe(false);
    expect(isButtonActivationKey({ key: "a" })).toBe(false);
  });
});
