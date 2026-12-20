import { expect, test } from "bun:test";

import { visibleCustomContextMenuItems } from "./customContextMenuItems";

const selected = {
  isOpen: true,
  readOnly: true,
  hasSelection: true,
  selectionRange: { from: 1, to: 5 },
};
const inspect = {
  id: "inspect",
  requiresSelection: true,
  allowInReadOnly: true,
};

test("a read-only selection action needs two explicit opt-ins", () => {
  const items = [
    { id: "default" },
    { id: "selection", requiresSelection: true },
    { id: "opt-in", allowInReadOnly: true },
    { ...inspect, id: "caret", requiresSelection: false },
    { ...inspect, id: "edit", allowInReadOnly: false },
    inspect,
  ];
  expect(visibleCustomContextMenuItems(items, selected)).toEqual([inspect]);
  expect(
    visibleCustomContextMenuItems(items, { ...selected, readOnly: false }),
  ).toEqual(items);
});

test("read-only entries require both a selection signal and a captured range", () => {
  for (const context of [
    { ...selected, isOpen: false },
    { ...selected, hasSelection: false },
    { ...selected, selectionRange: { from: 1, to: 1 } },
    { ...selected, selectionRange: { from: 5, to: 1 } },
  ]) {
    expect(visibleCustomContextMenuItems([inspect], context)).toEqual([]);
  }
});

test("an editing action cannot share an id with a read-only action", () => {
  const edit = { id: inspect.id };
  for (const items of [
    [edit, inspect],
    [inspect, edit],
  ]) {
    expect(visibleCustomContextMenuItems(items, selected)).toEqual([]);
  }
});
