import { expect, test } from "bun:test";

import { junitOutcomes, orderDifferences } from "./test-order-independence";

const report = (cases: string) =>
  `<?xml version="1.0" encoding="UTF-8"?>
<testsuites name="bun test">
  <testsuite name="a.test.ts" file="a.test.ts">
${cases}
  </testsuite>
</testsuites>`;

test("a JUnit report gives each test's outcome by file, line and title", () => {
  const outcomes = junitOutcomes(
    report(`    <testcase name="passes &amp; stays" classname="suite" file="a.test.ts" line="3" />
    <testcase name="fails" classname="" file="a.test.ts" line="7">
      <failure type="AssertionError" message="x">x</failure>
    </testcase>
    <testcase name="skipped" classname="" file="a.test.ts" line="9">
      <skipped />
    </testcase>`),
  );
  expect([...outcomes]).toEqual([
    ["a.test.ts:3 > suite > passes & stays", "pass"],
    ["a.test.ts:7 > fails", "fail"],
    ["a.test.ts:9 > skipped", "skip"],
  ]);
});

test("a test that ends differently, or runs in one order only, is a difference", () => {
  const forward = junitOutcomes(
    report(`    <testcase name="caught" classname="" file="a.test.ts" line="1" />
    <testcase name="steady" classname="" file="a.test.ts" line="2" />
    <testcase name="once" classname="" file="a.test.ts" line="3" />`),
  );
  const reverse = junitOutcomes(
    report(`    <testcase name="caught" classname="" file="a.test.ts" line="1">
      <failure type="AssertionError" message="x">x</failure>
    </testcase>
    <testcase name="steady" classname="" file="a.test.ts" line="2" />`),
  );
  expect(orderDifferences({ forward, reverse })).toEqual([
    "a.test.ts:1 > caught: pass in path order, fail in reverse",
    "a.test.ts:3 > once: pass in path order, absent in reverse",
  ]);
  expect(orderDifferences({ forward, reverse: forward })).toEqual([]);
});
