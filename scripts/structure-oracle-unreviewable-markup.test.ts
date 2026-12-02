/**
 * Which revisions a story offers for review.
 *
 * A property change on a run that holds nothing changes nothing, and block
 * content wrapped in an inline control of a paragraph is markup no schema
 * admits, which a reader keeps whole: a document whose only revisions stand
 * there has none to accept or reject, so the oracle does not ask for a
 * review write (which is refused, rightly, with "no pending tracked changes").
 */
import { expect, test } from "bun:test";

import { hasTrackedMarkup } from "../test/consumer-scenarios/support/structure-package.ts";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const story = (body: string) =>
  `<w:document ${W}><w:body>${body}</w:body></w:document>`;
const stamp = 'w:id="1" w:author="Reviewer" w:date="2026-01-05T10:00:00Z"';
const changedRun = (text: string) =>
  `<w:r><w:rPr><w:b/><w:rPrChange ${stamp}><w:rPr/></w:rPrChange></w:rPr>${text}</w:r>`;
const deletedRowTable =
  `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>` +
  `<w:tr><w:trPr><w:del ${stamp}/></w:trPr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

test("a property change on a run that holds nothing is no revision", () => {
  expect(hasTrackedMarkup(story(`<w:p>${changedRun("")}</w:p>`))).toBe(false);
});

test("a property change on a run with words is a revision", () => {
  expect(
    hasTrackedMarkup(story(`<w:p>${changedRun("<w:t>Words</w:t>")}</w:p>`)),
  ).toBe(true);
});

test("a revision in a table an inline control wraps is no revision", () => {
  expect(
    hasTrackedMarkup(
      story(
        `<w:p><w:sdt><w:sdtPr/><w:sdtContent>${deletedRowTable}</w:sdtContent></w:sdt></w:p>`,
      ),
    ),
  ).toBe(false);
});

test("the same revision in a body table is a revision", () => {
  expect(hasTrackedMarkup(story(`${deletedRowTable}<w:p/>`))).toBe(true);
});
