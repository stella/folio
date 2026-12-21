/**
 * Unit tests for commentParser
 *
 * Tests parsing of comments.xml and cross-referencing with
 * commentsExtensible.xml for UTC timestamps.
 */

import { describe, expect, test } from "bun:test";

import { itemAt } from "../../../../test/itemAt";
import { parseComments } from "./commentParser";

// Minimal comments.xml with two comments
const COMMENTS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:comment w:id="1" w:author="Alice" w:initials="A" w:date="2024-02-10T15:30:00" w14:paraId="1A2B3C4D">
    <w:p>
      <w:r>
        <w:t>First comment</w:t>
      </w:r>
    </w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Bob" w:initials="B" w:date="2024-03-05T09:15:00" w14:paraId="5E6F7A8B">
    <w:p>
      <w:r>
        <w:t>Second comment</w:t>
      </w:r>
    </w:p>
  </w:comment>
</w:comments>`;

// commentsExtensible.xml with UTC timestamps for the same comments
const COMMENTS_EXTENSIBLE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
  <w16cex:comment w16cex:paraId="1A2B3C4D" w16cex:dateUtc="2024-02-10T14:30:00Z"/>
  <w16cex:comment w16cex:paraId="5E6F7A8B" w16cex:dateUtc="2024-03-05T08:15:00Z"/>
</w16cex:commentsExtensible>`;

// Only has UTC for one of the two comments
const PARTIAL_EXTENSIBLE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
  <w16cex:comment w16cex:paraId="1A2B3C4D" w16cex:dateUtc="2024-02-10T14:30:00Z"/>
</w16cex:commentsExtensible>`;

// Comment with no date at all
const COMMENTS_NO_DATE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Charlie">
    <w:p>
      <w:r>
        <w:t>Dateless comment</w:t>
      </w:r>
    </w:p>
  </w:comment>
</w:comments>`;

const emptyStyles = null;
const emptyTheme = null;
const emptyRels = new Map();
const emptyMedia = new Map();

describe("commentParser", () => {
  describe("basic parsing without commentsExtensible", () => {
    test("returns empty array for null input", () => {
      const result = parseComments(
        null,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
      ).comments;
      expect(result).toEqual([]);
    });

    test("parses comments with local dates", () => {
      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
      ).comments;

      expect(comments).toHaveLength(2);

      expect(itemAt(comments, 0).id).toBe(1);
      expect(itemAt(comments, 0).author).toBe("Alice");
      expect(itemAt(comments, 0).initials).toBe("A");
      expect(itemAt(comments, 0).date).toBe("2024-02-10T15:30:00");

      expect(itemAt(comments, 1).id).toBe(2);
      expect(itemAt(comments, 1).author).toBe("Bob");
      expect(itemAt(comments, 1).initials).toBe("B");
      expect(itemAt(comments, 1).date).toBe("2024-03-05T09:15:00");
    });

    test("parses comment content as paragraphs", () => {
      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
      ).comments;

      expect(itemAt(comments, 0).content).toHaveLength(1);
      // Paragraph should contain content with a text run
      expect(itemAt(itemAt(comments, 0).content, 0).content).toBeDefined();
      expect(
        itemAt(itemAt(comments, 0).content, 0).content.length,
      ).toBeGreaterThan(0);
    });

    test("handles comments with no date", () => {
      const comments = parseComments(
        COMMENTS_NO_DATE_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
      ).comments;

      expect(comments).toHaveLength(1);
      expect(itemAt(comments, 0).author).toBe("Charlie");
      expect(itemAt(comments, 0).date).toBeUndefined();
    });

    test("preserves explicit empty authors and normalizes unusable authors", () => {
      const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author=""><w:p/></w:comment>
  <w:comment w:id="2" w:author="   "><w:p/></w:comment>
  <w:comment w:id="3"><w:p/></w:comment>
</w:comments>`;

      const comments = parseComments(
        commentsXml,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
      ).comments;

      expect(comments.map(({ author }) => author)).toEqual([
        "",
        "Unknown",
        "Unknown",
      ]);
    });
  });

  describe("UTC timestamp cross-referencing", () => {
    test("prefers UTC dates from commentsExtensible.xml", () => {
      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        COMMENTS_EXTENSIBLE_XML,
      ).comments;

      expect(comments).toHaveLength(2);

      // UTC timestamps should be used instead of local dates
      expect(itemAt(comments, 0).date).toBe("2024-02-10T14:30:00Z");
      expect(itemAt(comments, 1).date).toBe("2024-03-05T08:15:00Z");
    });

    test("falls back to local date when UTC not available for a comment", () => {
      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        PARTIAL_EXTENSIBLE_XML,
      ).comments;

      expect(comments).toHaveLength(2);

      // First comment has UTC match
      expect(itemAt(comments, 0).date).toBe("2024-02-10T14:30:00Z");
      // Second comment falls back to local date (no match in extensible)
      expect(itemAt(comments, 1).date).toBe("2024-03-05T09:15:00");
    });

    test("handles null commentsExtensible gracefully", () => {
      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
      ).comments;

      expect(comments).toHaveLength(2);
      // Should use local dates
      expect(itemAt(comments, 0).date).toBe("2024-02-10T15:30:00");
      expect(itemAt(comments, 1).date).toBe("2024-03-05T09:15:00");
    });

    test("handles empty commentsExtensible.xml", () => {
      const emptyExtensible = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
</w16cex:commentsExtensible>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        emptyExtensible,
      ).comments;

      expect(comments).toHaveLength(2);
      expect(itemAt(comments, 0).date).toBe("2024-02-10T15:30:00");
    });

    test("commentsExtended.xml populates parentId on replies", () => {
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="1A2B3C4D" w15:done="0"/>
  <w15:commentEx w15:paraId="5E6F7A8B" w15:paraIdParent="1A2B3C4D" w15:done="0"/>
</w15:commentsEx>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      expect(comments).toHaveLength(2);
      // Top-level comment has no parent
      expect(itemAt(comments, 0).parentId).toBeUndefined();
      // Reply points at the top-level w:id
      expect(itemAt(comments, 1).parentId).toBe(1);
    });

    test("comments stated as replies to each other read as one thread", () => {
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="1A2B3C4D" w15:paraIdParent="5E6F7A8B" w15:done="0"/>
  <w15:commentEx w15:paraId="5E6F7A8B" w15:paraIdParent="1A2B3C4D" w15:done="0"/>
</w15:commentsEx>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      expect(comments.map(({ parentId }) => parentId)).toEqual([undefined, 1]);
    });

    test("commentsExtended.xml carries the done/resolved state", () => {
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="1A2B3C4D" w15:done="1"/>
  <w15:commentEx w15:paraId="5E6F7A8B" w15:done="0"/>
</w15:commentsEx>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      expect(itemAt(comments, 0).done).toBe(true);
      expect(itemAt(comments, 1).done).toBe(false);
    });

    test("paraIdParent that doesn't match any comment is ignored", () => {
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="5E6F7A8B" w15:paraIdParent="DEADBEEF"/>
</w15:commentsEx>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      // Reply with unresolvable parent falls back to top-level.
      expect(itemAt(comments, 1).parentId).toBeUndefined();
    });

    test("falls back to the comment paragraph's paraId when w:comment has none", () => {
      // Some Word exporters put the join key on the `w:p` child, not on
      // `w:comment` itself. The reply-thread metadata still has to be applied.
      const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:comment w:id="1" w:author="Alice" w:date="2024-02-10T15:30:00">
    <w:p w14:paraId="1A2B3C4D">
      <w:r><w:t>First</w:t></w:r>
    </w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Bob" w:date="2024-03-05T09:15:00">
    <w:p w14:paraId="5E6F7A8B">
      <w:r><w:t>Reply</w:t></w:r>
    </w:p>
  </w:comment>
</w:comments>`;
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="1A2B3C4D" w15:done="1"/>
  <w15:commentEx w15:paraId="5E6F7A8B" w15:paraIdParent="1A2B3C4D"/>
</w15:commentsEx>`;

      const comments = parseComments(
        commentsXml,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      expect(itemAt(comments, 0).done).toBe(true);
      expect(itemAt(comments, 1).parentId).toBe(1);
    });

    test("uses the LAST paragraph's paraId to join a multi-paragraph comment", () => {
      // Word keys commentsExtended on the comment's final paragraph; a reply's
      // parent link must resolve against that id, not the first paragraph's.
      const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:comment w:id="1" w:author="Alice" w:date="2024-02-10T15:30:00">
    <w:p w14:paraId="F1RST000"><w:r><w:t>parent line one</w:t></w:r></w:p>
    <w:p w14:paraId="1A2B3C4D"><w:r><w:t>parent line two</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Bob" w:date="2024-03-05T09:15:00">
    <w:p w14:paraId="5E6F7A8B"><w:r><w:t>reply</w:t></w:r></w:p>
  </w:comment>
</w:comments>`;
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="1A2B3C4D" w15:done="0"/>
  <w15:commentEx w15:paraId="5E6F7A8B" w15:paraIdParent="1A2B3C4D" w15:done="0"/>
</w15:commentsEx>`;

      const comments = parseComments(
        commentsXml,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      // paraIdParent points at the parent's LAST paragraph (1A2B3C4D).
      expect(itemAt(comments, 1).parentId).toBe(1);
    });

    test("parentId resolution is case-insensitive on paraId", () => {
      const extendedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">
  <w15:commentEx w15:paraId="5e6f7a8b" w15:paraIdParent="1a2b3c4d"/>
</w15:commentsEx>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        null,
        extendedXml,
      ).comments;

      expect(itemAt(comments, 1).parentId).toBe(1);
    });

    test("paraId matching is case-insensitive", () => {
      // commentsExtensible uses lowercase paraId
      const lowerCaseExtensible = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">
  <w16cex:comment w16cex:paraId="1a2b3c4d" w16cex:dateUtc="2024-02-10T14:30:00Z"/>
</w16cex:commentsExtensible>`;

      const comments = parseComments(
        COMMENTS_XML,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        lowerCaseExtensible,
      ).comments;

      // Should still match despite case difference
      expect(itemAt(comments, 0).date).toBe("2024-02-10T14:30:00Z");
    });
  });

  describe("the paraId join key is resolved by namespace, not by prefix", () => {
    const commentsWith = (declaration: string, attribute: string): string =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${declaration}>
  <w:comment w:id="1" w:author="Alice" w:date="2024-02-10T15:30:00">
    <w:p ${attribute}><w:r><w:t>First comment</w:t></w:r></w:p>
  </w:comment>
</w:comments>`;

    const dateUtcFor = (commentsXml: string): string | undefined =>
      parseComments(
        commentsXml,
        emptyStyles,
        emptyTheme,
        emptyRels,
        emptyMedia,
        COMMENTS_EXTENSIBLE_XML,
      ).comments.at(0)?.date;

    test("an alternative prefix bound to the Word 2010 namespace still joins", () => {
      expect(
        dateUtcFor(
          commentsWith(
            'xmlns:ns0="http://schemas.microsoft.com/office/word/2010/wordml"',
            'ns0:paraId="1A2B3C4D"',
          ),
        ),
      ).toBe("2024-02-10T14:30:00Z");
    });

    test("a paraId from a foreign namespace does not", () => {
      // Threading on it would give this comment another thread's UTC date,
      // parent and resolved state.
      expect(
        dateUtcFor(
          commentsWith(
            'xmlns:vendor="https://vendor.example/ns"',
            'vendor:paraId="1A2B3C4D"',
          ),
        ),
      ).toBe("2024-02-10T15:30:00");
    });
  });
});
