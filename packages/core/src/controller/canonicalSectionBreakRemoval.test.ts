import { panic } from "better-result";
import { expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { createCanonicalSession } from "../canonical/canonicalSession";
import { getCanonicalCommandIntents } from "../prosemirror/canonicalCommands";
import { schema, singletonManager } from "../prosemirror/schema";
import type { Document, SectionProperties } from "../types/document";
import { prepareCanonicalCommands } from "./canonicalStructure";

const PAGE = { pageWidth: 12240, pageHeight: 15840 } as const;

const twoSections = (removed: SectionProperties): Document => ({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "51000000",
          sectionProperties: removed,
          content: [{ type: "run", content: [{ type: "text", text: "One" }] }],
        },
        {
          type: "paragraph",
          paraId: "52000000",
          content: [{ type: "run", content: [{ type: "text", text: "Two" }] }],
        },
      ],
      finalSectionProperties: {
        ...PAGE,
        footerReferences: [{ type: "default", rId: "rIdFooter2" }],
      },
    },
  },
});

test("removing a section break keeps the references the next section took from it", () => {
  const session = createCanonicalSession(
    twoSections({
      sectionStart: "nextPage",
      headerReferences: [{ type: "default", rId: "rIdHeader1" }],
      footerReferences: [{ type: "default", rId: "rIdFooter1" }],
    }),
  ).unwrap();
  const state = EditorState.create({
    schema,
    doc: session.projection.doc,
    selection: TextSelection.create(session.projection.doc, 2),
  });
  const command = singletonManager.requireCommand("removeSectionBreak")();
  const intents =
    getCanonicalCommandIntents(command, state) ??
    panic("Removing a section break has no canonical descriptor.");
  const commit = prepareCanonicalCommands(session, state, intents).unwrap();
  const body = commit.document.package.document;
  expect(
    body.content.map((block) =>
      block.type === "paragraph" ? block.sectionProperties : undefined,
    ),
  ).toEqual([undefined, undefined]);
  expect(body.finalSectionProperties).toEqual({
    ...PAGE,
    // The final section's own footer stays; the header it took moves to it.
    footerReferences: [{ type: "default", rId: "rIdFooter2" }],
    headerReferences: [{ type: "default", rId: "rIdHeader1" }],
  });
});
