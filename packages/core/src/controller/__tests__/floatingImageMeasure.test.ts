import { panic } from "better-result";
import { expect, test } from "bun:test";
import type { Step } from "prosemirror-transform";

import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { schema } from "../../prosemirror/schema";
import { createFreshRenderRig } from "./freshRenderHarness";

test.each(["delete", "move", "shrink"] as const)(
  "neighbour lines match fresh measurement after %s and undo of a floating picture",
  (action) => {
    withFakeTextMeasure(() => {
      const picture = schema.node("image", {
        src: "data:image/png;base64,AAAA",
        width: 32,
        height: 48,
        wrapType: "square",
        displayMode: "float",
        position: {
          horizontal: { relativeTo: "margin", align: "left" },
          vertical: { relativeTo: "paragraph", posOffset: 0 },
        },
      });
      const anchor = schema.node("paragraph", null, [
        schema.text("Anchor"),
        picture,
      ]);
      const initialDoc = schema.node("doc", null, [
        anchor,
        ...["Neighbour", "Next", "Last"].map((text) =>
          schema.node("paragraph", null, schema.text(text)),
        ),
      ]);
      const create = (doc: typeof initialDoc) =>
        createFreshRenderRig({
          initialDoc: doc,
          leadingFrame: true,
          ext: null,
        });
      const rig = create(initialDoc);
      const read = () => rig.committedArtifacts() ?? panic("Expected layout");
      const original = read();
      const neighbour = original.measures.at(1);
      if (neighbour?.kind !== "paragraph") return panic("Expected neighbour");
      expect(neighbour.lines.at(0)?.leftOffset).toBeGreaterThan(0);
      const undo: Step[] = [];
      rig.edit(({ tr }) => {
        const at = anchor.nodeSize - 2;
        if (action === "shrink")
          tr.setNodeMarkup(at, undefined, { ...picture.attrs, height: 1 });
        else {
          tr.delete(at, at + 1);
          if (action === "move") tr.insert(tr.doc.content.size - 1, picture);
        }
        tr.steps.forEach((step, i) =>
          undo.unshift(
            step.invert(tr.docs[i] ?? panic("Missing pre-step document")),
          ),
        );
        return tr;
      });
      rig.settle();
      const fresh =
        create(rig.state.doc).committedArtifacts() ??
        panic("Expected fresh layout");
      expect(read().measures).toEqual(fresh.measures);
      expect(read().layout).toEqual(fresh.layout);
      rig.edit(({ tr }) => {
        for (const step of undo) tr.step(step);
        return tr;
      });
      rig.settle();
      expect(rig.state.doc.eq(initialDoc)).toBe(true);
      expect(read().measures).toEqual(original.measures);
      expect(read().layout).toEqual(original.layout);
    });
  },
);
