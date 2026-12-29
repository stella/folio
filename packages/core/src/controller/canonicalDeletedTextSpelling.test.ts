/**
 * A room's editors save the text of kept markup by where it stands: as
 * deleted text while a deletion holds it, and as text once one is rejected.
 */
import { expect, setDefaultTimeout, test } from "bun:test";

import { propertyTestTimeout } from "../../../../test/property-testing";
import {
  control,
  deleted,
  documentXml,
  link,
  misspelledText,
  packageOf,
  revision,
  run,
} from "../docx/__tests__/deletedTextSpelling";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { openCrossingRoom } from "./__tests__/crossingPeers";

setDefaultTimeout(propertyTestTimeout(30_000));

test.each([
  ["live", control(run("Alpha"))],
  ["deleted", control(deleted(run("Alpha")))],
])(
  "every editor of a room saves the same spelling, kept as %s text",
  async (_name, inner) => {
    const room = await openCrossingRoom({
      document: await parseDocx(await packageOf(link(revision("del", inner))), {
        preloadFonts: false,
      }),
      target: { story: "main", paragraph: 1 },
    });
    const writer = await room.join("Author", "suggesting");
    const reviewer = await room.join("Reviewer", "suggesting");
    const save = async (element: "t" | "delText") => {
      await room.deliver();
      const saves: string[] = [];
      for (const { session } of [writer, reviewer]) {
        const { buffer } = await serializeCanonicalSave({
          snapshot: session.captureSaveSnapshot(),
        });
        saves.push(await documentXml(buffer));
      }
      const [first = ""] = saves;
      expect(saves).toEqual([first, first]);
      expect(misspelledText(first)).toEqual([]);
      expect(first).toMatch(new RegExp(`<w:${element}[^>]*>Alpha<`, "u"));
    };

    await save("delText");
    room.input(reviewer, { type: "decide", resolution: "reject", index: 0 });
    await save("t");
    room.input(reviewer, { type: "undo" });
    await save("delText");
    room.input(reviewer, { type: "redo" });
    await save("t");
    expect(room.refusals()).toEqual([]);
  },
);
