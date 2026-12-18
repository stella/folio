/** Focused resolve-all scaling; use --legacy for the retained range command. */
import { loadavg } from "node:os";
import { history } from "prosemirror-history";
import { type Command, EditorState } from "prosemirror-state";

import { schema } from "@stll/folio-core/prosemirror/schema";

import { requireMarkType } from "../../../test/schemaTypes";
import {
  acceptAllChanges,
  acceptChange,
  rejectAllChanges,
  rejectChange,
} from "../src/__tests__/reference-editor/comments";
import { ParagraphChangeTrackerExtension } from "../src/__tests__/reference-editor/ParagraphChangeTrackerExtension";

const sampleCommand = (state: EditorState, command: Command) => {
  let steps = 0;
  const cpuStart = process.cpuUsage();
  const start = performance.now();
  command(state, (transaction) => {
    steps = transaction.steps.length;
    state.apply(transaction);
  });
  const milliseconds = performance.now() - start;
  const cpu = process.cpuUsage(cpuStart);
  return {
    milliseconds,
    cpuMilliseconds: (cpu.user + cpu.system) / 1000,
    steps,
  };
};

const legacy = process.argv.includes("--legacy");
const loadBefore = loadavg().at(0);
const measurements = [];
for (const blocks of [250, 1000, 2200, 4400]) {
  const doc = schema.node(
    "doc",
    null,
    Array.from({ length: blocks }, (_, index) =>
      schema.node(
        "paragraph",
        { paraId: index.toString(16).padStart(8, "0") },
        [
          schema.text("old ", [
            requireMarkType(schema, "deletion").create({
              revisionId: index * 2 + 1,
              author: "Reviewer",
            }),
          ]),
          schema.text("new ", [
            requireMarkType(schema, "insertion").create({
              revisionId: index * 2 + 2,
              author: "Reviewer",
            }),
          ]),
        ],
      ),
    ),
  );
  const state = EditorState.create({
    doc,
    plugins: [
      history(),
      ...(ParagraphChangeTrackerExtension().onSchemaReady({ schema }).plugins ??
        []),
    ],
  });
  for (const mode of ["accept", "reject"] as const) {
    const accept = legacy
      ? acceptChange(0, doc.content.size)
      : acceptAllChanges();
    const reject = legacy
      ? rejectChange(0, doc.content.size)
      : rejectAllChanges();
    const command = mode === "accept" ? accept : reject;
    const samples: number[] = [];
    const cpuSamples: number[] = [];
    let steps = 0;
    for (let sample = 0; sample < 5; sample++) {
      const result = sampleCommand(state, command);
      steps = result.steps;
      if (sample > 0) {
        samples.push(result.milliseconds);
        cpuSamples.push(result.cpuMilliseconds);
      }
    }
    samples.sort((left, right) => left - right);
    cpuSamples.sort((left, right) => left - right);
    measurements.push({
      blocks,
      changes: blocks * 2,
      mode,
      milliseconds: samples.at(2),
      cpuMilliseconds: cpuSamples.at(2),
      steps,
    });
  }
}
console.log(
  JSON.stringify(
    {
      command: legacy ? "range" : "all",
      loadAverage: { before: loadBefore, after: loadavg().at(0) },
      measurements,
    },
    null,
    2,
  ),
);
