import { panic } from "better-result";
import type { Schema } from "prosemirror-model";

/** A node type the fixture's schema must define; a missing one fails the test. */
export const requireNodeType = (schema: Schema, name: string) =>
  schema.nodes[name] ?? panic(`The schema has no node type ${name}.`, { name });

/** A mark type the fixture's schema must define; a missing one fails the test. */
export const requireMarkType = (schema: Schema, name: string) =>
  schema.marks[name] ?? panic(`The schema has no mark type ${name}.`, { name });
