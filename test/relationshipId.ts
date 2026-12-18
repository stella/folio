import { panic } from "better-result";

import { relationshipIdOf } from "@stll/docx-core/model";

/** A fixture's relationship id; an empty literal names nothing and fails the test. */
export const fixtureRelationshipId = (value: string) =>
  relationshipIdOf(value) ??
  panic("A fixture relationship id must name a relationship.", { value });
