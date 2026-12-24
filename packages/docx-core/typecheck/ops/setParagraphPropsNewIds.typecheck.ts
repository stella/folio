import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  type SetParagraphPropsOp,
} from "../../src/ops/types";

const validDirect: SetParagraphPropsOp = {
  type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
  story: OP_STORIES.MAIN,
  blockId: "00000001",
  patch: { alignment: "center" },
};

const validTracked: SetParagraphPropsOp = {
  type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
  story: OP_STORIES.MAIN,
  blockId: "00000001",
  patch: { alignment: "center" },
  revision: { id: 1, author: "Author", date: "2026-01-01T00:00:00Z" },
  newIds: { revision: [2] },
};

// Direct (untracked) SET_PARAGRAPH_PROPS cannot create records and must not accept newIds.
// @ts-expect-error Direct SET_PARAGRAPH_PROPS does not accept newIds.
const invalidDirectWithNewIds: SetParagraphPropsOp = {
  type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
  story: OP_STORIES.MAIN,
  blockId: "00000001",
  patch: { alignment: "center" },
  newIds: { revision: [2] },
};

void [validDirect, validTracked, invalidDirectWithNewIds];
