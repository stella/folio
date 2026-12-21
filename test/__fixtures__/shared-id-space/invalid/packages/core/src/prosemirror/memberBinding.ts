import { createNumericIdAllocator } from "../docx/numericIdAllocator";

const state: { ids?: ReturnType<typeof createNumericIdAllocator> } = {};

export const nextId = (): number =>
  (state.ids ??= createNumericIdAllocator({
    space: "revision",
    firstId: 1,
  })).next();
