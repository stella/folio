import { createNumericIdAllocator as makeIds } from "../docx/numericIdAllocator";

const ids = makeIds({ space: "revision", firstId: 1 });

export const nextId = (): number => ids.next();
