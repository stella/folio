<!--
  Says why the control rendered right before it cannot act: its accessible
  description, and a hint on hover and focus. Mirrors React's
  `ControlReasonHint` (packages/react/src/ui/control-reason-hint.tsx); the
  wiring is core's `attachControlReasonHint`. Every gated control renders one;
  a `title` is never the reason. The reason's id is assigned on mount, so a
  server render carries none to mismatch.
-->
<template>
  <span ref="hintRef" class="folio-control-reason" aria-hidden="true" hidden>
    <span v-if="label" class="folio-control-reason__label">{{ label }}</span>
    <span ref="reasonRef">{{ reason }}</span>
  </span>
</template>

<script lang="ts">
let nextReasonId = 0;
</script>

<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref } from "vue";

import { attachControlReasonHint } from "@stll/folio-core/paged-layout/controlReasonHint";

defineProps<{
  /** Why the control cannot act, in the reader's terms. */
  reason: string;
  /** The control's own name or shortcut, shown above the reason. */
  label?: string | undefined;
}>();

const hintRef = ref<HTMLElement | null>(null);
const reasonRef = ref<HTMLElement | null>(null);
let detach: (() => void) | null = null;

onMounted(() => {
  const hint = hintRef.value;
  const reason = reasonRef.value;
  if (hint === null || reason === null) return;
  nextReasonId += 1;
  reason.id = `folio-control-reason-${nextReasonId}`;
  detach = attachControlReasonHint(hint, reason.id);
});

onBeforeUnmount(() => {
  detach?.();
  detach = null;
});
</script>

<style scoped>
.folio-control-reason {
  position: fixed;
  z-index: 10000;
  display: flex;
  flex-direction: column;
  gap: 2px;
  max-width: 256px;
  padding: 4px 8px;
  border-radius: 6px;
  background: var(--doc-text, #1f2937);
  color: var(--doc-page, #ffffff);
  font-size: 12px;
  font-weight: 400;
  line-height: 16px;
  text-align: start;
  white-space: normal;
  pointer-events: none;
}
.folio-control-reason[hidden] {
  display: none;
}
.folio-control-reason__label {
  font-weight: 500;
}
</style>
