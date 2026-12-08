<!--
  Says why the control it is rendered inside cannot act: the control's
  accessible description, and a hint on hover, focus and touch. Mirrors
  React's `ControlReasonHint` (packages/react/src/ui/control-reason-hint.tsx);
  the wiring is core's `attachControlReasonHint`. Only an empty marker stays
  inside the control, so a component whose root is the control keeps a single
  root (and its parent's scoped styles); the hint is teleported to body. Every
  gated control renders one; a `title` is never the reason. The hint mounts
  after the marker, into the marker's own document's body, so a server render
  carries neither the hint nor an id to mismatch.
-->
<template>
  <span ref="markerRef" hidden>
    <Teleport v-if="body !== null" :to="body">
      <span
        ref="hintRef"
        class="folio-control-reason"
        aria-hidden="true"
        hidden
      >
        <span v-if="label" class="folio-control-reason__label">{{
          label
        }}</span>
        <span ref="reasonRef">{{ reason }}</span>
      </span>
    </Teleport>
  </span>
</template>

<script lang="ts">
let nextReasonId = 0;
</script>

<script setup lang="ts">
import { nextTick, onBeforeUnmount, onMounted, ref, shallowRef } from "vue";

import { attachControlReasonHint } from "@stll/folio-core/paged-layout/controlReasonHint";

defineProps<{
  /** Why the control cannot act, in the reader's terms. */
  reason: string;
  /** The control's own name or shortcut, shown above the reason. */
  label?: string | undefined;
}>();

const markerRef = ref<HTMLElement | null>(null);
const hintRef = ref<HTMLElement | null>(null);
const reasonRef = ref<HTMLElement | null>(null);
const body = shallowRef<HTMLElement | null>(null);
let detach: (() => void) | null = null;
let unmounted = false;

onMounted(async () => {
  const marker = markerRef.value;
  if (marker === null) return;
  body.value = marker.ownerDocument.body;
  await nextTick();
  const control = marker.parentElement;
  const hint = hintRef.value;
  const reason = reasonRef.value;
  if (unmounted || control === null || hint === null || reason === null) {
    return;
  }
  nextReasonId += 1;
  reason.id = `folio-control-reason-${nextReasonId}`;
  detach = attachControlReasonHint({ control, hint, reasonId: reason.id });
});

onBeforeUnmount(() => {
  unmounted = true;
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
}
.folio-control-reason[hidden] {
  display: none;
}
.folio-control-reason__label {
  font-weight: 500;
}
</style>
