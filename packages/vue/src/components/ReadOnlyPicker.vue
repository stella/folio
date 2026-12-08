<!--
  A dropdown picker while read-only: its trigger's place and current value,
  but no popup to open. Mirrors React's `ReadOnlyPicker`
  (packages/react/src/components/toolbarPrimitives.tsx). It has no value
  semantics of its own, so its name carries the value: "Select font Arial",
  not just "Select font". The `ControlReasonHint` inside it gives the
  reason; the button stays the single root, so the caller's attributes and
  scoped styles reach it.
-->
<template>
  <button
    type="button"
    class="folio-read-only-picker"
    v-bind="gatedButtonAttrs(gate, label)"
    :aria-label="value === undefined ? label : `${label} ${value}`"
    @mousedown.prevent
    @click="reportGatedPress(gate, $event)"
  >
    <slot>
      <span class="folio-read-only-picker__value">{{ value }}</span>
    </slot>
    <MaterialSymbol name="arrow_drop_down" :size="14" />
    <ControlReasonHint :reason="gate.description" :label="label" />
  </button>
</template>

<script setup lang="ts">
import ControlReasonHint from "./ControlReasonHint.vue";
import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
} from "./toolbarReadOnly";
import MaterialSymbol from "./ui/MaterialSymbol.vue";

defineProps<{
  gate: ReadOnlyGate;
  /** What the picker sets ("Select font"); its name starts with this. */
  label: string;
  /** The current value as text; shown unless the slot shows it as an icon. */
  value?: string | undefined;
}>();
</script>

<style scoped>
.folio-read-only-picker {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  min-width: 0;
  height: 28px;
  padding: 0 6px;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--doc-text-subtle);
  opacity: 0.35;
  cursor: not-allowed;
  flex-shrink: 0;
}
.folio-read-only-picker:focus-visible {
  outline: 2px solid var(--doc-primary);
  outline-offset: 2px;
}
.folio-read-only-picker__value {
  overflow: hidden;
  font-size: 13px;
  text-overflow: ellipsis;
  white-space: nowrap;
}
</style>
