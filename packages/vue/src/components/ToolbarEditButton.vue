<!--
  An edit button of the formatting rails (Toolbar, FormattingBar). Every
  press acts on its click (pointer, Enter, Space, assistive technology);
  mousedown is cancelled so the editor keeps its selection. While
  `gate` is set it stays focusable (`aria-disabled`, not `disabled`), a
  `ControlReasonHint` after it gives the read-only reason, and a press reports
  the attempt instead of acting. `disabled` (nothing to act on, such as
  nothing to undo) wins over the gate: editing would not make the control
  usable either. The hint is a second root, so the caller's attributes are
  merged onto the button explicitly.
-->
<template>
  <button
    type="button"
    v-bind="mergeProps(gatedButtonAttrs(activeGate, title), $attrs)"
    :disabled="disabled"
    @mousedown.prevent
    @click="onClick"
  >
    <slot />
  </button>
  <ControlReasonHint
    v-if="activeGate"
    :reason="activeGate.description"
    :label="title"
  />
</template>

<script setup lang="ts">
import { computed, mergeProps } from "vue";

import ControlReasonHint from "./ControlReasonHint.vue";
import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
} from "./toolbarReadOnly";

defineOptions({ inheritAttrs: false });

const props = withDefaults(
  defineProps<{
    gate: ReadOnlyGate | null;
    title?: string;
    disabled?: boolean;
  }>(),
  { disabled: false },
);

const emit = defineEmits<{
  (e: "activate"): void;
}>();

const activeGate = computed(() => (props.disabled ? null : props.gate));

function onClick(event: MouseEvent): void {
  if (activeGate.value !== null) {
    reportGatedPress(activeGate.value, event);
    return;
  }
  emit("activate");
}
</script>
