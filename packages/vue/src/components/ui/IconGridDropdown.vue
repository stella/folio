<!--
  Vue port of packages/react/src/components/ui/IconGridDropdown.tsx —
  generic icon-row dropdown used by image toolbar controls. Same
  trigger + chevron + active-highlight; close behaviour goes
  through the shared Popover (Escape + scroll handled centrally).
  While `readOnlyGate` is set the trigger stays focusable and reports the
  attempt instead of opening the panel.
-->
<template>
  <Popover
    :open="isOpen"
    @update:open="(v: boolean) => (isOpen = v)"
    @close="isOpen = false"
  >
    <template #trigger="{ toggle }">
      <button
        type="button"
        class="docx-icon-grid__btn"
        :class="{ 'docx-icon-grid__btn--open': isOpen }"
        v-bind="gatedButtonAttrs(readOnlyGate, tooltipContent)"
        :aria-label="ariaLabel ?? tooltipContent"
        :aria-expanded="readOnlyGate ? undefined : isOpen"
        :aria-haspopup="readOnlyGate ? undefined : 'true'"
        @mousedown.prevent
        @click.prevent="
          readOnlyGate ? reportGatedPress(readOnlyGate, $event) : toggle()
        "
      >
        <MaterialSymbol :name="triggerIcon" :size="20" />
        <MaterialSymbol name="arrow_drop_down" :size="14" />
        <ControlReasonHint
          v-if="readOnlyGate"
          :reason="readOnlyGate.description"
          :label="tooltipContent"
        />
      </button>
    </template>
    <template #panel>
      <div class="docx-icon-grid__panel">
        <button
          v-for="o in options"
          :key="o.value"
          type="button"
          class="docx-icon-grid__option"
          :class="{ 'docx-icon-grid__option--active': activeValue === o.value }"
          :title="o.label"
          @click.prevent="select(o.value)"
        >
          <MaterialSymbol :name="o.iconName" :size="18" />
        </button>
      </div>
    </template>
  </Popover>
</template>

<script setup lang="ts" generic="T extends string">
import { useFolioUI } from "../../ui/folio-ui";
import ControlReasonHint from "../ControlReasonHint.vue";
import {
  gatedButtonAttrs,
  type ReadOnlyGate,
  reportGatedPress,
  useGatedOpen,
} from "../toolbarReadOnly";
import MaterialSymbol from "./MaterialSymbol.vue";

export type IconGridOption<V extends string = string> = {
  value: V;
  label: string;
  iconName: string;
};

const props = withDefaults(
  defineProps<{
    options: IconGridOption<T>[];
    activeValue?: T | null;
    triggerIcon: string;
    tooltipContent: string;
    readOnlyGate?: ReadOnlyGate | null;
    ariaLabel?: string;
  }>(),
  { readOnlyGate: null },
);

const emit = defineEmits<{
  (e: "select", value: T): void;
}>();

// Resolve Popover from the FolioUI injection provider so a host override
// takes effect here too (previously a static import).
const { Popover } = useFolioUI();

const isOpen = useGatedOpen(() => props.readOnlyGate);

function select(value: T) {
  emit("select", value);
  isOpen.value = false;
}
</script>

<style scoped>
.docx-icon-grid__btn {
  display: inline-flex;
  align-items: center;
  gap: 0;
  height: 28px;
  padding: 0 4px;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--doc-text-muted);
  cursor: pointer;
}
.docx-icon-grid__btn:hover:not([aria-disabled="true"]) {
  background: var(--doc-bg-hover);
  color: var(--doc-text);
}
.docx-icon-grid__btn--open {
  background: var(--doc-bg-hover);
}
.docx-icon-grid__btn[aria-disabled="true"] {
  opacity: 0.3;
  cursor: not-allowed;
}
.docx-icon-grid__panel {
  display: flex;
  gap: 2px;
  padding: 6px;
  border-radius: 8px;
}
.docx-icon-grid__option {
  width: 32px;
  height: 32px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: var(--doc-text-muted);
  cursor: pointer;
}
.docx-icon-grid__option:hover {
  background: var(--doc-bg-hover);
}
.docx-icon-grid__option--active {
  background: var(--doc-primary-light);
  color: var(--doc-primary);
}
</style>
