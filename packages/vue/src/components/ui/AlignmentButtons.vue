<!--
  Vue port of packages/react/src/components/ui/AlignmentButtons.tsx —
  single trigger that shows the active alignment icon + chevron;
  click opens a popover with Left / Center / Right / Justify
  buttons. Close behaviour via shared Popover. While `readOnlyGate` is set it
  renders a stand-in showing the current alignment, with nothing to open.
-->
<template>
  <ReadOnlyPicker
    v-if="readOnlyGate"
    :gate="readOnlyGate"
    :label="t('alignmentGroup')"
    :value="currentLabel"
    data-testid="toolbar-alignment"
  >
    <MaterialSymbol :name="currentIcon" :size="20" />
  </ReadOnlyPicker>
  <Popover
    v-else
    :open="isOpen"
    @update:open="(v: boolean) => (isOpen = v)"
    @close="isOpen = false"
  >
    <template #trigger="{ toggle }">
      <button
        type="button"
        class="docx-align__btn"
        :class="{ 'docx-align__btn--open': isOpen }"
        data-testid="toolbar-alignment"
        :title="`${t('alignmentGroup')}: ${currentLabel}`"
        :aria-label="`${t('alignmentGroup')} ${currentLabel}`"
        :aria-expanded="isOpen"
        aria-haspopup="true"
        @click.prevent="toggle"
      >
        <MaterialSymbol :name="currentIcon" :size="20" />
        <MaterialSymbol name="arrow_drop_down" :size="14" />
      </button>
    </template>
    <template #panel>
      <div class="docx-align__panel">
        <button
          v-for="o in OPTIONS"
          :key="o.value"
          type="button"
          class="docx-align__option"
          :class="{ 'docx-align__option--active': value === o.value }"
          :title="`${t(o.labelKey)} (${t(o.shortcutKey)})`"
          :aria-label="t(o.labelKey)"
          @click.prevent="select(o.value)"
        >
          <MaterialSymbol :name="o.icon" :size="20" />
        </button>
      </div>
    </template>
  </Popover>
</template>

<script setup lang="ts">
import { computed } from "vue";

import { useTranslation } from "../../i18n";
import { useFolioUI } from "../../ui/folio-ui";
import ReadOnlyPicker from "../ReadOnlyPicker.vue";
import { type ReadOnlyGate, useGatedOpen } from "../toolbarReadOnly";
import type { ParagraphAlignment } from "./AlignmentButtons.types";
import MaterialSymbol from "./MaterialSymbol.vue";

// Resolve Popover from the FolioUI injection provider so a host override
// takes effect here too (previously a static import).
const { Popover } = useFolioUI();

const props = withDefaults(
  defineProps<{
    value?: ParagraphAlignment;
    /** While set, the picker is a read-only stand-in (see ReadOnlyPicker). */
    readOnlyGate?: ReadOnlyGate | null;
  }>(),
  { value: "left", readOnlyGate: null },
);

const { t } = useTranslation();

const emit = defineEmits<{
  (e: "change", alignment: ParagraphAlignment): void;
}>();

const isOpen = useGatedOpen(() => props.readOnlyGate);

// Catalog keys match Toolbar.vue's alignment strip and React's
// AlignmentButtons.
const OPTIONS = [
  {
    value: "left",
    labelKey: "alignLeft",
    icon: "format_align_left",
    shortcutKey: "alignment.alignLeftShortcut",
  },
  {
    value: "center",
    labelKey: "alignCenter",
    icon: "format_align_center",
    shortcutKey: "alignment.centerShortcut",
  },
  {
    value: "right",
    labelKey: "alignRight",
    icon: "format_align_right",
    shortcutKey: "alignment.alignRightShortcut",
  },
  {
    value: "both",
    labelKey: "justify",
    icon: "format_align_justify",
    shortcutKey: "alignment.justifyShortcut",
  },
] as const satisfies readonly {
  value: ParagraphAlignment;
  labelKey: string;
  icon: string;
  shortcutKey: string;
}[];

const currentOption = computed(
  () => OPTIONS.find((o) => o.value === props.value) ?? OPTIONS[0],
);
const currentIcon = computed(() => currentOption.value.icon);
const currentLabel = computed(() => t(currentOption.value.labelKey));

function select(v: ParagraphAlignment) {
  emit("change", v);
  isOpen.value = false;
}
</script>

<style scoped>
.docx-align__btn {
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
.docx-align__btn:hover {
  background: var(--doc-bg-hover);
  color: var(--doc-text);
}
.docx-align__btn--open {
  background: var(--doc-bg-hover);
}
.docx-align__panel {
  display: flex;
  gap: 2px;
  padding: 6px;
  border-radius: 8px;
}
.docx-align__option {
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
.docx-align__option:hover {
  background: var(--doc-bg-hover);
}
.docx-align__option--active {
  background: var(--doc-primary-light);
  color: var(--doc-primary);
}
</style>
