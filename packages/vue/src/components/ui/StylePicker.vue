<!--
  Vue port of packages/react/src/components/ui/StylePicker.tsx —
  paragraph style picker (Normal / Title / Subtitle / Heading 1-3 / etc).
  Same default styles + same font-size/weight preview. Native
  <select> rather than radix-vue. While `readOnlyGate` is set it renders a
  stand-in showing the current style, with nothing to open.
-->
<template>
  <ReadOnlyPicker
    v-if="readOnlyGate"
    :gate="readOnlyGate"
    :label="t('styles.selectAriaLabel')"
    :value="currentName"
    :class="className"
  />
  <Select
    v-else
    class="docx-style-picker"
    :value="value ?? 'Normal'"
    :items="selectItems"
    :class="className"
    :aria-label="t('styles.selectAriaLabel')"
    @change="onSelectChange"
  />
</template>

<script setup lang="ts">
import { computed } from "vue";

import { useTranslation } from "../../i18n";
import { useFolioUI } from "../../ui/folio-ui";
import type { FolioSelectItem } from "../../ui/folio-ui";
import ReadOnlyPicker from "../ReadOnlyPicker.vue";
import type { ReadOnlyGate } from "../toolbarReadOnly";
import type { StyleOption } from "./StylePicker.types";

// Resolve Select from the FolioUI injection provider so a host override
// takes effect here too (previously a native `<select>`).
const { Select } = useFolioUI();

const props = withDefaults(
  defineProps<{
    value?: string;
    styles?: StyleOption[];
    /** While set, the picker is a read-only stand-in (see ReadOnlyPicker). */
    readOnlyGate?: ReadOnlyGate | null;
    className?: string;
  }>(),
  { readOnlyGate: null },
);

const { t } = useTranslation();

const emit = defineEmits<{
  (e: "change", styleId: string): void;
}>();

const DEFAULT_STYLES: StyleOption[] = [
  { styleId: "Normal", name: "Normal text" },
  { styleId: "Title", name: "Title" },
  { styleId: "Subtitle", name: "Subtitle" },
  { styleId: "Heading1", name: "Heading 1" },
  { styleId: "Heading2", name: "Heading 2" },
  { styleId: "Heading3", name: "Heading 3" },
];

const resolvedStyles = computed(() => props.styles ?? DEFAULT_STYLES);

const selectItems = computed<FolioSelectItem[]>(() =>
  resolvedStyles.value.map((s) => ({ value: s.styleId, label: s.name })),
);

const currentName = computed(() => {
  const current = props.value ?? "Normal";
  return (
    resolvedStyles.value.find((s) => s.styleId === current)?.name ?? current
  );
});

function onSelectChange(value: string) {
  emit("change", value);
}
</script>

<style scoped>
.docx-style-picker {
  height: 28px;
  font-size: 13px;
  min-width: 100px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  padding: 0 6px;
  background: var(--doc-surface);
  cursor: pointer;
}
</style>
