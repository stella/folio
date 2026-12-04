<!--
  A color picker while read-only: the picker's icon over a swatch of the
  current color, named with it ("Font color #C00000", "Cell fill color No
  color"). A host may inject its own ColorPicker, so this stands in for it
  rather than asking it to gate itself.
-->
<template>
  <ReadOnlyPicker :gate="gate" :label="label" :value="valueLabel">
    <span class="folio-read-only-color">
      <MaterialSymbol :name="icon ?? COLOR_PICKER_ICON[mode]" :size="18" />
      <span
        class="folio-read-only-color__swatch"
        :class="{
          'is-none': swatch.type === 'none',
          'is-light': swatch.type === 'color' && isLightColor(swatch.css),
        }"
        :style="{ background: swatchCss(swatch) }"
      />
    </span>
  </ReadOnlyPicker>
</template>

<script setup lang="ts">
import { computed } from "vue";

import type { ColorValue, Theme } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";

import { useTranslation } from "../i18n";
import ReadOnlyPicker from "./ReadOnlyPicker.vue";
import type { ReadOnlyGate } from "./toolbarReadOnly";
import {
  COLOR_PICKER_ICON,
  type ColorPickerMode,
  colorSwatch,
  isLightColor,
  swatchCss,
} from "./ui/colorSwatch";
import MaterialSymbol from "./ui/MaterialSymbol.vue";

const props = defineProps<{
  gate: ReadOnlyGate;
  mode: ColorPickerMode;
  /** What the picker sets ("Font color"); its name starts with this. */
  label: string;
  value?: DeepReadonly<ColorValue> | string | undefined;
  theme?: DeepReadonly<Theme> | null | undefined;
  /** Overrides the mode's icon. */
  icon?: string | undefined;
}>();

const { t } = useTranslation();

const swatch = computed(() =>
  colorSwatch(props.mode, props.value, props.theme),
);

const valueLabel = computed(() => {
  const current = swatch.value;
  switch (current.type) {
    case "automatic":
      return t("colorPicker.automatic");
    case "none":
      return t("colorPicker.noColor");
    case "color":
      return current.css;
  }
});
</script>

<style scoped>
.folio-read-only-color {
  display: flex;
  flex-direction: column;
  align-items: center;
}
.folio-read-only-color__swatch {
  display: block;
  width: 16px;
  height: 4px;
  margin-top: -2px;
  border-radius: 1px;
}
.folio-read-only-color__swatch.is-light {
  outline: 1px solid var(--doc-border-input);
}
.folio-read-only-color__swatch.is-none {
  outline: 1px dashed var(--doc-border-input);
}
</style>
