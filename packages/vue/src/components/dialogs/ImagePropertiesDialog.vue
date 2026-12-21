<!--
  Image Properties dialog — ported from the upstream docx-editor Vue adapter.
-->
<template>
  <FolioDialog
    :open="isOpen"
    :aria-label="t('dialogs.imageProperties.title')"
    :style="{ minWidth: '400px', maxWidth: '90vw' }"
    @close="close"
  >
    <div class="dialog__header">
      <span class="dialog__title">{{
        t("dialogs.imageProperties.title")
      }}</span>
      <button
        class="dialog__close"
        :aria-label="t('common.closeDialog')"
        @click="close"
      >
        ✕
      </button>
    </div>
    <div class="dialog__body">
      <!-- Alt text -->
      <div class="field">
        <label class="field__label">{{
          t("dialogs.imageProperties.altText")
        }}</label>
        <textarea
          v-model="altText"
          class="field__textarea"
          :placeholder="t('dialogs.imageProperties.altTextPlaceholder')"
          rows="2"
        ></textarea>
      </div>

      <!-- Wrap type -->
      <div class="field">
        <label class="field__label">{{
          t("dialogs.imageProperties.textWrapping")
        }}</label>
        <select v-model="wrapType" class="field__select">
          <option value="inline">
            {{ t("dialogs.imageProperties.wrapOptions.inline") }}
          </option>
          <option value="wrapRight">
            {{ t("dialogs.imageProperties.wrapOptions.wrapRight") }}
          </option>
          <option value="wrapLeft">
            {{ t("dialogs.imageProperties.wrapOptions.wrapLeft") }}
          </option>
          <option value="topAndBottom">
            {{ t("dialogs.imageProperties.wrapOptions.topAndBottom") }}
          </option>
          <option value="behind">
            {{ t("dialogs.imageProperties.wrapOptions.behind") }}
          </option>
          <option value="inFront">
            {{ t("dialogs.imageProperties.wrapOptions.inFront") }}
          </option>
        </select>
      </div>

      <!-- Border -->
      <div class="field">
        <label class="field__label">{{
          t("dialogs.imageProperties.border")
        }}</label>
        <div class="field-row">
          <label
            >{{ t("dialogs.imageProperties.width") }}:
            <input
              v-model.number="borderWidth"
              type="number"
              min="0"
              max="20"
              step="0.5"
              class="field__input--small"
            />{{ t("common.px") }}
          </label>
          <label
            >{{ t("dialogs.imageProperties.style") }}:
            <select v-model="borderStyle" class="field__select--small">
              <option value="solid">
                {{ t("dialogs.imageProperties.borderStyles.solid") }}
              </option>
              <option value="dashed">
                {{ t("dialogs.imageProperties.borderStyles.dashed") }}
              </option>
              <option value="dotted">
                {{ t("dialogs.imageProperties.borderStyles.dotted") }}
              </option>
              <option value="double">
                {{ t("dialogs.imageProperties.borderStyles.double") }}
              </option>
            </select>
          </label>
          <label
            >{{ t("dialogs.imageProperties.color") }}:
            <input v-model="borderColor" type="color" class="field__color" />
          </label>
        </div>
      </div>

      <!-- Dimensions -->
      <div class="field">
        <label class="field__label">{{
          t("dialogs.imageProperties.dimensions")
        }}</label>
        <div class="field-row">
          <label
            >{{ t("dialogs.imageProperties.widthLabel") }}
            <input
              :value="width"
              type="number"
              min="1"
              max="2000"
              class="field__input--small"
              @input="onWidthInput"
            />{{ t("common.px") }}</label
          >
          <label
            >{{ t("dialogs.imageProperties.heightLabel") }}
            <input
              :value="height"
              type="number"
              min="1"
              max="2000"
              class="field__input--small"
              @input="onHeightInput"
            />{{ t("common.px") }}</label
          >
        </div>
        <label class="field__checkbox">
          <input v-model="lockRatio" type="checkbox" />
          {{ t("dialogs.imageProperties.lockAspectRatio") }}
        </label>
      </div>

      <div class="dialog__actions">
        <button class="dialog__btn" @click="close">
          {{ t("common.cancel") }}
        </button>
        <button
          class="dialog__btn dialog__btn--primary"
          @mousedown.prevent
          @click="apply"
        >
          {{ t("common.apply") }}
        </button>
      </div>
    </div>
  </FolioDialog>
</template>

<script setup lang="ts">
import { panic } from "better-result";
import type { EditorView } from "prosemirror-view";
import { ref, watch } from "vue";

import { resolveImageWrap } from "@stll/folio-core/prosemirror/commands/image";
import {
  commitImageAttrs,
  refuseLostPicture,
} from "@stll/folio-core/prosemirror/imageCommit";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";

import { useTranslation } from "../../i18n";
import { useFolioUI } from "../../ui/folio-ui";

const { t } = useTranslation();

// Resolve Dialog from the FolioUI injection provider so a host override
// takes effect here too (previously a hand-rolled overlay + dialog div pair).
const { Dialog: FolioDialog } = useFolioUI();

const props = defineProps<{
  isOpen: boolean;
  view: EditorView | null;
  pmPos: number | null;
}>();

const emit = defineEmits<{
  (e: "close"): void;
}>();

const altText = ref("");
const wrapType = ref("inline");
const borderWidth = ref(0);
const borderStyle = ref("solid");
const borderColor = ref("#000000");
const width = ref(200);
const height = ref(150);
const lockRatio = ref(true);
let aspectRatio = 1;
// The layout the dialog opened with: an apply that keeps it changes only the
// picture's properties.
let loadedLayout = { width: 200, height: 150, wrapType: "inline" };

// Load current image attrs when dialog opens
watch(
  () => props.isOpen,
  (open) => {
    if (!open || !props.view || props.pmPos === null) return;
    try {
      const node = props.view.state.doc.nodeAt(props.pmPos);
      if (node && node.type.name === "image") {
        const attrs = node.attrs;
        altText.value = attrs["alt"] || "";
        borderWidth.value = attrs["borderWidth"] || 0;
        borderStyle.value = attrs["borderStyle"] || "solid";
        borderColor.value = attrs["borderColor"] || "#000000";
        width.value = attrs["width"] || 200;
        height.value = attrs["height"] || 150;
        aspectRatio = width.value / (height.value || 1);
        lockRatio.value = true;

        // Derive wrap type from attrs
        const dm = attrs["displayMode"];
        const cf = attrs["cssFloat"];
        const wt = attrs["wrapType"];
        if (dm === "float" && cf === "left") wrapType.value = "wrapRight";
        else if (dm === "float" && cf === "right") wrapType.value = "wrapLeft";
        else if (dm === "block") wrapType.value = "topAndBottom";
        else if (wt === "behind") wrapType.value = "behind";
        else if (wt === "inFront") wrapType.value = "inFront";
        else wrapType.value = "inline";
        loadedLayout = {
          width: width.value,
          height: height.value,
          wrapType: wrapType.value,
        };
      }
    } catch {
      /* ignore */
    }
  },
  // Immediate: the editor mounts a dialog only while it is open.
  { immediate: true },
);

function onWidthInput(e: Event) {
  if (!(e.target instanceof HTMLInputElement)) return;
  const val = Number(e.target.value);
  if (isNaN(val) || val < 1) return;
  width.value = val;
  if (lockRatio.value && aspectRatio > 0) {
    height.value = Math.round(val / aspectRatio);
  }
}

function onHeightInput(e: Event) {
  if (!(e.target instanceof HTMLInputElement)) return;
  const val = Number(e.target.value);
  if (isNaN(val) || val < 1) return;
  height.value = val;
  if (lockRatio.value && aspectRatio > 0) {
    width.value = Math.round(val * aspectRatio);
  }
}

function close() {
  emit("close");
}

function apply() {
  const v = props.view;
  if (!v) return;

  // The wrap list names fewer wraps than a drawing can have: restating an
  // untouched one would rewrite the drawing's own wrap.
  const wrapChanged = wrapType.value !== loadedLayout.wrapType;
  const layoutChanged =
    wrapChanged ||
    width.value !== loadedLayout.width ||
    height.value !== loadedLayout.height;
  const edit = layoutChanged
    ? DOCUMENT_EDIT_KIND.pictureLayout
    : DOCUMENT_EDIT_KIND.pictureProperties;
  const outcome =
    props.pmPos === null
      ? refuseLostPicture(v, edit)
      : commitImageAttrs(
          v,
          props.pmPos,
          {
            alt: altText.value,
            width: width.value,
            height: height.value,
            borderWidth: borderWidth.value || undefined,
            borderStyle: borderWidth.value > 0 ? borderStyle.value : undefined,
            borderColor: borderWidth.value > 0 ? borderColor.value : undefined,
            ...(wrapChanged ? resolveImageWrap(wrapType.value) : null),
          },
          edit,
        );
  switch (outcome.type) {
    case "applied":
    case "unchanged":
      close();
      return;
    // The editor has told the user why; the dialog stays open.
    case "refused":
      return;
    default:
      outcome satisfies never;
      panic("Unhandled picture edit outcome");
  }
}
</script>

<style scoped>
/* The overlay + dialog box (background, border, shadow, centering) now come
   from the injected Dialog primitive (see the `<FolioDialog>` usage above);
   its width constraints are passed as an inline `:style` since Vue's scoped
   CSS can't reach into a child component's own template nodes. Divergence:
   the default's shadow/z-index (0 4px 20px / 10000) differ slightly from
   this dialog's old bespoke 0 8px 30px / 300 — a pre-existing inconsistency
   with the other 4 dialogs, now unified. Escape now also closes this dialog
   (previously `@keydown.stop` blocked it — the only one of the 5 without
   Escape-to-close; the shared default fixes that inconsistency too). */
.dialog__header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 12px 16px;
  border-bottom: 1px solid var(--doc-border);
}
.dialog__title {
  font-weight: 600;
  font-size: 14px;
  color: var(--doc-text);
}
.dialog__close {
  border: none;
  background: transparent;
  cursor: pointer;
  font-size: 14px;
  color: var(--doc-text-muted);
  width: 24px;
  height: 24px;
  display: flex;
  align-items: center;
  justify-content: center;
  border-radius: 4px;
}
.dialog__close:hover {
  background: var(--doc-bg-hover);
}
.dialog__body {
  padding: 16px;
}
.dialog__actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
  margin-top: 16px;
}
.dialog__btn {
  padding: 6px 16px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  cursor: pointer;
  font-size: 13px;
  background: var(--doc-surface);
}
.dialog__btn--primary {
  background: var(--doc-primary);
  color: var(--doc-on-primary);
  border-color: var(--doc-primary);
}
.dialog__btn--primary:hover {
  background: var(--doc-primary-hover);
}

.field {
  margin-bottom: 14px;
}
.field__label {
  display: block;
  font-size: 12px;
  font-weight: 500;
  color: var(--doc-text-muted);
  margin-bottom: 4px;
}
.field__textarea {
  width: 100%;
  padding: 6px 10px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  font-size: 13px;
  outline: none;
  resize: vertical;
  box-sizing: border-box;
  font-family: inherit;
}
.field__textarea:focus {
  border-color: var(--doc-primary);
}
.field__select {
  width: 100%;
  padding: 6px 10px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  font-size: 13px;
  outline: none;
  background: var(--doc-surface);
}
.field__select--small {
  padding: 4px 6px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  font-size: 12px;
  background: var(--doc-surface);
}
.field__input--small {
  width: 60px;
  padding: 4px 6px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  font-size: 12px;
}
.field__color {
  width: 32px;
  height: 26px;
  border: 1px solid var(--doc-border-dark);
  border-radius: 4px;
  padding: 1px;
  cursor: pointer;
}
.field-row {
  display: flex;
  align-items: center;
  gap: 12px;
  font-size: 12px;
  color: var(--doc-text-muted);
  flex-wrap: wrap;
}
.field__checkbox {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  color: var(--doc-text-muted);
  margin-top: 6px;
  cursor: pointer;
}
</style>
