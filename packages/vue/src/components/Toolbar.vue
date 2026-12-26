<!--
  The formatting rail — Vue counterpart of React's <Toolbar>
  (packages/react/src/components/Toolbar.tsx). Button order, dropdowns,
  and groupings match React's render order so the parity preview shows
  the same rail in the same sequence. Rendered by DocxEditor and
  exposed publicly as `Toolbar`.

  Some labels remap to existing flat catalog keys (e.g. `formattingBar.undo` ->
  `undo`, `alignment.center` -> `alignCenter`, the font-size field label ->
  `fontSize`, the font-size step buttons -> `decreaseFontSize` /
  `increaseFontSize`).

  The image-context group's wrap/transform dropdowns (`ImageWrapDropdown` /
  `ImageTransformDropdown`, built on `IconGridDropdown`) render when a
  NodeSelection lands on an image; they drive the `image-wrap-type` /
  `image-transform` emits the host routes into `useImageActions`.

  While `readOnly` is set, edit controls stay focusable and explain why
  (`aria-disabled`, tooltip with the reason); activating one, or pressing an
  editing shortcut on the rail, calls `readOnly.onEditAttempt` instead of
  acting. Pickers show their value with no menu to open. Zoom, panels, the
  review display mode and the editing-mode dropdown stay usable.
-->
<template>
  <div class="basic-toolbar" v-if="view" @keydown="onKeyDown">
    <!-- 1. Undo / Redo -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('undoShortcut')"
      :aria-label="t('undo')"
      :disabled="!canUndo"
      @activate="undo"
    >
      <MaterialSymbol name="undo" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('redoShortcut')"
      :aria-label="t('redo')"
      :disabled="!canRedo"
      @activate="redo"
    >
      <MaterialSymbol name="redo" />
    </ToolbarEditButton>

    <span class="divider" />

    <!-- 2. Zoom (compact: -, 100%, +) -->
    <div
      v-if="showZoomControl"
      class="toolbar-dropdown zoom-group"
      ref="zoomDropdownRef"
    >
      <button
        class="size-btn"
        @mousedown.prevent
        @click="$emit('zoom-out')"
        :disabled="isMinZoom"
        :title="t('zoom.zoomOut')"
      >
        −
      </button>
      <button
        class="toolbar-dropdown__trigger zoom-trigger"
        @mousedown.prevent
        @click="toggleDropdown('zoom')"
        :aria-expanded="openDropdown === 'zoom'"
        aria-haspopup="listbox"
        :title="t('zoom.zoomLevel')"
      >
        {{ zoomPercent }}%
        <MaterialSymbol class="chevron" name="arrow_drop_down" :size="16" />
      </button>
      <button
        class="size-btn"
        @mousedown.prevent
        @click="$emit('zoom-in')"
        :disabled="isMaxZoom"
        :title="t('zoom.zoomIn')"
      >
        +
      </button>
      <div
        v-if="openDropdown === 'zoom'"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu zoom-menu"
      >
        <button
          v-for="p in zoomPresets"
          :key="p"
          class="toolbar-dropdown__item"
          :class="{ active: zoomPercent === Math.round(p * 100) }"
          @mousedown.prevent
          @click="$emit('zoom-set', p)"
        >
          {{ Math.round(p * 100) }}%
        </button>
      </div>
    </div>

    <span class="divider" />

    <!-- 3. Style Picker -->
    <div class="toolbar-dropdown" ref="styleDropdownRef">
      <ToolbarEditButton
        class="toolbar-dropdown__trigger style-trigger"
        :gate="gate"
        v-bind="
          pickerTriggerAttrs(
            'style',
            t('styles.selectAriaLabel'),
            currentStyleLabel,
          )
        "
        :title="t('styles.selectAriaLabel')"
        @activate="toggleDropdown('style')"
      >
        {{ currentStyleLabel }}
        <MaterialSymbol class="chevron" name="arrow_drop_down" :size="16" />
      </ToolbarEditButton>
      <div
        v-if="openDropdown === 'style'"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu style-menu"
      >
        <button
          v-for="s in resolvedParagraphStyles"
          :key="s.id"
          class="toolbar-dropdown__item"
          :class="{
            active: (ctx.paragraphFormatting.styleId || 'Normal') === s.id,
          }"
          @mousedown.prevent
          @click="handleApplyStyle(s.id)"
        >
          <!-- Spread into a fresh literal so it gets the implicit CSS-var index
               signature Vue's CSSProperties expects (a named interface lacks it). -->
          <span :style="{ ...s.previewStyle }">{{ s.label }}</span>
        </button>
      </div>
    </div>

    <span class="divider" />

    <!-- 4. Font Family Picker -->
    <div class="toolbar-dropdown" ref="fontDropdownRef">
      <ToolbarEditButton
        class="toolbar-dropdown__trigger font-trigger"
        :gate="gate"
        v-bind="
          pickerTriggerAttrs(
            'font',
            t('font.selectAriaLabel'),
            currentFontFamily,
          )
        "
        :title="t('font.selectAriaLabel')"
        @activate="toggleDropdown('font')"
      >
        {{ currentFontFamily }}
        <MaterialSymbol class="chevron" name="arrow_drop_down" :size="16" />
      </ToolbarEditButton>
      <div
        v-if="openDropdown === 'font'"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu font-menu"
      >
        <template v-for="group in fontGroups" :key="group.label">
          <div
            v-if="group.fonts.length > 0"
            class="toolbar-dropdown__group-label"
          >
            {{ group.label }}
          </div>
          <button
            v-for="f in group.fonts"
            :key="f.name"
            class="toolbar-dropdown__item"
            :class="{ active: currentFontFamily === f.name }"
            :style="{ fontFamily: f.fontFamily }"
            @mousedown.prevent
            @click="setFont(f.name)"
          >
            {{ f.name }}
          </button>
        </template>
      </div>
    </div>

    <!-- 5. Font Size: −, value, + -->
    <div class="toolbar-dropdown font-size-group" ref="sizeDropdownRef">
      <ToolbarEditButton
        class="size-btn"
        :gate="gate"
        :title="t('decreaseFontSize')"
        :aria-label="t('decreaseFontSize')"
        @activate="decreaseFontSize"
      >
        −
      </ToolbarEditButton>
      <KeepFocusAcrossSwap :swapped="gate !== null">
        <ReadOnlyPicker
          v-if="gate"
          class="size-trigger"
          :gate="gate"
          :label="t('fontSize')"
          :value="String(currentFontSize)"
        />
        <input
          v-else
          class="size-trigger size-input"
          type="text"
          :value="currentFontSize"
          :title="t('fontSize')"
          :aria-label="t('fontSize')"
          @mousedown.stop
          @focus="onSizeFocus"
          :aria-expanded="openDropdown === 'size'"
          aria-haspopup="listbox"
          @input="onSizeInput"
          @keydown.up.prevent.stop="increaseFontSize()"
          @keydown.down.prevent.stop="decreaseFontSize()"
          @keydown.enter.prevent="commitFontSize($event)"
          @blur="onSizeBlur"
        />
      </KeepFocusAcrossSwap>
      <!-- Right after the field, so Tab moves from it into the presets. -->
      <div
        v-if="openDropdown === 'size'"
        ref="sizeMenuRef"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu size-menu"
        @focusout="onSizeMenuFocusOut"
      >
        <button
          v-for="s in fontSizePresets"
          :key="s"
          class="toolbar-dropdown__item"
          :class="{ active: currentFontSize === s }"
          @mousedown.prevent
          @click="pickFontSize(s)"
        >
          {{ s }}
        </button>
      </div>
      <ToolbarEditButton
        class="size-btn"
        :gate="gate"
        :title="t('increaseFontSize')"
        :aria-label="t('increaseFontSize')"
        @activate="increaseFontSize"
      >
        +
      </ToolbarEditButton>
    </div>

    <span class="divider" />

    <!-- 6. Bold / Italic / Underline / Strike -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('boldShortcut')"
      :aria-label="t('bold')"
      :class="{ active: ctx.textFormatting.bold }"
      @activate="execCommand('toggleBold')"
    >
      <MaterialSymbol name="format_bold" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('italicShortcut')"
      :aria-label="t('italic')"
      :class="{ active: ctx.textFormatting.italic }"
      @activate="execCommand('toggleItalic')"
    >
      <MaterialSymbol name="format_italic" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('underlineShortcut')"
      :aria-label="t('underline')"
      :class="{ active: !!ctx.textFormatting.underline }"
      @activate="execCommand('toggleUnderline')"
    >
      <MaterialSymbol name="format_underlined" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('formattingBar.strikethrough')"
      :aria-label="t('formattingBar.strikethrough')"
      :class="{ active: ctx.textFormatting.strike }"
      @activate="execCommand('toggleStrike')"
    >
      <MaterialSymbol name="strikethrough_s" />
    </ToolbarEditButton>

    <!-- 7. Text color — Word-style split button + advanced picker (theme
         matrix). A host may inject its own ColorPicker, so while read-only a
         stand-in replaces it rather than asking it to gate itself. -->
    <KeepFocusAcrossSwap :swapped="gate !== null">
      <ReadOnlyColorPicker
        v-if="gate"
        :gate="gate"
        mode="text"
        :label="t('fontColor')"
        :value="ctx.textFormatting.color"
        :theme="theme ?? null"
      />
      <ColorPicker
        v-else
        mode="text"
        :value="currentTextColorHex"
        :theme="theme ?? null"
        @change="onTextColor"
      />
    </KeepFocusAcrossSwap>

    <!-- 8. Highlight — Word-style split button + advanced picker -->
    <KeepFocusAcrossSwap :swapped="gate !== null">
      <ReadOnlyColorPicker
        v-if="gate"
        :gate="gate"
        mode="highlight"
        :label="t('formattingBar.highlightColor')"
        :value="ctx.textFormatting.highlight"
      />
      <ColorPicker
        v-else
        mode="highlight"
        :value="currentHighlightHex"
        :theme="theme ?? null"
        @change="onHighlight"
      />
    </KeepFocusAcrossSwap>

    <!-- 9. Link -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('formattingBar.insertLinkShortcut')"
      :aria-label="t('formattingBar.insertLink')"
      @activate="$emit('insert-link')"
    >
      <MaterialSymbol name="link" />
    </ToolbarEditButton>

    <!-- 10. Superscript / Subscript -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('formattingBar.superscriptShortcut')"
      :aria-label="t('formattingBar.superscript')"
      :class="{ active: ctx.textFormatting.vertAlign === 'superscript' }"
      @activate="execCommand('toggleSuperscript')"
    >
      <MaterialSymbol name="superscript" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('formattingBar.subscriptShortcut')"
      :aria-label="t('formattingBar.subscript')"
      :class="{ active: ctx.textFormatting.vertAlign === 'subscript' }"
      @activate="execCommand('toggleSubscript')"
    >
      <MaterialSymbol name="subscript" />
    </ToolbarEditButton>

    <span class="divider" />

    <!-- 11. Alignment dropdown (current align icon + chevron) -->
    <div class="toolbar-dropdown" ref="alignDropdownRef">
      <ToolbarEditButton
        class="toolbar-dropdown__trigger align-trigger"
        :gate="gate"
        v-bind="
          pickerTriggerAttrs(
            'align',
            t('alignmentGroup'),
            currentAlignmentLabel,
          )
        "
        :title="t('alignmentGroup')"
        @activate="toggleDropdown('align')"
      >
        <MaterialSymbol :name="alignIconName" />
        <MaterialSymbol class="chevron" name="arrow_drop_down" :size="16" />
      </ToolbarEditButton>
      <!-- Horizontal icon strip matching React's AlignmentButtons (icon-only,
           blue active state), not a vertical labeled menu. -->
      <div
        v-if="openDropdown === 'align'"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu align-strip"
      >
        <button
          class="align-strip__btn"
          :class="{ active: currentAlignment === 'left' }"
          :title="`${t('alignLeft')} (${t('alignment.alignLeftShortcut')})`"
          @mousedown.prevent
          @click="
            execCommand('alignLeft');
            openDropdown = null;
          "
        >
          <MaterialSymbol name="format_align_left" :size="18" />
        </button>
        <button
          class="align-strip__btn"
          :class="{ active: currentAlignment === 'center' }"
          :title="`${t('alignCenter')} (${t('alignment.centerShortcut')})`"
          @mousedown.prevent
          @click="
            execCommand('alignCenter');
            openDropdown = null;
          "
        >
          <MaterialSymbol name="format_align_center" :size="18" />
        </button>
        <button
          class="align-strip__btn"
          :class="{ active: currentAlignment === 'right' }"
          :title="`${t('alignRight')} (${t('alignment.alignRightShortcut')})`"
          @mousedown.prevent
          @click="
            execCommand('alignRight');
            openDropdown = null;
          "
        >
          <MaterialSymbol name="format_align_right" :size="18" />
        </button>
        <button
          class="align-strip__btn"
          :class="{ active: currentAlignment === 'both' }"
          :title="`${t('justify')} (${t('alignment.justifyShortcut')})`"
          @mousedown.prevent
          @click="
            execCommand('alignJustify');
            openDropdown = null;
          "
        >
          <MaterialSymbol name="format_align_justify" :size="18" />
        </button>
      </div>
    </div>

    <!-- 12. Lists + Indent -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('bulletList')"
      :aria-label="t('bulletList')"
      :class="{ active: ctx.listState.type === 'bullet' }"
      @activate="execCommand('toggleBulletList')"
    >
      <MaterialSymbol name="format_list_bulleted" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('numberedList')"
      :aria-label="t('numberedList')"
      :class="{ active: ctx.listState.type === 'numbered' }"
      @activate="execCommand('toggleNumberedList')"
    >
      <MaterialSymbol name="format_list_numbered" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('decreaseIndent')"
      :aria-label="t('decreaseIndent')"
      :disabled="!canOutdent"
      @activate="stepIndent('decrease')"
    >
      <MaterialSymbol name="format_indent_decrease" />
    </ToolbarEditButton>
    <ToolbarEditButton
      :gate="gate"
      :title="t('increaseIndent')"
      :aria-label="t('increaseIndent')"
      @activate="stepIndent('increase')"
    >
      <MaterialSymbol name="format_indent_increase" />
    </ToolbarEditButton>

    <!-- 13. Line Spacing -->
    <div class="toolbar-dropdown" ref="spacingDropdownRef">
      <ToolbarEditButton
        class="toolbar-dropdown__trigger"
        :gate="gate"
        v-bind="
          pickerTriggerAttrs(
            'spacing',
            t('lineSpacing.label'),
            currentLineSpacingLabel,
          )
        "
        :title="t('lineSpacing.label')"
        @activate="toggleDropdown('spacing')"
      >
        <MaterialSymbol name="format_line_spacing" />
        <MaterialSymbol class="chevron" name="arrow_drop_down" :size="16" />
      </ToolbarEditButton>
      <div
        v-if="openDropdown === 'spacing'"
        :style="dropdownMenuStyle"
        class="toolbar-dropdown__menu"
      >
        <button
          v-for="sp in lineSpacingOptions"
          :key="sp.value"
          class="toolbar-dropdown__item"
          :class="{ active: isCurrentLineSpacing(sp.value) }"
          @mousedown.prevent
          @click="setLineSpacing(sp.value)"
        >
          {{ lineSpacingLabel(sp) }}
        </button>
      </div>
    </div>

    <!-- 14. Clear Formatting -->
    <ToolbarEditButton
      :gate="gate"
      :title="t('formattingBar.clearFormatting')"
      :aria-label="t('formattingBar.clearFormatting')"
      @activate="handleClearFormatting"
    >
      <MaterialSymbol name="format_clear" />
    </ToolbarEditButton>

    <span class="divider" />

    <ToolbarEditButton
      :gate="gate"
      data-testid="toolbar-toggle-ruler"
      :title="t('ruler.toggle')"
      :aria-label="t('ruler.toggle')"
      :aria-pressed="rulerVisible"
      :class="{ active: rulerVisible }"
      @activate="$emit('toggle-ruler')"
    >
      <svg
        aria-hidden="true"
        width="20"
        height="20"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        stroke-width="1.7"
        stroke-linejoin="round"
      >
        <rect x="2" y="7" width="20" height="10" rx="1.5" />
        <path d="M6 7v4m3-4v2m3-2v4m3-4v2m3-2v4" />
      </svg>
    </ToolbarEditButton>
    <!-- 15. Side panels -->
    <button
      v-if="outlineDrawer"
      type="button"
      data-testid="toolbar-outline-toggle"
      :title="t('editor.showDocumentOutline')"
      :aria-label="t('editor.showDocumentOutline')"
      :aria-pressed="outlineDrawerOpen"
      :class="{ active: outlineDrawerOpen }"
      @mousedown.prevent
      @click="$emit('toggle-outline')"
    >
      <MaterialSymbol name="format_list_bulleted" />
    </button>
    <button
      type="button"
      data-testid="toolbar-comments-toggle"
      :title="t('formattingBar.commentsAndChanges')"
      :aria-label="t('formattingBar.commentsAndChanges')"
      :aria-pressed="commentsSidebarOpen"
      :class="{ active: commentsSidebarOpen }"
      @mousedown.prevent
      @click="$emit('toggle-sidebar')"
    >
      <MaterialSymbol name="comment" />
      <span
        v-if="commentCount > 0"
        data-testid="toolbar-comments-count"
        class="basic-toolbar__comment-count"
      >
        {{ commentCount > 99 ? "99+" : commentCount }}
      </span>
    </button>

    <!-- 15.5 Image context group — visible only when a NodeSelection lands on
         an image node. The wrap-mode + transform (rotate/flip) dropdowns feed
         the `image-wrap-type` / `image-transform` emits the host routes into
         `useImageActions`; the tune button opens image properties. -->
    <template v-if="imageContext">
      <span class="divider" />
      <ImageWrapDropdown
        :image-context="imageContext"
        :read-only-gate="gate"
        @change="(wrapType: string) => $emit('image-wrap-type', wrapType)"
      />
      <ImageTransformDropdown
        :read-only-gate="gate"
        @transform="
          (action: ImageTransformAction) => $emit('image-transform', action)
        "
      />
      <ToolbarEditButton
        :gate="gate"
        :title="t('formattingBar.imagePropertiesShortcut')"
        :aria-label="t('formattingBar.imageProperties')"
        @activate="$emit('image-properties')"
      >
        <MaterialSymbol name="tune" />
      </ToolbarEditButton>
    </template>

    <!-- 16. Table context buttons — visible only when cursor is in a
         table. Hosted via a named slot so the buttons render inline
         inside this pill instead of a separate row; the host passes the
         same `readOnly` to them. -->
    <slot name="table-context" />

    <!-- 17. Review controls — track-changes toggle + markup display-mode
         selector, gated on `showReviewControls` (mirrors React's
         `toolbarPriorityExtra`). Flows inline before the editing-mode
         dropdown with a divider. -->
    <template v-if="showReviewControls">
      <span class="divider" />
      <ReviewControls
        :track-changes-on="trackChangesOn"
        :display-mode="displayMode"
        :read-only="readOnly"
        @toggle-track-changes="$emit('toggle-track-changes')"
        @update:display-mode="
          (m: DisplayMode) => $emit('update:display-mode', m)
        "
      />
    </template>

    <!-- 18. Editing-mode dropdown — flows inline after the comments
         button with a divider before it. -->
    <span class="divider" />
    <EditingModeDropdown
      v-if="editorMode"
      :model-value="editorMode"
      @update:model-value="(m: EditorMode) => $emit('mode-change', m)"
    />
    <slot name="toolbar-extra" />
  </div>
</template>

<script setup lang="ts">
import { redoDepth, undoDepth } from "prosemirror-history";
import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { computed, ref, watch } from "vue";

import type {
  DisplayMode,
  ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import { listStateLevel, NO_LIST_STATE } from "@stll/folio-core/prosemirror";
import { clearFormatting } from "@stll/folio-core/prosemirror/commands/formatting";
import { applyIndentStep } from "@stll/folio-core/prosemirror/commands/indentStep";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import {
  extractSelectionContext,
  type SelectionContext,
} from "@stll/folio-core/prosemirror/plugins/selectionTracker";
import type { ColorValue, Style, Theme } from "@stll/folio-core/types/document";
import type { DeepReadonly } from "@stll/folio-core/types/documentModel";

import { useParagraphStyleOptions } from "../composables/useParagraphStyleOptions";
import { useToolbarDropdowns } from "../composables/useToolbarDropdowns";
import { useToolbarFontSize } from "../composables/useToolbarFontSize";
import { useTranslation } from "../i18n";
import { useFolioUI } from "../ui/folio-ui";
import {
  excludeFontsByName,
  type FontOption,
  normalizeFontFamilies,
} from "../utils/fontOptions";
import type { EditorMode } from "./DocxEditor/types";
import EditingModeDropdown from "./EditingModeDropdown.vue";
import KeepFocusAcrossSwap from "./KeepFocusAcrossSwap.vue";
import ReadOnlyColorPicker from "./ReadOnlyColorPicker.vue";
import ReadOnlyPicker from "./ReadOnlyPicker.vue";
import ReviewControls from "./ReviewControls.vue";
import {
  DEFAULT_ZOOM_PERCENT,
  defaultFonts,
  fontSizePresets,
  lineSpacingOptions,
  type LineSpacingPreset,
  ZOOM_PRESETS,
} from "./Toolbar/presets";
import ToolbarEditButton from "./ToolbarEditButton.vue";
import { reportGatedShortcut, useReadOnlyGate } from "./toolbarReadOnly";
import ImageTransformDropdown from "./ui/ImageTransformDropdown.vue";
import ImageWrapDropdown from "./ui/ImageWrapDropdown.vue";
import MaterialSymbol from "./ui/MaterialSymbol.vue";

// Resolve the ColorPicker primitive from the FolioUI injection provider so a
// host `components.ColorPicker` override renders here; falls back to the
// package default (ui/ColorPicker.vue) when rendered outside DocxEditor.
const { ColorPicker } = useFolioUI();

/**
 * A toolbar command factory: called with whatever arguments the specific
 * command needs, it returns a ProseMirror `Command`. Heterogeneous across
 * commands, so it is typed structurally rather than per-command.
 */
type CommandFactory = (...args: readonly unknown[]) => Command;

/** Rotate/flip actions the transform dropdown emits. */
type ImageTransformAction = "rotateCW" | "rotateCCW" | "flipH" | "flipV";

/**
 * Image context — populated by the host when a NodeSelection lands on
 * an image node. Drives the wrap dropdown's active-value math
 * (e.g. `displayMode === 'float'`) and the "Image properties" button.
 */
export type ImageToolbarContext = {
  wrapType: string;
  displayMode: string;
  cssFloat: string | null;
};

const props = withDefaults(
  defineProps<{
    // Optional-with-defaults (see the defaults below) so the EditorToolbar
    // default `#toolbar` slot can forward `$attrs` without vue-tsc demanding
    // these statically; `withDefaults` keeps them non-undefined internally.
    view?: EditorView | null;
    getCommands?: () => Record<string, CommandFactory>;
    stateTick?: number;
    /** History availability and commands from the owning editor session. */
    canUndo?: boolean;
    canRedo?: boolean;
    onUndo?: () => void;
    onRedo?: () => void;
    zoomPercent?: number;
    isMinZoom?: boolean;
    isMaxZoom?: boolean;
    zoomPresets?: number[];
    showZoomControl?: boolean;
    editorMode?: EditorMode;
    /** Whether to render the review controls (track-changes toggle + markup
      display-mode selector). Mirrors React's `showReviewControls` gate. */
    showReviewControls?: boolean;
    /** Whether track-changes (suggesting mode) is active — drives the toggle's
      pressed state and label. */
    trackChangesOn?: boolean;
    /** Current markup display mode — drives the display-mode selector's label. */
    displayMode?: DisplayMode;
    /** Why the document is read-only, and whom to tell when an edit control
      is used anyway; `null` while editable. */
    readOnly?: ToolbarReadOnly | null;
    /** Whether the comments sidebar is currently open — drives the
      active state on the comments toolbar button. */
    rulerVisible?: boolean;
    commentsSidebarOpen?: boolean;
    outlineDrawer?: boolean;
    outlineDrawerOpen?: boolean;
    commentCount?: number;
    /** Image-node selection context — when non-null, the image group
      (properties button) renders inline inside the pill. */
    imageContext?: ImageToolbarContext | null;
    /** Document theme — feeds the color picker's theme-color matrix. */
    theme?: DeepReadonly<Theme> | null;
    /** Optional custom font list matching React's `fontFamilies` prop. */
    fontFamilies?: ReadonlyArray<string | FontOption>;
    /**
     * Fonts the loaded document references that the browser can render (embedded
     * faces + system-resolved). Rendered in a "Document fonts" group, deduped
     * against `fontFamilies`. Managed by the editor, mirrors React's prop.
     */
    documentFonts?: ReadonlyArray<FontOption>;
    /** Paragraph styles from the loaded document (document.package.styles.styles).
      When present, the style picker shows the document's real styles + names,
      matching React's Toolbar `documentStyles` prop. Falls back to presets. */
    documentStyles?: DeepReadonly<Style[]>;
  }>(),
  // Defaults for the container-level props let this render as an inert empty
  // rail when unconfigured (e.g. the EditorToolbar default `#toolbar` slot
  // forwarding `$attrs`); Toolbar already `v-if="view"` gates its content.
  // `showReviewControls` defaults off here — DocxEditor.vue owns the
  // documented `default: true` and always passes the resolved value.
  {
    view: null,
    stateTick: 0,
    getCommands: () => ({}),
    showReviewControls: false,
    trackChangesOn: false,
    displayMode: "all-markup",
    readOnly: null,
    commentCount: 0,
  },
);

const { t } = useTranslation();
const gate = useReadOnlyGate(() => props.readOnly);

const emit = defineEmits<{
  (e: "find-replace"): void;
  (e: "insert-table"): void;
  (e: "insert-image"): void;
  (e: "insert-link"): void;
  (e: "insert-symbol"): void;
  (e: "insert-page-break"): void;
  (e: "insert-toc"): void;
  (e: "page-setup"): void;
  (e: "toggle-outline"): void;
  (e: "zoom-in"): void;
  (e: "zoom-out"): void;
  (e: "zoom-set", level: number): void;
  (e: "toggle-ruler"): void;
  (e: "toggle-sidebar"): void;
  (e: "apply-style", styleId: string): void;
  (e: "mode-change", mode: EditorMode): void;
  (e: "toggle-track-changes"): void;
  (e: "update:display-mode", mode: DisplayMode): void;
  (e: "image-wrap-type", wrapType: string): void;
  (e: "image-properties"): void;
  (e: "image-transform", action: ImageTransformAction): void;
}>();

// =========================================================================
// Dropdown state
// =========================================================================

const zoomPercent = computed(() => props.zoomPercent ?? DEFAULT_ZOOM_PERCENT);
const isMinZoom = computed(() => props.isMinZoom ?? false);
const isMaxZoom = computed(() => props.isMaxZoom ?? false);
const zoomPresets = computed(() => props.zoomPresets ?? ZOOM_PRESETS);
const showZoomControl = computed(() => props.showZoomControl ?? true);

const styleDropdownRef = ref<HTMLElement | null>(null);
const fontDropdownRef = ref<HTMLElement | null>(null);
const sizeDropdownRef = ref<HTMLElement | null>(null);
const sizeMenuRef = ref<HTMLElement | null>(null);
const alignDropdownRef = ref<HTMLElement | null>(null);
const spacingDropdownRef = ref<HTMLElement | null>(null);
const zoomDropdownRef = ref<HTMLElement | null>(null);

// `.basic-toolbar` uses `overflow-x: auto` for narrow-viewport scrolling,
// which forces overflow-y to clip per the CSS spec. Dropdowns therefore
// can't escape via `position: absolute` — `useToolbarDropdowns` renders
// each menu with `position: fixed` and recomputes coords on every open.
const {
  openDropdown,
  dropdownMenuStyle,
  toggleDropdown,
  recomputeDropdownPos,
} = useToolbarDropdowns({
  zoom: zoomDropdownRef,
  style: styleDropdownRef,
  font: fontDropdownRef,
  size: sizeDropdownRef,
  align: alignDropdownRef,
  spacing: spacingDropdownRef,
});

// Zoom stays usable while read-only; an edit menu open when editing stops
// closes, since its trigger no longer opens it.
watch(gate, (next) => {
  if (next !== null && openDropdown.value !== "zoom") openDropdown.value = null;
});

type EditPicker = "style" | "font" | "align" | "spacing";

type PickerTriggerAttrs =
  | { "aria-label": string }
  | { "aria-haspopup": "listbox"; "aria-expanded": boolean };

/**
 * A picker trigger's menu semantics while editable; while read-only it opens
 * nothing, so it drops them and its name carries the current value instead.
 */
function pickerTriggerAttrs(
  picker: EditPicker,
  label: string,
  value: string | undefined,
): PickerTriggerAttrs {
  if (gate.value === null)
    return {
      "aria-haspopup": "listbox",
      "aria-expanded": openDropdown.value === picker,
    };
  return { "aria-label": value === undefined ? label : `${label} ${value}` };
}

function onKeyDown(event: KeyboardEvent): void {
  if (gate.value !== null) reportGatedShortcut(gate.value, event);
}

// =========================================================================
// Selection context (reactive via stateTick)
// =========================================================================

const ctx = computed<SelectionContext>(() => {
  void props.stateTick;
  const v = props.view;
  if (!v) {
    return {
      hasSelection: false,
      isMultiParagraph: false,
      textFormatting: {},
      paragraphFormatting: {},
      startParagraphIndex: 0,
      endParagraphIndex: 0,
      listState: NO_LIST_STATE,
      activeCommentIds: [],
      inInsertion: false,
      inDeletion: false,
    };
  }
  return extractSelectionContext(v.state);
});

// =========================================================================
// Derived state for toolbar display
// =========================================================================

// All of the mark-driven displays (font family / size / colors) read from
// `ctx.value.textFormatting`, which is built by core's `extractSelectionContext`
// and correctly handles both cursor and range selections — including the
// "$from at a mark boundary" case. No local mark snapshot needed.

const currentFontFamily = computed(() => {
  const ff = ctx.value.textFormatting.fontFamily;
  return ff?.ascii || ff?.hAnsi || "Arial";
});

const currentFontSize = computed(() => {
  const sz = ctx.value.textFormatting.fontSize;
  return sz ? sz / 2 : 11; // half-points to points
});

const currentAlignment = computed(() => {
  return ctx.value.paragraphFormatting.alignment || "left";
});

const ALIGNMENT_LABEL_KEY = {
  left: "alignLeft",
  center: "alignCenter",
  right: "alignRight",
  both: "justify",
} as const satisfies Record<"left" | "center" | "right" | "both", string>;

const currentAlignmentLabel = computed(() => {
  const alignment = currentAlignment.value;
  return t(
    alignment === "center" || alignment === "right" || alignment === "both"
      ? ALIGNMENT_LABEL_KEY[alignment]
      : ALIGNMENT_LABEL_KEY.left,
  );
});

const alignIconName = computed(() => {
  switch (currentAlignment.value) {
    case "center":
      return "format_align_center";
    case "right":
      return "format_align_right";
    case "both":
      return "format_align_justify";
    default:
      return "format_align_left";
  }
});

// Style-picker options + current label (see useParagraphStyleOptions).
const { resolvedParagraphStyles, currentStyleLabel } = useParagraphStyleOptions(
  {
    documentStyles: () => props.documentStyles,
    currentStyleId: () => ctx.value.paragraphFormatting.styleId || "Normal",
    t,
  },
);

// Standalone toolbars use PM history; an owning session supplies its journal.
const canUndo = computed(() => {
  void props.stateTick;
  if (props.canUndo !== undefined) return props.canUndo;
  const v = props.view;
  return v ? undoDepth(v.state) > 0 : false;
});
const canRedo = computed(() => {
  void props.stateTick;
  if (props.canRedo !== undefined) return props.canRedo;
  const v = props.view;
  return v ? redoDepth(v.state) > 0 : false;
});

// Mirror React ListButtons.canOutdent (ListButtons.tsx:229) — outdent only fires
// when the cursor is in a list level > 0 OR the paragraph has a left indent.
const canOutdent = computed(() => {
  const c = ctx.value;
  const inListLevel = listStateLevel(c.listState) > 0;
  const hasIndent = (c.paragraphFormatting.indentLeft ?? 0) > 0;
  return inListLevel || hasIndent;
});

// Hex (no `#`, uppercase) of the currently-applied text color, for matching
// the active swatch in the text-color dropdown. Mirrors React's
// `selectedColor` prop on `<StandardColors>` (ColorPicker.tsx:707).
const currentTextColorHex = computed<string | undefined>(() => {
  const rgb = ctx.value.textFormatting.color?.rgb;
  return rgb ? rgb.replace(/^#/, "").toUpperCase() : undefined;
});

// Same for highlight color — React's highlight ColorPicker passes
// `currentFormatting.highlight` straight through as `selectedColor`.
const currentHighlightHex = computed<string | undefined>(() => {
  const h = ctx.value.textFormatting.highlight;
  if (!h || h === "none") return undefined;
  return h.replace(/^#/, "").toUpperCase();
});

// =========================================================================
// Constants
// =========================================================================

const normalizedFonts = computed(
  () => normalizeFontFamilies(props.fontFamilies) ?? defaultFonts,
);
// Document fonts shown above the built-in list, minus any the list already
// covers (case-insensitive) so a font never appears twice.
const docFonts = computed(() =>
  excludeFontsByName(
    props.documentFonts,
    normalizedFonts.value.map((f) => f.name),
  ),
);
const fontGroups = computed(() => [
  {
    label: t("font.documentFonts"),
    fonts: docFonts.value,
  },
  {
    label: t("font.sansSerif"),
    fonts: normalizedFonts.value.filter(
      (font) => font.category === "sans-serif",
    ),
  },
  {
    label: t("font.serif"),
    fonts: normalizedFonts.value.filter((font) => font.category === "serif"),
  },
  {
    label: t("font.monospace"),
    fonts: normalizedFonts.value.filter(
      (font) => font.category === "monospace",
    ),
  },
  {
    label: t("font.other"),
    fonts: normalizedFonts.value.filter(
      (font) => !font.category || font.category === "other",
    ),
  },
]);

// =========================================================================
// Command helpers
// =========================================================================

function undo(): void {
  if (props.onUndo) {
    props.onUndo();
    return;
  }
  execCommand("undo");
}

function redo(): void {
  if (props.onRedo) {
    props.onRedo();
    return;
  }
  execCommand("redo");
}

function execCommand(name: string, ...args: unknown[]) {
  const v = props.view;
  if (!v) return;
  const cmds = props.getCommands();
  const cmdFactory = cmds[name];
  if (!cmdFactory) {
    if (typeof console !== "undefined")
      console.warn("[Toolbar] command not found:", name);
    return;
  }
  executeEditorCommand(v, cmdFactory(...args));
  finishCommand(v);
}

function stepIndent(direction: "increase" | "decrease") {
  const v = props.view;
  if (!v) return;
  applyIndentStep(v, direction);
  finishCommand(v);
}

function finishCommand(v: EditorView) {
  // The dispatched transaction triggers the host's onSelectionUpdate, which
  // bumps stateTick — `ctx` re-derives marks for the toolbar automatically.
  // Only refocus if PM lost focus — unconditional focus() can dispatch
  // a selection-syncing transaction that clears stored marks.
  if (!v.hasFocus()) v.focus();
  openDropdown.value = null;
}

function setFont(fontName: string) {
  execCommand("setFontFamily", fontName);
}

// Font-size box + steppers + preset dropdown (see useToolbarFontSize for the
// editing/commit flow and the `sizeTyped` guard).
const {
  onSizeFocus,
  onSizeBlur,
  onSizeMenuFocusOut,
  onSizeInput,
  commitFontSize,
  pickFontSize,
  increaseFontSize,
  decreaseFontSize,
} = useToolbarFontSize({
  currentFontSize,
  sizeMenu: sizeMenuRef,
  openDropdown,
  recomputeDropdownPos,
  execCommand,
});

function onTextColor(color: ColorValue | string) {
  if (typeof color === "object" && color.auto) {
    execCommand("clearTextColor");
    return;
  }
  // ColorPicker emits a ColorValue ({ rgb } or themed { themeColor, rgb, themeTint/Shade }).
  execCommand(
    "setTextColor",
    typeof color === "string" ? { rgb: color } : color,
  );
}

function handleClearFormatting() {
  const v = props.view;
  if (!v) return;
  executeEditorCommand(v, clearFormatting);
  if (!v.hasFocus()) v.focus();
}

function onHighlight(color: ColorValue | string) {
  // Highlight mode always emits a string ('none' or a hex).
  const value = typeof color === "string" ? color : (color.rgb ?? "none");
  execCommand("setHighlight", value);
}

function handleApplyStyle(styleId: string) {
  emit("apply-style", styleId);
  openDropdown.value = null;
}

function setLineSpacing(value: number) {
  execCommand("setLineSpacing", value);
}

function lineSpacingLabel(preset: LineSpacingPreset): string {
  return preset.labelKey ? t(preset.labelKey) : preset.label;
}

// `undefined` when the paragraph's spacing matches no preset.
const currentLineSpacingLabel = computed(() => {
  const current = lineSpacingOptions.find((preset) =>
    isCurrentLineSpacing(preset.value),
  );
  return current === undefined ? undefined : lineSpacingLabel(current);
});

function isCurrentLineSpacing(twips: number): boolean {
  const current = ctx.value.paragraphFormatting.lineSpacing;
  if (!current) return twips === 240; // default is single
  return Math.abs(current - twips) < 10;
}
</script>

<style scoped>
/* Pill-shaped toolbar — mirrors React's Toolbar exactly:
   bg #f1f5f9 (slate-100), rounded-full, 36px min-height, px-2 py-1,
   mx-2 mb-1, overflow-x auto. */
.basic-toolbar {
  display: flex;
  align-items: center;
  gap: 1px;
  padding: 4px 8px;
  margin: 0 8px 4px;
  /* Match React's formatting-row pill exactly (Toolbar.tsx: bg-muted) */
  background: hsl(var(--muted));
  border-radius: 9999px;
  flex-wrap: nowrap;
  min-height: 36px;
  overflow-x: auto;
  scrollbar-width: thin;
}
.basic-toolbar::-webkit-scrollbar {
  height: 4px;
}
.basic-toolbar::-webkit-scrollbar-thumb {
  background: var(--doc-shadow);
  border-radius: 2px;
}
/* Buttons mirror React's ghost icon-sm Button: 28×28, rounded-md (6px),
   14px, muted-foreground default / foreground + muted on hover. */
.basic-toolbar button,
.basic-toolbar input {
  font-family: inherit;
}
.basic-toolbar button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 28px;
  height: 28px;
  border: none;
  border-radius: 6px;
  background: transparent;
  cursor: pointer;
  font-size: 14px;
  /* Normal weight + shadcn tokens to match React's toolbar buttons in light
     and dark (text-muted-foreground / hover:text-foreground / hover:bg-muted). */
  font-weight: 400;
  color: hsl(var(--muted-foreground));
  padding: 0;
  white-space: nowrap;
  flex-shrink: 0;
  transition:
    background-color 0.15s ease,
    color 0.15s ease;
}
.basic-toolbar button:hover:not(:disabled):not([aria-disabled="true"]) {
  background: hsl(var(--muted));
  color: hsl(var(--foreground));
}
.basic-toolbar button:active:not(:disabled):not([aria-disabled="true"]) {
  background: hsl(var(--muted));
}
.basic-toolbar button:focus-visible {
  outline: 2px solid var(--doc-primary);
  outline-offset: 2px;
}
.basic-toolbar button:disabled,
.basic-toolbar button[aria-disabled="true"] {
  opacity: 0.3;
  cursor: not-allowed;
}
.basic-toolbar button.active,
.basic-toolbar button.active:hover {
  background: hsl(var(--foreground));
  color: var(--doc-on-primary);
}
.basic-toolbar__comment-count {
  min-width: 1rem;
  border-radius: 999px;
  padding-inline: 0.25rem;
  background: var(--doc-primary);
  color: var(--primary-foreground, var(--doc-page));
  font-size: 10px;
  font-weight: 600;
  line-height: 1rem;
  text-align: center;
}
/* Dark: --foreground flips light → white slab; use Word's accent toggle. */
.ep-root.dark .basic-toolbar button.active,
.ep-root.dark .basic-toolbar button.active:hover {
  background: var(--doc-primary-light);
  color: var(--doc-primary);
}
/* Match React's icon size (18px in 28px button). */
.basic-toolbar button :deep(svg) {
  width: 18px;
  height: 18px;
}
/* Alignment popover — horizontal icon strip mirroring React's
   AlignmentButtons (icon-only 32px buttons, blue active toggle). */
.align-strip {
  display: flex;
  gap: 2px;
  padding: 6px;
}
.basic-toolbar .align-strip__btn {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 32px;
  height: 32px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: var(--doc-text);
  cursor: pointer;
}
.basic-toolbar .align-strip__btn:hover:not(.active) {
  background: var(--doc-bg-hover);
}
.basic-toolbar .align-strip__btn.active {
  background: var(--doc-primary-light);
  color: var(--doc-primary);
}
/* Group divider — React's ToolbarGroup border-r border-slate-200/50. */
.divider {
  width: 1px;
  height: 20px;
  margin: 0 6px;
  background: hsl(var(--border) / 0.5);
  flex-shrink: 0;
}
/* Editing-mode chip — full-strength --doc-text + --doc-bg-hover, like React. */
.basic-toolbar :deep(.editing-mode__trigger) {
  height: 28px;
  background: transparent;
  color: var(--doc-text);
}
.basic-toolbar :deep(.editing-mode__trigger:hover),
.basic-toolbar :deep(.editing-mode__trigger--open) {
  background: var(--doc-bg-hover);
  color: var(--doc-text);
}

/* Dropdown system */
.toolbar-dropdown {
  position: relative;
  display: flex;
  align-items: center;
}
/* Scoped under .basic-toolbar to beat the base button rule; mirrors React's
   SelectTrigger (text-sm, normal weight, foreground). Hover = base button. */
.basic-toolbar .toolbar-dropdown__trigger {
  display: flex;
  align-items: center;
  gap: 2px;
  height: 28px;
  padding: 0 6px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  cursor: pointer;
  font-size: 14px;
  font-weight: 400;
  color: hsl(var(--foreground));
  white-space: nowrap;
}
.chevron {
  font-size: 10px;
  color: hsl(var(--muted-foreground));
}
.toolbar-dropdown__menu {
  position: fixed;
  z-index: 10000;
  background: var(--doc-surface);
  /* Match React's Radix Select content (border-border slate, rounded-lg, shadow-lg) */
  border: 1px solid hsl(var(--border));
  border-radius: 8px;
  box-shadow: var(--doc-shadow-lg);
  max-height: 320px;
  overflow-y: auto;
  min-width: 120px;
  padding: 4px 0;
}
/* Scoped under .basic-toolbar to beat the base button rule (menu renders in
   the toolbar subtree). Resets its fixed 28px height so items grow to the
   preview font (Title 26px); React SelectItem foreground + py-1.5 (style menu
   bumps to py-2.5 below); hover (bg-muted) = base button:hover. */
.basic-toolbar .toolbar-dropdown__item {
  display: block;
  width: 100%;
  height: auto;
  min-width: 0;
  line-height: 1.3;
  padding: 6px 12px;
  border: none;
  background: transparent;
  cursor: pointer;
  text-align: left;
  font-size: 13px;
  color: hsl(var(--foreground));
  white-space: nowrap;
}
.basic-toolbar .toolbar-dropdown__item:hover {
  background: hsl(var(--muted));
}
.basic-toolbar .toolbar-dropdown__item.active {
  /* React marks the selected item with a grey bg-muted highlight, not indigo. */
  background: hsl(var(--muted));
  color: hsl(var(--foreground));
  font-weight: 500;
}
.toolbar-dropdown__group-label {
  /* Match React's SelectLabel: text-xs font-medium, Title Case (no uppercase). */
  padding: 6px 8px;
  font-size: 12px;
  font-weight: 500;
  color: hsl(var(--muted-foreground));
}

/* Style picker */
.style-trigger {
  min-width: 90px;
}
.style-menu {
  /* Vue's menu is position:fixed with only top/left set, so width:auto
     balloons (shrink-to-fit doesn't apply) — pin React's ~145px width; long
     names truncate via the item overflow + span ellipsis. max-height mirrors
     React's max-h-[400px] (the base 320px cap clipped the last styles). */
  width: 160px;
  max-height: 400px;
}
.basic-toolbar .style-menu .toolbar-dropdown__item {
  overflow: hidden;
  /* React's StylePicker item uses py-2.5 px-3 = 10px 12px. */
  padding: 10px 12px;
}
.style-menu .toolbar-dropdown__item span {
  display: block;
  overflow: hidden;
  text-overflow: ellipsis;
}

/* Font picker */
.font-trigger {
  min-width: 100px;
}
.font-menu {
  min-width: 180px;
}

/* Font size */
.font-size-group {
  display: flex;
  align-items: center;
  gap: 0;
}
/* Ghost +/- stepper buttons (borderless, like React's icon buttons) */
.size-btn {
  width: 28px !important;
  height: 28px !important;
  min-width: 28px !important;
  font-size: 15px !important;
  line-height: 1;
  border: none !important;
  border-radius: 4px !important;
  padding: 0 !important;
  background: transparent;
  color: hsl(var(--muted-foreground));
  cursor: pointer;
}
.size-btn:hover:not(:disabled) {
  background: hsl(var(--muted) / 0.8);
  color: hsl(var(--foreground));
}
.size-btn:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}
/* Editable, clearly-bordered value box (mirrors React's font-size input) */
.size-trigger {
  width: 40px;
  height: 28px;
  margin: 0 2px;
  text-align: center;
  font-size: 14px;
  font-weight: 400;
  color: hsl(var(--foreground));
  border: 1px solid hsl(var(--border));
  border-radius: 4px;
  background: var(--doc-surface);
  padding: 0;
  outline: none;
}
.size-trigger:focus {
  border-color: var(--doc-primary);
  box-shadow: 0 0 0 1px var(--doc-primary);
}
.size-menu {
  min-width: 60px;
}
.size-menu .toolbar-dropdown__item {
  text-align: center;
}

/* Zoom control */
.zoom-group {
  display: flex;
  align-items: center;
  gap: 0;
}
.zoom-trigger {
  text-align: center;
  justify-content: center;
  font-size: 13px;
  font-weight: 400;
  border: 1px solid transparent;
}
.zoom-menu {
  min-width: 80px;
}
.zoom-menu .toolbar-dropdown__item {
  text-align: center;
}
</style>
