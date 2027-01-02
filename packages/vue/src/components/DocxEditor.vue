<!--
  DocxEditor.vue — top-level orchestration shell for the fork's Vue adapter.

  Composes the load-bearing pipeline (`useDocxEditor`: DOCX/Document → PM state →
  layout → paint) with the editor chrome and exposes the imperative ref described
  by `DocxEditorRef` via `useDocxEditorRefApi`.

  Responsibilities (mirrors React's `DocxEditor`):
   1. Owns the body and header/footer ProseMirror hosts plus `pagesRef` (the painted-pages
      `HTMLDivElement`).
   2. Drives loading from prop watchers on `documentBuffer` / `document` (via
      `useDocumentLifecycle`), calling `loadBuffer` / `loadDocument`.
   3. Subscribes to the reactive `isReady` / `parseError` / `layout` surface for
      chrome and to `editor.on("selectionChange" | "docChange" | "layoutComplete")`
      to bump `stateTick` so the toolbar/overlays recompute.
   4. Passes `readOnly` / `mode` / `author` and the callback props
      through to the pipeline.

  Wired composables: pointer interactions (`usePagesPointer`: multi-click,
  drag-select, table quick-insert, hyperlink popup, page indicator), image
  actions + selection overlay (`useImageActions`), right-click menus
  (`useContextMenus`), hyperlink management (`useHyperlinkManagement`), the
  comment/tracked-change sidebar (`useTrackedChanges` + `useCommentSidebarItems`
  inside `UnifiedSidebar`), and the table context toolbar (`TableToolbar`).
-->
<template>
  <div
    ref="rootRef"
    :class="[
      'docx-editor-vue folio-root ep-root paged-editor',
      className,
      displayModeClass,
      {
        dark: isDark,
        'paged-editor--readonly': readOnly,
        'folio-toolbar-overlay-host': isToolbarOverlay,
      },
    ]"
    :style="style"
    :data-folio-locale-pending="!localeReady || undefined"
    :aria-busy="localeStatus.type === 'loading' || undefined"
  >
    <LocaleLoading
      v-if="!localeReady"
      class="docx-editor-vue__locale-loading"
    />
    <div
      v-if="isToolbarOverlay"
      aria-hidden="true"
      :class="[
        'folio-toolbar-overlay-veil',
        {
          'folio-toolbar-overlay-veil--ruler': rulerVisible && !readOnly,
        },
      ]"
      :style="{ '--folio-toolbar-ruler': `${HORIZONTAL_RULER_HEIGHT_PX}px` }"
    />
    <div
      ref="toolbarShellRef"
      :class="[
        'docx-editor-vue__toolbar-shell',
        { 'folio-toolbar-overlay': isToolbarOverlay },
      ]"
    >
      <DocxEditorMenuBar
        :show-table-insert="props.showTableInsert !== false"
        @rename="(name: string) => emit('rename', name)"
        @menu-action="handleMenuAction"
        @insert-table="handleMenuTableInsert"
      >
        <template #title-bar-left><slot name="title-bar-left" /></template>
        <template #title-bar-right><slot name="title-bar-right" /></template>
      </DocxEditorMenuBar>

      <Toolbar
        v-if="showToolbar"
        :view="activeEditorView"
        :get-commands="getCommands"
        :state-tick="stateTick"
        :can-undo="activeHistoryAvailability.canUndo"
        :can-redo="activeHistoryAvailability.canRedo"
        :on-undo="undoActiveStory"
        :on-redo="redoActiveStory"
        :zoom-percent="zoomPercent"
        :is-min-zoom="isMinZoom"
        :is-max-zoom="isMaxZoom"
        :zoom-presets="ZOOM_PRESETS"
        :show-zoom-control="showZoomControl"
        :editor-mode="editorMode"
        :show-review-controls="showReviewControls"
        :track-changes-on="trackChangesOn"
        :display-mode="displayMode"
        :read-only="toolbarReadOnly"
        :comments-sidebar-open="commentsSurface !== null"
        :outline-drawer="
          panelLayout.outline === 'drawer' || panelLayout.outline === 'expanded'
        "
        :outline-drawer-open="panelOverlay === 'outline'"
        :comment-count="openCommentThreadCount"
        :image-context="imageToolbarContext"
        :theme="theme ?? null"
        v-bind="toolbarDynamicProps"
        @find-replace="openFindReplace"
        @insert-link="showHyperlink = true"
        @insert-symbol="showInsertSymbol = true"
        @insert-page-break="handleInsertPageBreakAction"
        @page-setup="showPageSetup = true"
        @toggle-outline="toggleOutlineOverlay"
        @apply-style="handleApplyStyle"
        @zoom-in="zoomIn"
        @zoom-out="zoomOut"
        @zoom-set="setZoom"
        :ruler-visible="rulerVisible"
        @toggle-ruler="toggleRuler"
        @toggle-sidebar="toggleComments"
        @mode-change="setEditorMode"
        @toggle-track-changes="toggleTrackChanges"
        @update:display-mode="setDisplayMode"
        @image-properties="showImageProperties = true"
        @image-wrap-type="handleToolbarImageWrap"
        @image-transform="handleImageTransform"
      >
        <template #table-context>
          <TableToolbar
            :view="activeEditorView"
            :get-commands="getCommands"
            :state-tick="stateTick"
            :theme="theme ?? null"
            :read-only="toolbarReadOnly"
            @open-table-properties="showTableProperties = true"
          />
        </template>
        <template v-if="$slots['toolbar-extra'] || toolbarExtra" #toolbar-extra>
          <slot name="toolbar-extra">
            <VNodeRenderer v-if="toolbarExtra" :node="toolbarExtra" />
          </slot>
        </template>
      </Toolbar>
    </div>

    <DocxEditorDialogs
      :search="documentSearch"
      v-model:show-find-replace="showFindReplace"
      :find-focus-request="findFocusRequest"
      v-model:show-hyperlink="showHyperlink"
      v-model:show-insert-symbol="showInsertSymbol"
      v-model:show-image-properties="showImageProperties"
      v-model:show-page-setup="showPageSetup"
      v-model:show-table-properties="showTableProperties"
      v-model:show-watermark="showWatermark"
      v-model:show-numbering-value="showNumberingValue"
      :view="activeEditorView"
      :bookmarks="bookmarks"
      :current-watermark="currentWatermark"
      :selected-image-pm-pos="selectedImage?.pmPos ?? null"
      :section-properties="currentSectionProps"
      :table-properties="currentTableProperties"
      :on-insert-symbol="handleInsertSymbol"
      @hyperlink-submit="handleHyperlinkSubmit"
      @hyperlink-remove="handleHyperlinkRemove"
      @page-setup-apply="handlePageSetupApply"
      @table-properties-apply="handleTablePropertiesApply"
      @watermark-apply="handleWatermarkApply"
      @numbering-value-apply="handleNumberingValueApply"
    />

    <div v-if="parseError" class="docx-editor-vue__error">{{ parseError }}</div>
    <div
      v-else-if="localeReady && showLoadingIndicator"
      class="docx-editor-vue__loading"
    >
      <slot name="loading-indicator">
        <VNodeRenderer v-if="loadingIndicator" :node="loadingIndicator" />
        <template v-else>{{ t("loadingDocument") }}</template>
      </slot>
    </div>
    <div
      v-else-if="!isReady && !hasDocumentInput"
      class="docx-editor-vue__placeholder"
    >
      <slot name="placeholder">
        <VNodeRenderer v-if="placeholder" :node="placeholder" />
        <template v-else>No document loaded</template>
      </slot>
    </div>

    <div v-if="editorNotice" class="docx-editor-vue__notice" role="status">
      {{ editorNotice }}
    </div>

    <!--
      The hidden editors stay accessible (no aria-hidden). The body editor is
      laid out at the text column's width inside a tiny contained wrapper, so
      its text wraps as on the page and its layout stays inside the wrapper.
    -->
    <div
      :class="[
        'docx-editor-vue__hidden-pm-wrapper',
        HIDDEN_EDITOR_WRAPPER_CLASS,
      ]"
    >
      <div
        ref="hiddenPmRef"
        class="docx-editor-vue__hidden-pm-host paged-editor__hidden-pm"
        :style="
          hiddenEditorWidth > 0
            ? { width: `${hiddenEditorWidth}px` }
            : undefined
        "
      />
    </div>
    <div
      ref="hiddenHfPmRef"
      class="docx-editor-vue__hidden-hf-pm paged-editor__hidden-hf-pm"
    />

    <div
      ref="panelsRowRef"
      class="docx-editor-vue__panels-row"
      :data-folio-panel-tier="panelLayout.tier"
      :data-folio-outline="panelLayout.outline"
      :data-folio-comments="panelLayout.comments"
    >
      <DocumentOutline
        v-if="
          panelLayout.outline === 'column' ||
          panelLayout.outline === 'rail' ||
          panelLayout.outline === 'expanded'
        "
        :headings="visibleOutlineHeadings"
        available
        :outline-depth="outlineDepth"
        @outline-depth-change="handleOutlineDepthChange"
        :get-scroll-container="() => editorScrollRef"
        :doc-size="editorView?.state.doc.content.size ?? 0"
        :active-id="activeHeadingId"
        :surface="panelLayout.outline"
        :width="panelLayout.outlineTrackWidth"
        :expanded="panelOverlay === 'outline'"
        @expand="toggleOutlineOverlay"
        @close="panelOverlay = 'none'"
        @navigate="handleOutlineNavigate"
      />
      <div
        ref="editorScrollRef"
        :class="[
          'docx-editor-vue__editor-scroll',
          { 'docx-editor-vue__editor-scroll--under-toolbar': isToolbarOverlay },
        ]"
        data-folio-scroll=""
        @scroll.passive="handleEditorScroll"
      >
        <div class="docx-editor-vue__editor-area" :style="editorAreaStyle">
          <!-- Horizontal ruler — sticky-top, centered over the page so it scrolls
             horizontally with the document. Mirrors React's DocxEditor ruler
             placement; gated on `rulerVisible && !readOnly`. -->
          <div
            v-if="rulerVisible && !readOnly"
            :class="[
              'docx-editor-vue__ruler-h',
              { 'folio-toolbar-overlay-ruler': isToolbarOverlay },
            ]"
            data-testid="folio-horizontal-ruler"
            :style="rulerStyle"
          >
            <HorizontalRuler
              :section-props="currentSectionProps"
              :zoom="zoom"
              :unit="rulerUnit ?? 'inch'"
              :editable="!readOnly"
              :indent-left="paragraphIndent.indentLeft"
              :indent-right="paragraphIndent.indentRight"
              :first-line-indent="paragraphIndent.firstLineIndent"
              :hanging-indent="paragraphIndent.hangingIndent"
              :show-first-line-indent="true"
              :tab-stops="paragraphIndent.tabs"
              @left-margin-change="handleLeftMarginChange"
              @right-margin-change="handleRightMarginChange"
              @indent-left-change="handleIndentLeftChange"
              @indent-right-change="handleIndentRightChange"
              @first-line-indent-change="handleFirstLineIndentChange"
              @tab-stop-remove="handleTabStopRemove"
            />
          </div>

          <!-- Vertical ruler — far-left gutter, does not track page centering
             (word-processor gutter convention). Mirrors React's placement. -->
          <div
            v-if="rulerVisible && !readOnly"
            class="docx-editor-vue__ruler-v"
          >
            <VerticalRuler
              :section-props="currentSectionProps"
              :zoom="zoom"
              :unit="rulerUnit ?? 'inch'"
              :editable="!readOnly"
              @top-margin-change="handleTopMarginChange"
              @bottom-margin-change="handleBottomMarginChange"
            />
          </div>

          <div
            ref="pagesViewportRef"
            class="docx-editor-vue__pages-viewport"
            :style="pagesViewportStyle"
            @keydown="handleReadOnlyPagesKeyDown"
            @wheel="handleWheelZoomGated"
            @mousedown="handlePagesMouseDown"
            @mousemove="handlePagesMouseMove"
            @click="handlePagesClick"
            @dblclick="handlePagesDoubleClick"
            @contextmenu.prevent="handleContextMenu"
          >
            <div
              class="docx-editor-vue__editor-content-wrapper"
              :style="{
                position: 'relative',
                display: 'flex',
                flexDirection: 'column',
                minHeight: '100%',
                ...pagesScaleStyle,
              }"
            >
              <div
                ref="pagesRef"
                :class="[
                  'docx-editor-vue__pages paged-editor__pages',
                  hfEdit
                    ? `paged-editor--hf-editing paged-editor--editing-${hfEdit.position}`
                    : '',
                ]"
              />

              <HeaderFooterSelectionOverlay
                :editor-view="getActiveHeaderFooterView()"
                :hidden-container="hiddenHfPmRef"
                :pages-container="pagesRef"
                :selection="
                  readOnly &&
                  activeHeaderFooterSelection?.from ===
                    activeHeaderFooterSelection?.to
                    ? null
                    : activeHeaderFooterSelection
                "
                :markup-view="displayMode"
                :zoom="zoom"
              />

              <!-- Decoration origin: the coordinate anchor core's range projection
                 looks up (`[data-testid="selection-overlay"]`) and the container
                 the projected page-space rects are painted into. Sibling of the
                 pages so the projection resolves it via `pagesContainer.parentElement`. -->
              <div
                data-testid="selection-overlay"
                class="docx-editor-vue__decoration-origin"
                aria-hidden="true"
              >
                <AnonymizationRectsOverlay
                  :get-highlights="readAnonymizationHighlights"
                  :get-pages-container="() => pagesRef"
                  :editor-state="editorState"
                  :terms="props.anonymizationTerms"
                  :on-matches-change="props.onAnonymizationMatchesChange"
                  :zoom="zoom"
                  :layout="layout"
                  :blocks="blocks"
                  :measures="measures"
                  :on-term-click="props.onAnonymizationTermClick"
                  :selected-canonical="props.selectedAnonymizationCanonical"
                  :selection-seq="props.anonymizationSelectionSeq"
                />
                <!-- Passage highlight — a persistent translucent wash over the
                   passage a consumer opened the document at (citation chip,
                   find-in-document, agent tool). Renders nothing until a range
                   is pushed in via the ref API. -->
                <PassageHighlightOverlay
                  :range="passageHighlightRange"
                  :get-pages-container="() => pagesRef"
                  :get-doc="() => editorView?.state.doc ?? null"
                  :zoom="zoom"
                  :layout="layout"
                  :blocks="blocks"
                  :measures="measures"
                />
                <TemplateDirectivesOverlay
                  v-if="props.showTemplateDirectives"
                  :get-view="() => editorView"
                  :get-pages-container="() => pagesRef"
                  :editor-state="editorState"
                  :zoom="zoom"
                  :layout="layout"
                  :blocks="blocks"
                  :measures="measures"
                />
                <AutocompleteSuggestionOverlay
                  :get-pages-container="() => pagesRef"
                  :editor-state="editorState"
                  :zoom="zoom"
                  :sync-coordinator="syncCoordinator"
                  :suggestion="autocompleteSuggestion"
                  :editor-position-at="internalEditor.editorPositionAt"
                />
                <DecorationLayer
                  :get-view="() => editorView"
                  :get-pages-container="() => pagesRef"
                  :zoom="zoom"
                  :transaction-version="stateTick"
                  :sync-coordinator="syncCoordinator"
                />
              </div>
            </div>

            <InlineHeaderFooterEditor
              v-if="hfEdit"
              :edit="hfEdit"
              :get-view="getActiveHeaderFooterView"
              :insert-page-field="insertHeaderFooterPageField"
              @close="handleHfSave"
              @remove="handleHfRemove"
            />

            <aside
              v-show="activeNoteStory"
              class="docx-editor-vue__note-editor"
              :aria-label="activeNoteStoryLabel"
              @keydown.esc.stop.prevent="closeNoteStory"
            >
              <header class="docx-editor-vue__note-editor-header">
                <span>{{ activeNoteStoryLabel }}</span>
                <button
                  type="button"
                  :aria-label="t('common.closeDialog')"
                  @click="closeNoteStory"
                >
                  ×
                </button>
              </header>
              <div ref="notePmRef" class="docx-editor-vue__note-editor-host" />
            </aside>

            <ImageSelectionOverlay
              v-if="imageOverlayRequested"
              :image-info="selectedImage"
              :zoom="zoom"
              :view="activeEditorView"
              @deselect="selectedImage = null"
              @interact-start="imageInteracting = true"
              @interact-end="imageInteracting = false"
              @context-menu="handleSelectedImageContextMenu"
            />

            <HyperlinkPopup
              :data="hyperlinkPopupData"
              :read-only="readOnly"
              @navigate="handleHyperlinkPopupNavigate"
              @copy="handleHyperlinkPopupCopy"
              @edit="handleHyperlinkPopupEdit"
              @remove="handleHyperlinkPopupRemove"
              @close="hyperlinkPopupData = null"
            />

            <button
              v-if="tableInsertButton"
              type="button"
              class="docx-editor-vue__table-insert-btn"
              :style="{
                left: tableInsertButton.x + 'px',
                top: tableInsertButton.y + 'px',
              }"
              :aria-label="
                tableInsertButton.type === 'row'
                  ? 'Insert row'
                  : 'Insert column'
              "
              @mousedown.prevent.stop
              @click="handleTableInsertClick"
            >
              +
            </button>

            <CommentMarginMarkers
              :comments="comments"
              :pages-container="pagesRef"
              :zoom="zoom"
              :page-width-px="pageWidthPx"
              :sidebar-open="showSidebar"
              :resolved-comment-ids="resolvedCommentIds"
              @marker-click="() => {}"
            />

            <UnifiedSidebar
              :is-open="commentsSurface !== null"
              :surface="commentsSurface ?? 'column'"
              :comments="comments"
              :tracked-changes="trackedChanges"
              :show-resolved="true"
              :is-adding-comment="commentLifecycle.isAddingComment.value"
              :add-comment-y-position="
                commentLifecycle.addCommentYPosition.value
              "
              :pages-container="pagesRef"
              :page-width-px="pageWidthPx"
              :column-start="panelLayout.commentsColumnStart"
              :zoom="zoom"
              :active-item-id="activeSidebarItem"
              @close="dismissComments"
              @dismiss="dismissComments"
              @update:active-item-id="
                (id: string | null) => (activeSidebarItem = id)
              "
              @add-comment="handleCommentAdd"
              @cancel-add-comment="commentLifecycle.handleCancelAddComment"
              @comment-reply="handleCommentReply"
              @comment-resolve="handleCommentResolve"
              @comment-unresolve="handleCommentUnresolve"
              @comment-delete="handleCommentDelete"
              @accept-change="commentManagement.handleAcceptChange"
              @reject-change="commentManagement.handleRejectChange"
              @accept-change-by-id="commentManagement.handleAcceptChangeById"
              @reject-change-by-id="commentManagement.handleRejectChangeById"
              @tracked-change-reply="handleTrackedChangeReply"
            />

            <button
              v-if="
                commentLifecycle.floatingCommentButton.value &&
                !readOnly &&
                !hfEdit &&
                !activeNoteStory
              "
              type="button"
              class="docx-editor-vue__add-comment-btn"
              :style="{
                top: commentLifecycle.floatingCommentButton.value.top + 'px',
                left: commentLifecycle.floatingCommentButton.value.left + 'px',
              }"
              aria-label="Add comment"
              title="Add comment"
              @mousedown.prevent.stop
              @click.stop="handleStartAddComment"
            >
              <MaterialSymbol name="add_comment" :size="18" />
            </button>
          </div>

          <PageIndicator
            v-if="scrollPageInfo.totalPages > 1"
            :current-page="scrollPageInfo.currentPage"
            :total-pages="scrollPageInfo.totalPages"
            :visible="scrollPageInfo.visible"
          />
        </div>
      </div>
      <div
        v-if="commentsSurface === 'drawer'"
        class="docx-editor-vue__panel-scrim"
        data-testid="folio-panel-scrim"
        aria-hidden="true"
        @mousedown.prevent="dismissComments"
      />
    </div>

    <DocxEditorOverlays
      :read-only="readOnly"
      :context-menu="contextMenu"
      :image-context-menu="imageContextMenu"
      :image-context-menu-text-actions="imageContextMenuTextActions"
      :custom-text-menu-items="customTextMenuItems"
      :can-open-image-properties="selectedImage !== null"
      @context-menu-action="handleContextMenuAction"
      @close-context-menu="contextMenu.isOpen = false"
      @image-wrap-select="handleImageWrapSelect"
      @close-image-context-menu="imageContextMenu = null"
      @open-image-properties="showImageProperties = true"
    />
    <ContentControlWidgetsOverlay
      :event-root="readOnly ? null : pagesRef"
      :view="editorView"
      @refused="showEditorNotice"
    />
  </div>
</template>

<script setup lang="ts">
import { panic } from "better-result";
import {
  computed,
  defineAsyncComponent,
  type FunctionalComponent,
  h,
  onBeforeUnmount,
  onMounted,
  ref,
  shallowRef,
  type VNodeChild,
  watch,
} from "vue";

import { resolveActiveEditorStory } from "@stll/folio-core/controller/activeEditorStory";
import { CanonicalSessionRefusalError } from "@stll/folio-core/controller/canonicalSessionRefusalError";
import { watermarkOperations } from "@stll/folio-core/controller/canonicalWatermark";
import { readInternalFolioEditor } from "@stll/folio-core/controller/folioEditor";
import { forwardMountKeyDown } from "@stll/folio-core/controller/forwardMountKeyDown";
import { currentCommentRange } from "@stll/folio-core/controller/hostActions";
import { observePanelWidth } from "@stll/folio-core/controller/observePanelWidth";
import { observeToolbarOverlay } from "@stll/folio-core/controller/observeToolbarOverlay";
import { isReadOnlySelectionKey } from "@stll/folio-core/controller/readOnlySelection";
import { commentThreads } from "@stll/folio-core/docx/commentThreads";
import { inspectDocxCompatibility } from "@stll/folio-core/docx/compatibility";
import { findBodyPmAnchors } from "@stll/folio-core/layout-bridge/dom/findBodyPmSpans";
import { HIDDEN_EDITOR_WRAPPER_CLASS } from "@stll/folio-core/layout-bridge/dom/imeCaretAnchor";
import {
  clearAllCaches,
  resetCanvasContext,
} from "@stll/folio-core/layout-bridge/engine/measuring";
import { requestDocumentPrint } from "@stll/folio-core/layout-painter/requestDocumentPrint";
import {
  getEditorReadOnlyReason,
  isTrackChangesMode,
  toggledTrackChangesMode,
} from "@stll/folio-core/managers/EditorModeManager";
import type { DisplayMode } from "@stll/folio-core/managers/EditorModeManager";
import {
  DEFAULT_KEYBOARD_SHORTCUT_SCOPE,
  historyShortcutOwner,
} from "@stll/folio-core/managers/editorShortcuts";
import { reviewDisplayModeToDisplayMode } from "@stll/folio-core/managers/reviewDisplayMode";
import {
  getEditorViewport,
  scrollEditorTo,
} from "@stll/folio-core/paged-layout/editorScrollRoot";
import { twipsToPixels } from "@stll/folio-core/paged-layout/sectionGeometry";
import {
  computePanelLayout,
  outlinePanelRequest,
  overlayAfterLayout,
  PANEL_METRICS,
  type PanelOverlay,
  requestedOutline,
} from "@stll/folio-core/panel-layout";
import {
  extractSelectionState,
  insertImageFromFile,
  insertPageBreakInView,
  insertTableInView,
  insertTableOfContentsInView,
} from "@stll/folio-core/prosemirror";
import { expectTableAttrs } from "@stll/folio-core/prosemirror/attrs";
import { CLIPBOARD_READ_ERROR_EVENT } from "@stll/folio-core/prosemirror/commands/pastePlainText";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import { getTableContext } from "@stll/folio-core/prosemirror/extensions/nodes/TableExtension";
import { extractSelectionContext } from "@stll/folio-core/prosemirror/plugins/selectionTracker";
import type { FolioAutocompleteState } from "@stll/folio-core/types/autocomplete";
import { canonicalRefusalNotice } from "@stll/folio-core/types/canonicalCapabilities";
import type { Comment } from "@stll/folio-core/types/content";
import type {
  Document,
  SectionProperties,
  Style,
} from "@stll/folio-core/types/document";
import {
  type DeepReadonly,
  readModel,
} from "@stll/folio-core/types/documentModel";
import type { FindResult } from "@stll/folio-core/utils/findReplace";
import { onFontsLoaded } from "@stll/folio-core/utils/fontLoader";
import type { HeadingInfo } from "@stll/folio-core/utils/headingCollector";
import {
  DEFAULT_OUTLINE_DEPTH,
  filterHeadingsByDepth,
} from "@stll/folio-core/utils/outlineDepth";
import type { OutlineDepth } from "@stll/folio-core/utils/outlineDepth";
import { readPaintedStart } from "@stll/folio-core/utils/paintedPositions";
import { HORIZONTAL_RULER_HEIGHT_PX } from "@stll/folio-core/utils/rulerControl";
import type { TablePropertiesCommand } from "@stll/folio-core/utils/tableOperations";
import type { Watermark } from "@stll/folio-core/watermark";

import { documentChrome } from "../composables/documentChrome";
import { useTrackedChangesFromState } from "../composables/trackedChangesInternal";
import { useColorMode } from "../composables/useColorMode";
import { useCommentLifecycle } from "../composables/useCommentLifecycle";
import { useCommentManagement } from "../composables/useCommentManagement";
import { useContextMenus } from "../composables/useContextMenus";
import { useDocumentLifecycle } from "../composables/useDocumentLifecycle";
import { useDocxEditor } from "../composables/useDocxEditor";
import { useDocxEditorRefApi } from "../composables/useDocxEditorRefApi";
import { useFindReplace } from "../composables/useFindReplace";
import { useFontLifecycle } from "../composables/useFontLifecycle";
import { useFormattingActions } from "../composables/useFormattingActions";
import { useHostListens, useHostReport } from "../composables/useHostReport";
import { useHyperlinkManagement } from "../composables/useHyperlinkManagement";
import { useImageActions } from "../composables/useImageActions";
import { useKeyboardShortcuts } from "../composables/useKeyboardShortcuts";
import { useOutlineSidebar } from "../composables/useOutlineSidebar";
import { usePageSetupControls } from "../composables/usePageSetupControls";
import { usePagesPointer } from "../composables/usePagesPointer";
import { provideDocxPortalClass } from "../composables/usePortalClass";
import { useRemoteSelectionSync } from "../composables/useRemoteSelectionSync";
import { useSelectionSync } from "../composables/useSelectionSync";
import { useTransientNotice } from "../composables/useTransientNotice";
import { useViewportPages } from "../composables/useViewportPages";
import { useZoom } from "../composables/useZoom";
import { useEditorTranslation } from "../i18n";
import { LocaleLoading } from "../i18n/LocaleLoading";
import { provideFolioUI } from "../ui/folio-ui";
import { revisionIdsOf } from "../utils/comments";
import type { FontOption } from "../utils/fontOptions";
import AnonymizationRectsOverlay from "./AnonymizationRectsOverlay.vue";
import AutocompleteSuggestionOverlay from "./AutocompleteSuggestionOverlay.vue";
import CommentMarginMarkers from "./CommentMarginMarkers.vue";
import DecorationLayer from "./DecorationLayer.vue";
import DocxEditorMenuBar from "./DocxEditor/DocxEditorMenuBar.vue";
import DocxEditorOverlays from "./DocxEditor/DocxEditorOverlays.vue";
import type { DocxEditorProps, EditorMode } from "./DocxEditor/types";
import HeaderFooterSelectionOverlay from "./HeaderFooterSelectionOverlay.vue";
import InlineHeaderFooterEditor from "./InlineHeaderFooterEditor.vue";
import PageIndicator from "./PageIndicator.vue";
import PassageHighlightOverlay from "./PassageHighlightOverlay.vue";
import type { TrackedChangeEntry } from "./sidebar/sidebarUtils";
import HyperlinkPopup from "./ui/HyperlinkPopup.vue";
import MaterialSymbol from "./ui/MaterialSymbol.vue";

const HorizontalRuler = defineAsyncComponent({
  loader: () => import("./ui/HorizontalRuler.vue"),
  delay: 0,
  loadingComponent: {
    render: () =>
      h("div", {
        "aria-hidden": "true",
        style: { height: `${HORIZONTAL_RULER_HEIGHT_PX}px` },
      }),
  },
});
const VerticalRuler = defineAsyncComponent(
  () => import("./ui/VerticalRuler.vue"),
);
const ImageSelectionOverlay = defineAsyncComponent(
  () => import("./ImageSelectionOverlay.vue"),
);
const Toolbar = defineAsyncComponent(() => import("./Toolbar.vue"));
const TableToolbar = defineAsyncComponent(
  () => import("./ui/TableToolbar.vue"),
);
const DocumentOutline = defineAsyncComponent(
  () => import("./DocumentOutline.vue"),
);
const ContentControlWidgetsOverlay = defineAsyncComponent(
  () => import("./ContentControlWidgetsOverlay.vue"),
);
const TemplateDirectivesOverlay = defineAsyncComponent(
  () => import("./TemplateDirectivesOverlay.vue"),
);
const UnifiedSidebar = defineAsyncComponent(
  () => import("./UnifiedSidebar.vue"),
);
const DocxEditorDialogs = defineAsyncComponent(
  () => import("./DocxEditor/DocxEditorDialogs.vue"),
);

const props = withDefaults(defineProps<DocxEditorProps>(), {
  documentBuffer: null,
  document: null,
  showToolbar: true,
  toolbarPlacement: "row",
  showZoomControl: true,
  showReviewControls: true,
  readOnly: false,
  showCommentHighlights: true,
  author: "User",
  mode: "editing",
  initialZoom: 1,
  showOutline: true,
  autoOpenReviewSidebar: true,
  className: "",
  showTableInsert: true,
  showHeaderFooterEditing: true,
});

// Keep the mount-time host plugins stable across document replacements.
const externalPlugins = props.plugins ?? [];

type UnreportedChange = Parameters<
  NonNullable<DocxEditorProps["onUnreportedChange"]>
>[0];

const emit = defineEmits<{
  (e: "change", doc: Document): void;
  (e: "unreported-change", change: UnreportedChange): void;
  (e: "update:document", doc: Document | null): void;
  (e: "error", error: Error): void;
  (e: "ready"): void;
  (e: "rename", name: string): void;
  (e: "menu-action", action: string): void;
  (e: "mode-change", mode: EditorMode): void;
  (e: "comments-change", comments: Comment[]): void;
  (e: "find-result-change", result: FindResult | null): void;
}>();

// Provide the consumer's UI-injection overrides (or the built-in defaults) to
// the chrome subtree. Descendant chrome (Toolbar, FormattingBar) resolves the
// injected primitives via `useFolioUI`, so `components.ColorPicker` etc. take
// effect. Provided once at setup; the prop is not expected to change identity.
provideFolioUI(props.components);
// Inherit the host's reactive light/dark/system setting. With no provider the
// composable preserves the editor's existing light default. Teleported chrome
// receives the same resolved mode through the portal-class provider.
const isDark = useColorMode();
provideDocxPortalClass(isDark);

const reportToHost = useHostReport();
const hostListens = useHostListens();

/** Hand the host a document it owns; its listeners share it. */
function notifyHostDocument(doc: Document): void {
  reportToHost("change", [doc], () => emit("change", doc));
  emit("update:document", doc);
}

const { message: editorNotice, show: showEditorNotice } = useTransientNotice();

function reportEditorError(error: Error): void {
  // The user reads the catalog's message; the error goes to onError.
  if (CanonicalSessionRefusalError.is(error))
    showEditorNotice(canonicalRefusalNotice(error.ground, t, error.edit));
  reportToHost("error", [error], () => emit("error", error));
}

const editorMode = ref<EditorMode>(props.mode);

// Review controls (mirrors React's `useEditorMode` display state + toggle):
//  - `showReviewControls` gates the toolbar's track-changes toggle + markup
//    display-mode selector (documented default: true).
//  - `trackChangesOn` derives from the editing mode (suggesting === on).
//  - `displayMode` is independent local state controlling how tracked changes
//    render; the host applies the `folio-root--<mode>` class, exactly as React.
// Documented default (true) is supplied via `withDefaults`; Vue's boolean-prop
// casting resolves an absent boolean to `false`, so the default must live there
// rather than a `?? true` fallback (which the cast would pre-empt).
const showReviewControls = computed(() => props.showReviewControls);
const trackChangesOn = computed(() => isTrackChangesMode(editorMode.value));
const internalDisplayMode = ref<DisplayMode>("all-markup");
const displayMode = computed(() =>
  props.reviewDisplayMode === undefined
    ? internalDisplayMode.value
    : reviewDisplayModeToDisplayMode(props.reviewDisplayMode),
);
const readOnlyReason = computed(() =>
  getEditorReadOnlyReason({
    editingMode: editorMode.value,
    readOnlyProp: props.readOnly,
    displayMode: displayMode.value,
  }),
);
const readOnly = computed(() => readOnlyReason.value !== null);

function reportReadonlyEditAttempt(): void {
  const reason = readOnlyReason.value;
  if (reason !== null) props.onReadonlyEditAttempt?.(reason);
}

const toolbarReadOnly = computed(() =>
  readOnlyReason.value === null
    ? null
    : {
        reason: readOnlyReason.value,
        onEditAttempt: reportReadonlyEditAttempt,
      },
);

function toggleTrackChanges(): void {
  setEditorMode(toggledTrackChangesMode(editorMode.value));
}

function setDisplayMode(mode: DisplayMode): void {
  internalDisplayMode.value = mode;
}

// Root modifier class driving the tracked-change display CSS (mirrors React's
// `folio-root--<mode>`). `all-markup` is the default render, so it adds no class.
const displayModeClass = computed(() =>
  displayMode.value === "all-markup" ? "" : `folio-root--${displayMode.value}`,
);

const { t, status: localeStatus } = useEditorTranslation(reportEditorError);
const localeReady = computed(() => localeStatus.value.type === "ready");

// Stable functional component that renders a host-supplied VNodeChild
// (placeholder / loadingIndicator). Declaring it once — rather than minting a
// fresh `() => node` wrapper per render — keeps a constant component identity,
// so Vue patches the node in place instead of remounting the subtree on every
// reactive tick (each `stateTick` bump). `props: ["node"]` consumes `node` as a
// prop so it is not forwarded as a stray DOM attribute.
const VNodeRenderer: FunctionalComponent<{ node: VNodeChild }> = ({ node }) =>
  node;
VNodeRenderer.props = ["node"];

// Whether the host supplied a document to load. Drives the loading-vs-placeholder
// split while `isReady` is false (mirrors React's history.state gate).
const hasDocumentInput = computed(
  () => props.documentBuffer != null || props.document != null,
);

// True while a document is currently present (painted) — the Vue analogue of
// React's truthy `history.state`, which tracks the *current* document, not a
// permanent "ever rendered" latch. Gates `preserveDocumentWhileLoading`: a swap
// tears the PM view down (isReady flips false) but the previous pages stay
// painted in `pagesRef` until the new layout runs, so suppressing the loading
// interstitial keeps the prior document visible until the next paint replaces
// it. Set true once a document paints; cleared on explicit unload (below) so a
// later reload shows the loading indicator again, exactly as React does when
// `history.state` returns to null.
const hasRenderedDocumentOnce = ref(false);

// Mirror React's `history.state` going null on unload: when the host clears the
// document, drop the "currently present" flag so the next load is not treated
// as a seamless swap (which would suppress the loading indicator and blank the
// screen — no prior paint survives an unload).
watch(hasDocumentInput, (hasInput) => {
  if (!hasInput) {
    hasRenderedDocumentOnce.value = false;
  }
});

// ---- Template refs (paint targets) --------------------------------------
// The component root. Everything the editor renders, dialogs included, lives
// under it, so it is the containment root for scoped keyboard shortcuts.
const rootRef = ref<HTMLElement | null>(null);
const hiddenPmRef = ref<HTMLElement | null>(null);
const hiddenHfPmRef = ref<HTMLElement | null>(null);
const pagesRef = ref<HTMLElement | null>(null);
const pagesViewportRef = ref<HTMLElement | null>(null);
const editorScrollRef = ref<HTMLElement | null>(null);
const panelsRowRef = ref<HTMLElement | null>(null);
const toolbarShellRef = ref<HTMLElement | null>(null);
const isToolbarOverlay = computed(
  () => props.showToolbar && props.toolbarPlacement === "overlay",
);
const availablePanelWidth = ref(Number.POSITIVE_INFINITY);

// Passage highlight — ephemeral view state pushed in via the ref API
// (`highlightPassage` / `clearPassageHighlight`) and painted by
// `PassageHighlightOverlay`. Mirrors React's `PagedEditor.setPassageHighlight`
// range ref. Cleared on the next doc-changing transaction below.
const passageHighlightRange = ref<{ from: number; to: number } | null>(null);

// Ruler visibility — driven by the `showRuler` prop (default off). Renders the
// horizontal + vertical rulers, gated additionally on `!readOnly` (matching
// React, which hides the rulers in read-only mode).
const localRuler = ref(props.showRuler ?? false);
watch(
  () => props.showRuler,
  (visible) => {
    localRuler.value = visible ?? false;
  },
);
const rulerVisible = computed(() =>
  props.onShowRulerChange ? (props.showRuler ?? false) : localRuler.value,
);
function toggleRuler() {
  if (props.onShowRulerChange) props.onShowRulerChange(!rulerVisible.value);
  else localRuler.value = !localRuler.value;
}

// ---- Chrome state -------------------------------------------------------
const stateTick = ref(0);
const showFindReplace = ref(false);
const findFocusRequest = ref(0);
function openFindReplace() {
  showFindReplace.value = true;
  findFocusRequest.value += 1;
}
const showHyperlink = ref(false);
const showInsertSymbol = ref(false);
const showImageProperties = ref(false);
const showNumberingValue = ref(false);
const showPageSetup = ref(false);
const showTableProperties = ref(false);
const showWatermark = ref(false);
const showOutline = ref(props.showOutline);
const outlineDepthState = ref<OutlineDepth>(DEFAULT_OUTLINE_DEPTH);
const outlineDepth = computed(
  () => props.outlineDepth ?? outlineDepthState.value,
);
const handleOutlineDepthChange = (depth: OutlineDepth) => {
  if (props.outlineDepth === undefined) outlineDepthState.value = depth;
  props.onOutlineDepthChange?.(depth);
};
const showSidebar = ref(false);
const panelOverlay = ref<PanelOverlay>("none");
const activeSidebarItem = ref<string | null>(null);
const activeHeaderFooterRId = ref<string | null>(null);
const notePmRef = ref<HTMLElement | null>(null);
const bookmarks = shallowRef<{ name: string; label?: string }[]>([]);

// Populated by `useOutlineSidebar` — collected lazily on outline open and
// re-collected on doc changes while the panel stays open (see below).
const outlineHeadings = shallowRef<HeadingInfo[]>([]);
const visibleOutlineHeadings = computed(() =>
  filterHeadingsByDepth(outlineHeadings.value, outlineDepth.value),
);

const {
  zoom,
  zoomPercent,
  isMinZoom,
  isMaxZoom,
  setZoom,
  zoomIn,
  zoomOut,
  handleWheel: handleZoomWheel,
  handleKeyDown: handleZoomKeyDown,
  ZOOM_PRESETS,
} = useZoom(props.initialZoom);

// Ctrl/Cmd+wheel + trackpad-pinch zoom, gated on the `enableWheelZoom` prop
// (default enabled, matching React). Consulted here so the flag is honored.
function handleWheelZoomGated(event: WheelEvent): void {
  if (props.enableWheelZoom === false) {
    return;
  }
  handleZoomWheel(event);
}

// Global keyboard shortcuts (Ctrl+=/-/0 zoom, Ctrl+F/H find-replace, Ctrl+K
// hyperlink). Installs its own window-level listener on mount and tears it down
// on unmount, so no further wiring is needed here.
useKeyboardShortcuts({
  openFindReplace,
  showHyperlink,
  handleZoomKeyDown,
  scope: () => props.keyboardShortcuts ?? DEFAULT_KEYBOARD_SHORTCUT_SCOPE,
  roots: [rootRef],
});

// ---- Pipeline -----------------------------------------------------------
const autocompleteSuggestion = shallowRef<FolioAutocompleteState>({
  status: "idle",
});

const {
  editor,
  editorView,
  editorState,
  remoteSelections,
  headerFooterSelection,
  activeNoteStory,
  isReady,
  isDirty,
  parseError,
  layout,
  modelDocument,
  sourceBuffer,
  loadSequence,
  hiddenEditorWidth,
  blocks,
  measures,
  syncCoordinator,
  loadBuffer,
  loadDocument,
  save: saveDocument,
  getDocument,
  readDocument,
  readDocumentModel,
  preparePrint,
  getHeaderFooterView,
  insertHeaderFooterPageField,
  syncHeaderFooterViews,
  openNoteStory,
  closeNoteStory,
  getActiveNoteView,
  getCommands,
  reLayout,
  setEmbeddedFontFamilies,
} = useDocxEditor({
  onAutocompleteChange: (state) => {
    autocompleteSuggestion.value = state;
    props.onAutocompleteChange?.(state);
  },
  // Read at save time; comment management is set up below.
  hiddenContainer: hiddenPmRef,
  hiddenHeaderFooterContainer: hiddenHfPmRef,
  noteEditorContainer: notePmRef,
  pagesContainer: pagesRef,
  interactionContainer: rootRef,
  deferView: true,
  readOnly,
  editorMode,
  author: () => props.author,
  password: () => props.password,
  pageRenderer: () => props.pageRenderer,
  openingPreview: () => props.onOpeningPreview,
  markupView: displayMode,
  showCommentHighlights: () => props.showCommentHighlights,
  altChunkMarkerText: () => t("contentNotDisplayed"),
  showMarginGuides: () => props.showMarginGuides,
  marginGuideColor: () => props.marginGuideColor,
  externalPlugins,
  historyShortcuts: historyShortcutOwner(props.hostShortcuts ?? []),
  onCanonicalHistory: (effect) => props.onCanonicalHistory?.(effect),
  onCanonicalHistoryDrop: (drop) => props.onCanonicalHistoryDrop?.(drop),
  onCanonicalPasteWarnings: (warnings) =>
    props.onCanonicalPasteWarnings?.(warnings),
  collaboration: () => props.collaboration,
  // Template directives are driven by the overlay components below; this
  // threads the directive gate. Highlights read the host's terms.
  getAnonymizationTerms: () => props.anonymizationTerms,
  getDerivedFields: () => props.derivedFields,
  showTemplateDirectives: () => props.showTemplateDirectives,
  onSlashMenuChange: (state) => props.onSlashMenuChange?.(state),
  onSlashMenuKeyAction: (action) =>
    props.onSlashMenuKeyAction?.(action) ?? false,
  // The editor's notifications already carry a copy the host owns.
  onChange: notifyHostDocument,
  get onUnreportedChange() {
    if (!hostListens("unreported-change")) return undefined;
    return (change: UnreportedChange) =>
      reportToHost("unreported-change", [change], () =>
        emit("unreported-change", change),
      );
  },
  onError: reportEditorError,
  onSelectionUpdate: (state) => {
    props.onSelectionChange?.(extractSelectionState(state));
    // Selected plain text on every selection-bearing transaction. Atom inline
    // nodes (tab, hard_break) collapse to a single space; empty when collapsed.
    // Mirrors React's PagedEditor `onSelectionTextChange` (textBetween(" ", " ")).
    if (props.onSelectionTextChange) {
      const { from, to } = state.selection;
      const text = from === to ? "" : state.doc.textBetween(from, to, " ", " ");
      props.onSelectionTextChange({ from, to, text });
    }
  },
  onEditorViewReady: (view) => props.onEditorViewReady?.(view),
  onCopy: () => props.onCopy?.(),
  onCut: () => props.onCut?.(),
  onPaste: () => props.onPaste?.(),
  onReadOnlyEditAttempt: reportReadonlyEditAttempt,
  // Selective-save feature flags + tripwire observability, mirroring React's
  // DocxEditor save path. Read fresh on each save() so prop updates are honored.
  featureFlags: () => props.featureFlags,
  // Pass through only when the host actually provided a callback so it stays
  // `undefined` otherwise, mirroring React where the tripwire comparison is
  // gated on `onSelectiveSaveTripwire` being defined (an absent callback must
  // skip the expensive compareSelectiveVsFull, not run it into a no-op).
  onSelectiveSaveTripwire: props.onSelectiveSaveTripwire
    ? (result) => props.onSelectiveSaveTripwire?.(result)
    : undefined,
});

const internalEditor =
  readInternalFolioEditor(editor) ??
  panic("useDocxEditor must return an internal folio editor");

const readAnonymizationHighlights = () =>
  internalEditor.getAnonymizationHighlights();

/**
 * The current document for this component's own readers: never a host copy,
 * so reading it costs no copy. Read it, never write it or hand it on.
 */
const readCurrentDocument = (): Document | null => {
  const document = readDocument();
  return document && readModel(document);
};

// A passage highlight is a pointer into the pre-edit document; once the user
// edits, drop it rather than remapping it (mirrors React's clear-on-docChanged
// in PagedEditor's transaction handler — a citation highlight should simply
// disappear once the doc changes). Selection-only transactions keep the same
// doc node, so they leave the highlight in place.
watch(editorState, (next, prev) => {
  if (
    passageHighlightRange.value !== null &&
    next &&
    prev &&
    !next.doc.eq(prev.doc)
  ) {
    passageHighlightRange.value = null;
  }
});
// Another document, even an equal one, starts without the last one's highlight.
watch(
  loadSequence,
  () => {
    passageHighlightRange.value = null;
  },
  { flush: "sync" },
);

const activeStory = computed(() =>
  resolveActiveEditorStory({
    bodyView: editorView.value,
    headerFooterView: activeHeaderFooterRId.value
      ? getHeaderFooterView(activeHeaderFooterRId.value)
      : null,
    noteView: getActiveNoteView(),
  }),
);
const activeEditorView = computed(() => activeStory.value.view);

const activeNoteStoryLabel = computed(() => {
  const story = activeNoteStory.value;
  if (!story) return "";
  const label = t(
    story.kind === "footnote"
      ? "dialogs.footnoteProperties.footnotes"
      : "dialogs.footnoteProperties.endnotes",
  );
  return label;
});

// Show the loading interstitial while a document is loading, EXCEPT when the host
// opted into `preserveDocumentWhileLoading` and a prior document is already
// painted — then the swap is seamless (previous paint stays up). Mirrors React's
// `status === "loading" && (!preserveDocumentWhileLoading || !history.state)`.
const showLoadingIndicator = computed(
  () =>
    !isReady.value &&
    hasDocumentInput.value &&
    !(
      props.preserveDocumentWhileLoading === true &&
      hasRenderedDocumentOnce.value
    ),
);

// Font faces affect line measurement, so both embedded document fonts and
// host-provided faces must trigger a fresh layout once the browser accepts
// them. The lifecycle also unregisters faces when their document/prop source
// changes, preventing one editor load from leaking into the next.
function remeasureForFontChange(): void {
  resetCanvasContext();
  clearAllCaches();
  reLayout();
}

useFontLifecycle({
  isReady,
  sourceBuffer: () => sourceBuffer.value,
  fonts: () => props.fonts,
  remeasure: remeasureForFontChange,
  setEmbeddedFontFamilies,
});

// ---- Feature composables (order: image → hyperlink → pointer → context) --
const {
  selectedImage,
  imageInteracting,
  imageToolbarContext,
  handleToolbarImageWrap,
  handleImageTransform,
} = useImageActions({
  editorView: activeEditorView,
  stateTick,
});
const imageOverlayRequested = ref(false);
watch(
  selectedImage,
  (image) => {
    if (image) imageOverlayRequested.value = true;
  },
  { flush: "sync" },
);

const selectionSync = useSelectionSync({
  editorView,
  hiddenContainer: hiddenPmRef,
  pagesRef,
  zoom,
  markupView: displayMode,
  selectedImage,
  syncCoordinator,
  imageInteracting,
});

useRemoteSelectionSync({
  pagesRef,
  remoteSelections,
  syncCoordinator,
  zoom,
});

const {
  hyperlinkPopupData,
  handleHyperlinkSubmit,
  handleHyperlinkRemove,
  handleHyperlinkPopupNavigate,
  handleHyperlinkPopupEdit,
  handleHyperlinkPopupRemove,
} = useHyperlinkManagement({
  editorView: activeEditorView,
  getCommands,
  onLinkRemoved: () => showEditorNotice(t("editor.linkRemoved")),
});

/** Lay an opened document out now instead of waiting for its fonts. */
const finishOpening = (): void => {
  if (layout.value === null) editor.relayout();
};

const { scrollPageInfo, handleViewportScroll } = useViewportPages({
  scrollRootRef: editorScrollRef,
  zoom,
  layout,
  onPagesChange: (pages) => props.onPagesChange?.(pages),
});

const {
  tableInsertButton,
  hfEdit,
  resolvePos,
  setPmSelection,
  scrollVisiblePositionIntoView,
  handlePagesMouseDown,
  handlePagesMouseMove,
  handlePagesClick,
  handlePagesDoubleClick,
  openHeaderFooter,
  handleTableInsertClick,
  handleHfSave,
  handleHfRemove,
} = usePagesPointer({
  onExternalLink: (link) => props.onExternalLink?.(link) ?? "default",
  editorView,
  pagesRef,
  pagesViewportRef,
  selectedImage,
  imageInteracting,
  hyperlinkPopupData,
  readOnly,
  showHeaderFooterEditing: computed(() => props.showHeaderFooterEditing),
  applyCanonicalOperations: (operations) =>
    editor.applyCanonicalOperations(operations),
  layout,
  finishOpening,
  zoom,
  runBodyCommand: (command) => editor.executeCommand(command),
  getCommands,
  getDocument,
  getHfPmView: getHeaderFooterView,
  syncHfPMs: syncHeaderFooterViews,
  openNoteStory: (story) => {
    openNoteStory(story);
    selectionSync.clearOverlay();
  },
  closeNoteStory,
  getActiveNoteView,
  reLayout,
  clearOverlay: selectionSync.clearOverlay,
});

function handleReadOnlyPagesKeyDown(event: KeyboardEvent): void {
  if (event.defaultPrevented) return;
  if (!readOnly.value) {
    if (!internalEditor.mountedBy(event)) return;
    const view = editorView.value ?? internalEditor.readLiveView();
    if (!view) return;
    forwardMountKeyDown({ view, event });
    return;
  }
  if (!isReadOnlySelectionKey(event)) return;
  const view = editorView.value;
  if (!view) return;
  const handled = view.someProp("handleKeyDown", (handler) =>
    handler(view, event),
  );
  if (handled) event.preventDefault();
}

const getActiveHeaderFooterView = () =>
  hfEdit.value?.rId ? getHeaderFooterView(hfEdit.value.rId) : null;

const activeHeaderFooterSelection = computed(() => {
  const edit = hfEdit.value;
  const selection = headerFooterSelection.value;
  if (!edit?.rId || !selection || selection.rId !== edit.rId) return null;
  return { ...selection, pageNumber: edit.pageNumber };
});

watch(
  hfEdit,
  (edit) => {
    activeHeaderFooterRId.value = edit?.rId ?? null;
    if (edit) selectionSync.clearOverlay();
  },
  { immediate: true },
);

// Document Outline: heading collection + navigate-to-heading, driven off the
// visible pages viewport (the hidden PM is off-screen — see
// `scrollVisiblePositionIntoView`'s doc comment). `extractCommentsAndChanges`
// is unused here: DocxEditor.vue's own sidebar toggle (below) already reads
// comments reactively off `commentManagement.comments`, so only the
// outline-specific handlers from this composable are wired.
const outlineSidebar = useOutlineSidebar({
  editorView,
  readCurrentState: () => internalEditor.readCurrentState(),
  showOutline,
  showSidebar,
  outlineHeadings,
  activeSidebarItem,
  extractCommentsAndChanges: () => {},
  scrollToVisiblePosition: scrollVisiblePositionIntoView,
});

const {
  contextMenu,
  imageContextMenu,
  imageContextMenuTextActions,
  customTextMenuItems,
  handleContextMenu,
  handleSelectedImageContextMenu,
  handleImageWrapSelect,
  handleContextMenuAction,
} = useContextMenus({
  getActiveStory: () => activeStory.value.type,
  onContextMenuRequest: (request) =>
    props.onContextMenuRequest?.(request) ?? "default",
  editorView: activeEditorView,
  selectedImage,
  showImageProperties,
  showNumberingValue,
  getCommands,
  clearOverlay: selectionSync.clearOverlay,
  reportError: reportEditorError,
  setPmSelection,
  resolvePos,
  readOnly,
  customContextMenuItems: () => props.customContextMenuItems,
  onCustomContextAction: (id, range) =>
    props.onCustomContextAction?.(id, range),
  onCopy: () => props.onCopy?.(),
  onCut: () => props.onCut?.(),
  onPaste: () => props.onPaste?.(),
  onClipboardReadFailed: () => showEditorNotice(t("clipboardReadFailed")),
});

// Tracked-change sidebar cards: derive entries from the live editor state via
// core's extractTrackedChanges, re-running whenever a transaction bumps
// stateTick. `entries` is core's TrackedChangeEntry, which the sidebar's
// (re-exported) type now matches exactly, so no reconciliation is needed.
const trackedChangesResult = useTrackedChangesFromState(
  () => internalEditor.readCurrentState(),
  stateTick,
  internalEditor,
);
const trackedChanges = computed<TrackedChangeEntry[]>(
  () => trackedChangesResult.value.entries,
);

// Comment thread state + mutation handlers (add/reply/resolve/accept/reject),
// wired to core's comment ops. The host hears of a change through its
// `onCommentsChange` prop or the Vue-idiomatic `comments-change` event.
const commentManagement = useCommentManagement({
  editor,
  editorView,
  getDocument,
  author: () => props.author,
  commentsProp: () => props.comments,
  commentsFromRoom: () => props.collaboration !== undefined,
  canonicalTick: stateTick,
  onCommentsChange: (next) =>
    reportToHost("comments-change", [next], () =>
      emit("comments-change", next),
    ),
  reLayout,
  readOnly: () => readOnly.value,
  onReadOnlyEditAttempt: reportReadonlyEditAttempt,
});
const comments = commentManagement.comments;

// Interactive add-comment flow: floating button, pending highlight, submit.
const commentLifecycle = useCommentLifecycle({
  editorView: computed(() =>
    hfEdit.value || activeNoteStory.value ? null : editorView.value,
  ),
  pagesViewport: pagesViewportRef,
  pagesContainer: pagesRef,
  readOnly,
  createCanonicalComment: (text, range) => {
    const result = editor.applyCanonicalComment({
      type: "create",
      text,
      author: props.author,
      anchor: { kind: "selection", ...range, story: "main" },
    });
    if (result === null) return null;
    return result.status === "applied" ? (result.commentId ?? false) : false;
  },
  reLayout,
  showSidebar,
  setActiveSidebarItem: (id) => {
    activeSidebarItem.value = id;
  },
});

function handleStartAddComment(): void {
  commentLifecycle.startAddComment();
}

function handleCommentAdd(text: string): boolean {
  return commentLifecycle.handleAddComment(text);
}

function handleCommentReply(parentId: number, text: string): void {
  commentManagement.handleReply(parentId, text);
}

function handleCommentResolve(commentId: number): void {
  commentManagement.handleResolve(commentId);
}

function handleCommentUnresolve(commentId: number): void {
  commentManagement.handleUnresolve(commentId);
}

function handleCommentDelete(commentId: number): void {
  commentManagement.handleDelete(commentId);
}

function handleTrackedChangeReply(revisionId: number, text: string): void {
  commentManagement.handleTrackedChangeReply(revisionId, text);
}

function handleHyperlinkPopupCopy(href: string): void {
  void navigator.clipboard?.writeText(href);
  hyperlinkPopupData.value = null;
}

// ---- Document-derived computed refs -------------------------------------
// Read from the editor's document model: building a document here would run
// on every keystroke, in proportion to the document.
const currentChrome = computed(() => documentChrome(modelDocument.value));
const currentSectionProps = computed<DeepReadonly<SectionProperties> | null>(
  () => currentChrome.value.sectionProperties,
);
const currentWatermark = computed<DeepReadonly<Watermark> | undefined>(
  () => currentChrome.value.watermark,
);
const currentStyles = computed(() => currentChrome.value.styles);

const currentTableProperties = computed(() => {
  void stateTick.value;
  const view = activeEditorView.value;
  if (!view) {
    return {};
  }
  const table = getTableContext(view.state).table;
  if (!table) {
    return {};
  }
  return expectTableAttrs(table);
});

// Optional Toolbar props that must be OMITTED (not passed as `undefined`) under
// exactOptionalPropertyTypes: bind via `v-bind` so an absent value drops the key.
const toolbarDynamicProps = computed(() => {
  const dynamic: {
    fontFamilies?: ReadonlyArray<string | FontOption>;
    documentStyles?: DeepReadonly<Style[]>;
  } = {};
  if (props.fontFamilies !== undefined) {
    dynamic.fontFamilies = props.fontFamilies;
  }
  const styles = currentStyles.value;
  if (styles !== undefined) {
    dynamic.documentStyles = styles;
  }
  return dynamic;
});

const pageWidthPx = computed(
  () =>
    twipsToPixels(currentSectionProps.value?.pageWidth ?? 12240) * zoom.value,
);

const widestPageWidthPx = computed(() => {
  const pages = layout.value?.pages;
  if (!pages || pages.length === 0) return pageWidthPx.value;
  let widest = 0;
  for (const page of pages) widest = Math.max(widest, page.size.w);
  return widest * zoom.value;
});
// Opening the outline gives it a track of its own beside the page.
const outlineRequest = computed(() =>
  requestedOutline(
    panelOverlay.value,
    outlinePanelRequest(
      showOutline.value,
      outlineHeadings.value.length,
      props.outlinePresentation,
    ),
  ),
);
const panelLayout = computed(() =>
  computePanelLayout({
    availableWidth: availablePanelWidth.value,
    pageWidth: widestPageWidthPx.value,
    outline: outlineRequest.value,
    comments: showSidebar.value ? "open" : "closed",
  }),
);
const commentsSurface = computed(() => {
  if (panelLayout.value.comments === "column") return "column";
  if (
    panelLayout.value.comments === "drawer" &&
    panelOverlay.value === "comments"
  )
    return "drawer";
  return null;
});
watch(
  () => commentsSurface.value !== null,
  (open) => props.onCommentsPanelOpenChange?.(open),
  { immediate: true, flush: "post" },
);
const openCommentThreadCount = computed(
  () => commentThreads(comments.value).roots.filter(({ done }) => !done).length,
);
const editorAreaStyle = computed(() => ({
  minWidth:
    widestPageWidthPx.value +
    2 * PANEL_METRICS.pageMargin +
    panelLayout.value.commentsGutter +
    "px",
}));
const pagesViewportStyle = computed(() => ({
  paddingLeft: PANEL_METRICS.pageMargin + "px",
  paddingRight:
    PANEL_METRICS.pageMargin + panelLayout.value.commentsGutter + "px",
}));
const rulerStyle = computed(() => ({
  paddingLeft: PANEL_METRICS.pageMargin + "px",
  paddingRight:
    PANEL_METRICS.pageMargin + panelLayout.value.commentsGutter + "px",
  minWidth:
    widestPageWidthPx.value +
    2 * PANEL_METRICS.pageMargin +
    panelLayout.value.commentsGutter +
    "px",
}));
const activeHeadingId = ref<string | null>(null);
let activeHeadingLockUntil = 0;

function updateActiveHeading(): void {
  const container = editorScrollRef.value;
  if (!container || Date.now() < activeHeadingLockUntil) return;
  const anchors = findBodyPmAnchors(container);
  const top = container.getBoundingClientRect().top;
  const viewport = getEditorViewport(container);
  const threshold = viewport.top + viewport.height / 2;
  const offsets = anchors
    .map((el) => ({
      pm: readPaintedStart(el) ?? Number.NaN,
      top: el.getBoundingClientRect().top - top + container.scrollTop,
    }))
    .filter(({ pm }) => Number.isFinite(pm))
    .sort((a, b) => a.pm - b.pm);
  let next: string | null = null;
  for (const heading of visibleOutlineHeadings.value) {
    const candidate = offsets.find(({ pm }) => pm >= heading.pmPos);
    if (candidate && candidate.top <= threshold) next = heading.id;
  }
  activeHeadingId.value = next;
}

function dismissComments(): void {
  if (commentLifecycle.isAddingComment.value)
    commentLifecycle.handleCancelAddComment();
  showSidebar.value = false;
  activeSidebarItem.value = null;
  panelOverlay.value = "none";
}

function toggleComments(): void {
  if (commentsSurface.value === "drawer") {
    dismissComments();
    return;
  }
  if (commentsSurface.value === "column") {
    showSidebar.value = false;
    activeSidebarItem.value = null;
    return;
  }
  showSidebar.value = true;
  if (
    computePanelLayout({
      availableWidth: availablePanelWidth.value,
      pageWidth: widestPageWidthPx.value,
      outline: outlineRequest.value,
      comments: "open",
    }).comments === "drawer"
  )
    panelOverlay.value = "comments";
}

function toggleOutlineOverlay(): void {
  panelOverlay.value = panelOverlay.value === "outline" ? "none" : "outline";
}

function handleOutlineNavigate({ id, pmPos }: HeadingInfo): void {
  activeHeadingId.value = id;
  activeHeadingLockUntil = Date.now() + 900;
  outlineSidebar.handleOutlineNavigate(pmPos);
}

// An overlay closes if its panel is no longer available.
watch(panelLayout, (next) => {
  panelOverlay.value = overlayAfterLayout(panelOverlay.value, next);
});
watch(
  [() => commentLifecycle.isAddingComment.value, panelLayout],
  ([adding, next]) => {
    if (adding && next.comments === "drawer") panelOverlay.value = "comments";
  },
);

const resolvedCommentIds = computed(() => {
  const ids = new Set<number>();
  for (const comment of comments.value) if (comment.done) ids.add(comment.id);
  return ids;
});

// Scales the pages and every layer over them as one element, so a layer placed
// in page coordinates follows its text through the whole zoom animation.
const pagesScaleStyle = computed(() => ({
  transform: zoom.value === 1 ? undefined : `scale(${zoom.value})`,
  transformOrigin: "top center",
  transition: "transform 0.2s ease",
}));

// ---- Feature handlers ----------------------------------------------------
const {
  handleApplyStyle,
  handleInsertSymbol,
  handleInsertSectionBreakNextPage,
  handleInsertSectionBreakContinuous,
} = useFormattingActions({
  editorView: activeEditorView,
  getDocument: readCurrentDocument,
});

// Insert flow: prefer the host `onInsert*` prop when provided, otherwise fall
// back to the core view-level helpers (mirrors the contract documented on
// DocxEditorProps). Both the title-bar MenuBar and the toolbar drive these.
function handleInsertImageAction(): void {
  if (props.onInsertImage) {
    props.onInsertImage();
    return;
  }
  const view = activeEditorView.value;
  if (!view) {
    return;
  }
  // No host handler: open the OS file picker and insert directly, matching
  // React's `insertImageFromFile` flow (no intermediate dialog).
  const input = document.createElement("input");
  input.type = "file";
  input.accept = "image/*";
  input.style.display = "none";
  input.addEventListener("change", () => {
    const file = input.files?.[0];
    if (file) {
      void insertImageFromFile(view, file, () => view.focus()).then(
        (inserted) => inserted.tapError(reportEditorError),
      );
    }
    // Some browsers (iOS Safari, restricted iframes) require the input to be
    // connected to the DOM for `.click()` to open the picker; mirror React's
    // mounted hidden input by attaching it, then clean up after selection.
    input.remove();
  });
  document.body.appendChild(input);
  input.click();
}

function handleInsertTableAction(rows: number, cols: number): void {
  if (props.onInsertTable) {
    props.onInsertTable(rows, cols);
    return;
  }
  const view = activeEditorView.value;
  if (!view) {
    return;
  }
  insertTableInView(view, rows, cols);
  view.focus();
}

function handleInsertPageBreakAction(): void {
  if (props.onInsertPageBreak) {
    props.onInsertPageBreak();
    return;
  }
  const view = editorView.value;
  if (!view) {
    return;
  }
  insertPageBreakInView(view);
  view.focus();
}

function handleInsertTOCAction(): void {
  if (props.onInsertTOC) {
    props.onInsertTOC();
    return;
  }
  const view = editorView.value;
  if (!view) {
    return;
  }
  // The document's language, not English: `insertTableOfContentsInView`
  // takes the title because folio-core has no locale.
  insertTableOfContentsInView(view, { title: t("toolbar.tableOfContents") });
  view.focus();
}

// Page-setup + ruler edit handlers. The margin / indent / tab-stop handlers feed
// the horizontal + vertical rulers (showRuler); the page-setup dialog reuses
// handlePageSetupApply. Margin / page-size writes mutate section properties
// directly (no PM transaction), so they notify the host through `onChange` here;
// indent / tab-stop edits run through the view's command owner and already
// notify via the transaction pipeline.
const {
  handlePageSetupApply,
  handleLeftMarginChange,
  handleRightMarginChange,
  handleTopMarginChange,
  handleBottomMarginChange,
  handleIndentLeftChange,
  handleIndentRightChange,
  handleFirstLineIndentChange,
  handleTabStopRemove,
} = usePageSetupControls({
  editorView: activeEditorView,
  getDocument,
  readOnly,
  stateTick,
  reLayout,
  // The page setup writes the copy `getDocument` made, which is the host's.
  onChange: notifyHostDocument,
  applySectionProperties: (properties) => {
    const result = editor.applyCanonicalSectionProperties(properties);
    if (result === null) return "unhandled";
    return result.status;
  },
});

// Paragraph indent snapshot for the horizontal ruler's indent handles. Derived
// from core's extractSelectionContext, re-run on every selection/doc tick.
// Mirrors React's `state.paragraph*` ruler inputs.
const paragraphIndent = computed(() => {
  void stateTick.value;
  const view = activeEditorView.value;
  const pf = view
    ? extractSelectionContext(view.state).paragraphFormatting
    : {};
  return {
    indentLeft: pf.indentLeft ?? 0,
    indentRight: pf.indentRight ?? 0,
    firstLineIndent: pf.indentFirstLine ?? 0,
    hangingIndent: pf.hangingIndent ?? false,
    tabs: pf.tabs ?? null,
  };
});

function setEditorMode(mode: EditorMode): void {
  if (editorMode.value === mode) {
    return;
  }
  editorMode.value = mode;
  reportToHost("mode-change", [mode], () => emit("mode-change", mode));
}

function handleMenuAction(action: string): void {
  switch (action) {
    case "find":
    case "findReplace":
      openFindReplace();
      break;
    case "insertSymbol":
      showInsertSymbol.value = true;
      break;
    case "insertHyperlink":
      showHyperlink.value = true;
      break;
    case "pageSetup":
      showPageSetup.value = true;
      break;
    case "watermark":
      if (!readOnly.value) {
        showWatermark.value = true;
      }
      break;
    case "toggleOutline":
      outlineSidebar.handleToggleOutline();
      break;
    case "toggleSidebar":
      showSidebar.value = !showSidebar.value;
      break;
    case "insertImage":
      handleInsertImageAction();
      break;
    case "insertPageBreak":
      handleInsertPageBreakAction();
      break;
    case "insertSectionBreakNextPage":
      handleInsertSectionBreakNextPage();
      break;
    case "insertSectionBreakContinuous":
      handleInsertSectionBreakContinuous();
      break;
    case "insertTOC":
      handleInsertTOCAction();
      break;
    default:
      break;
  }
  emit("menu-action", action);
}

function handleWatermarkApply(watermark: Watermark | undefined): void {
  if (readOnly.value) {
    return;
  }
  const doc = getDocument();
  if (!doc) {
    return;
  }
  // The watermark lives in the header parts, journaled as one operation.
  if (!editor.applyCanonicalOperations(watermarkOperations(doc, watermark)))
    return;
  syncHeaderFooterViews();
  reLayout();
}

// Insert > Table (menu grid picker) routes through the shared insert handler so
// it honors the host `onInsertTable` prop or falls back to the core helper.
function handleMenuTableInsert(rows: number, cols: number): void {
  handleInsertTableAction(rows, cols);
}

function handleNumberingValueApply(value: number): void {
  const view = activeEditorView.value;
  const factory = getCommands()["setNumberingValue"];
  if (readOnly.value || !view || !factory) {
    return;
  }
  executeEditorCommand(view, factory(value));
  view.focus();
}

function handleTablePropertiesApply(properties: TablePropertiesCommand): void {
  const view = activeEditorView.value;
  const factory = getCommands()["setTableProperties"];
  if (!view || !factory) {
    return;
  }
  executeEditorCommand(view, factory(properties));
  view.focus();
}

// ---- Loading + lifecycle -------------------------------------------------
const sidebarAutoOpenedRef = ref(false);
useDocumentLifecycle({
  documentBuffer: () => props.documentBuffer ?? null,
  document: () => props.document ?? null,
  loadDocumentBuffer: loadBuffer,
  loadDocument,
  sidebarAutoOpenedRef,
});

watch(
  () => props.mode,
  (mode) => {
    if (mode && mode !== editorMode.value) {
      editorMode.value = mode;
    }
  },
);

watch(
  () => props.showOutline,
  (next) => {
    showOutline.value = !!next;
    // Host-driven open (as opposed to a user click through
    // `handleToggleOutline`) still needs headings collected.
    outlineSidebar.recomputeHeadingsIfOpen();
  },
);

// Scroll-offset bridge on the document scroll container. `initialScrollTop` is
// applied once per load (rAF-deferred so the first paint settles first);
// `onScrollTopChange` fires the raw scrollTop on every scroll.
const initialScrollAppliedRef = ref(false);

function handleEditorScroll(event: Event): void {
  handleViewportScroll();
  const target = event.currentTarget;
  if (target instanceof HTMLElement) {
    props.onScrollTopChange?.(target.scrollTop);
  }
  updateActiveHeading();
}

function applyInitialScrollTop(): void {
  if (props.initialScrollTop === undefined || initialScrollAppliedRef.value) {
    return;
  }
  initialScrollAppliedRef.value = true;
  const top = props.initialScrollTop;
  requestAnimationFrame(() => {
    if (editorScrollRef.value) {
      scrollEditorTo(editorScrollRef.value, { top, behavior: "instant" });
    }
  });
}

// Reset as the previous document unloads, before the next view-ready callback.
// A host's navigation from onEditorViewReady or ready then owns the scroll.
watch(
  isReady,
  (ready) => {
    if (ready) return;
    initialScrollAppliedRef.value = false;
    scrollEditorTo(editorScrollRef.value, {
      top: 0,
      left: 0,
      behavior: "instant",
    });
  },
  { flush: "sync" },
);

watch(isReady, (ready) => {
  if (!ready) return;
  // Mark that a document has painted, so a later `preserveDocumentWhileLoading`
  // swap keeps the prior pages visible instead of flashing the loading state.
  hasRenderedDocumentOnce.value = true;

  // A document just (re)painted: re-collect headings if the outline panel is
  // already open — covers the initial-mount `showOutline` prop and a document
  // swap while the panel stays open (an outline toggle can't fire in either
  // case, since it was already open before the view existed).
  outlineSidebar.recomputeHeadingsIfOpen();

  // Populate the sidebar from comments embedded in the loaded document
  // (uncontrolled only); controlled hosts own the array via `comments`.
  commentManagement.seedFromDocument();

  // Surface the parsed document's editing-compatibility report (once per load).
  const doc = readCurrentDocument();
  if (doc) {
    props.onCompatibilityChange?.(inspectDocxCompatibility(doc));
  }

  applyInitialScrollTop();
  emit("ready");
});

// Recompute the open outline when a document's state is prepared or its view
// mounts. An edit in a mounted view reaches it through `docChange` instead.
watch(
  [
    editorView,
    () => (editorView.value ? null : (editorState.value?.doc ?? null)),
  ],
  () => outlineSidebar.recomputeHeadingsIfOpen(),
);

// Seeding the comments and marking the document ready can settle in either
// order. Watch both so an open thread auto-opens exactly once per load.
watch([isReady, openCommentThreadCount], ([ready, count]) => {
  if (
    !ready ||
    count === 0 ||
    props.autoOpenReviewSidebar === false ||
    sidebarAutoOpenedRef.value
  )
    return;
  sidebarAutoOpenedRef.value = true;
  showSidebar.value = true;
});

watch(
  [panelsRowRef, editorScrollRef],
  ([row, scrollContainer], _previous, onCleanup) => {
    if (!row) return;
    onCleanup(
      observePanelWidth({
        row,
        scrollContainer,
        onWidth: (width) => {
          availablePanelWidth.value = width;
        },
      }),
    );
  },
  { flush: "post" },
);

watch(
  [isToolbarOverlay, toolbarShellRef, editorScrollRef],
  ([overlays, frame, scrollContainer], _previous, onCleanup) => {
    const host = frame?.parentElement;
    if (!overlays || !frame || !host || !scrollContainer) return;
    onCleanup(observeToolbarOverlay({ frame, host, scrollContainer }));
  },
  { flush: "post", immediate: true },
);

// Recompute chrome state on every selection / doc / layout event (Requirement 3).
onMounted(() => {
  const offSelection = internalEditor.on("selectionChange", () => {
    stateTick.value++;
    commentLifecycle.updateFloatingButton();
  });
  const offDoc = internalEditor.on("docChange", () => {
    stateTick.value++;
    if (documentSearch.searchText.value) documentSearch.scheduleSearch();
    outlineSidebar.recomputeHeadingsIfOpen();
  });
  const offLayout = internalEditor.on("layoutComplete", () => {
    stateTick.value++;
    requestAnimationFrame(updateActiveHeading);
  });
  // Ping the host whenever a (bundled / embedded / system) font finishes loading
  // so it can re-render. Core's fontLoader is a module-level pub/sub shared with
  // React; the font-name array is ignored, matching React's DocxEditor.
  const offFontsLoaded = onFontsLoaded(() => props.onFontsLoaded?.());
  // The paste-without-formatting keystroke owns no UI: a failed clipboard
  // read reaches the editor as a bubbling event.
  const onClipboardReadError = () => showEditorNotice(t("clipboardReadFailed"));
  document.addEventListener(CLIPBOARD_READ_ERROR_EVENT, onClipboardReadError);
  onBeforeUnmount(() => {
    document.removeEventListener(
      CLIPBOARD_READ_ERROR_EVENT,
      onClipboardReadError,
    );
    offSelection();
    offDoc();
    offLayout();
    offFontsLoaded();
  });
});

const documentSearch = useFindReplace({
  editorView,
  pagesRef,
  getDocument: () => {
    const document = readCurrentDocument();
    if (!document) return null;
    return {
      ...document,
      package: {
        ...document.package,
        document: { ...document.package.document, comments: comments.value },
      },
    };
  },
  layout,
  commentRoot: rootRef,
  revealComment: (commentId) => {
    const threadId = commentThreads(comments.value).threadIdOf(commentId);
    // A reply under a tracked change opens that change's card.
    const change = trackedChanges.value.findIndex(
      (entry) =>
        threadId !== undefined && revisionIdsOf(entry).includes(threadId),
    );
    const isComment = comments.value.some(({ id }) => id === threadId);
    activeSidebarItem.value =
      !isComment && change !== -1
        ? `tc-${trackedChanges.value[change]?.revisionId}-${change}`
        : `comment-${threadId ?? commentId}`;
    showSidebar.value = true;
    if (panelLayout.value.comments === "drawer")
      panelOverlay.value = "comments";
  },
  displayMode,
  readOnly,
  onReadonlyEditAttempt: reportReadonlyEditAttempt,
  onResultChange: (result) =>
    reportToHost("find-result-change", [result], () =>
      emit("find-result-change", result),
    ),
});
watch(layout, () => {
  if (documentSearch.searchText.value) documentSearch.scheduleSearch();
});
watch(comments, () => {
  if (documentSearch.searchText.value) documentSearch.scheduleSearch();
});
watch(isReady, (ready) => {
  if (!ready) documentSearch.clear();
});

// ---- Imperative ref surface ---------------------------------------------
const { exposed } = useDocxEditorRefApi({
  openCommentComposer: () => {
    const active = activeStory.value;
    if (active.type !== "body" || hfEdit.value || activeNoteStory.value)
      return false;
    const range = currentCommentRange(active.view);
    return range !== null && commentLifecycle.startAddComment(range);
  },
  setCommentsPanelOpen: (open) => {
    if (open !== (commentsSurface.value !== null)) toggleComments();
  },
  getReadOnlyReason: () => readOnlyReason.value,
  markupView: displayMode,
  editor,
  editorView,
  // Doc-dirty flag (any doc-changing transaction; cleared on save + load) and
  // comment-list dirty flag together back `hasPendingChanges`, mirroring React's
  // canonical journal read OR-ed with commentsDirtyRef. The ref API's
  // save wrapper clears the comment flag; useDocxEditor clears the doc flag.
  isDirty,
  commentsDirty: commentManagement.commentsDirty,
  clearCommentsDirty: commentManagement.clearCommentsDirty,
  saveDocument,
  layout,
  finishOpening,
  pagesRef,
  scrollRootRef: editorScrollRef,
  zoom,
  scrollVisiblePositionIntoView,
  setPassageHighlight: (range) => {
    passageHighlightRange.value = range;
  },
  author: () => props.author,
  getComments: () =>
    commentManagement.comments.value.map((comment) => structuredClone(comment)),
  setComments: (nextComments) => {
    commentManagement.setComments(nextComments);
  },
  focus: () => activeEditorView.value?.focus(),
  readDocumentModel,
  modelDocument,
  preparePrint,
  getDocument,
  getActiveView: () => activeEditorView.value,
  openHeaderFooter,
  getActiveCanonicalStory: () => {
    const note = activeNoteStory.value;
    if (note) return { kind: note.kind, id: note.noteId };
    const headerFooter = hfEdit.value;
    if (headerFooter?.rId)
      return { kind: headerFooter.position, rId: headerFooter.rId };
    return "main";
  },
  closeNoteStory,
  getHeaderFooterView,
  insertHeaderFooterPageField,
  setZoom,
  search: documentSearch,
  openFindReplace: () => {
    openFindReplace();
  },
  print: () => {
    if (props.onPrint) {
      props.onPrint();
      return;
    }
    requestDocumentPrint({
      pages: pagesRef.value,
      getLayout: () => (isReady.value ? layout.value : null),
      onFailure: () => showEditorNotice(t("printRedirect")),
    });
  },
  onSave: props.onSave,
});
const activeHistoryAvailability = computed(() => {
  void stateTick.value;
  if (hfEdit.value || activeNoteStory.value) {
    const paged = exposed.getEditorRef();
    return {
      canUndo: paged?.canUndo() ?? false,
      canRedo: paged?.canRedo() ?? false,
    };
  }
  return {
    canUndo: internalEditor.canUndo(),
    canRedo: internalEditor.canRedo(),
  };
});

function undoActiveStory(): void {
  exposed.undo();
  activeEditorView.value?.focus();
}

function redoActiveStory(): void {
  exposed.redo();
  activeEditorView.value?.focus();
}

defineExpose(exposed);
</script>

<style scoped>
.docx-editor-vue {
  --doc-find-highlight: color-mix(
    in srgb,
    var(--doc-primary, var(--primary, #1a73e8)) 25%,
    transparent
  );
  --doc-find-current: color-mix(
    in srgb,
    var(--doc-primary, var(--primary, #1a73e8)) 55%,
    transparent
  );
  position: relative;
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
}
.docx-editor-vue__toolbar-shell {
  flex: 0 0 auto;
}
/* The bar scrolls sideways and has a surface of its own in a row; over the
   document the frame carries the surface for the menu and the tools. */
.folio-toolbar-overlay :deep(.basic-toolbar) {
  margin: 0;
  background: transparent;
}
/* A message stands above the toolbar, never beneath it. */
.folio-toolbar-overlay
  ~ :is(
    .docx-editor-vue__error,
    .docx-editor-vue__loading,
    .docx-editor-vue__placeholder,
    .docx-editor-vue__notice
  ) {
  order: -1;
}
.docx-editor-vue__editor-scroll--under-toolbar {
  padding-block-start: var(--folio-toolbar-inset, 0px);
  scroll-padding-block-start: var(--folio-toolbar-inset, 0px);
}
.docx-editor-vue__hidden-pm-wrapper {
  position: fixed;
  left: -9999px;
  top: 0;
  width: 1px;
  height: 1px;
  overflow: hidden;
  opacity: 0;
  z-index: -1;
  pointer-events: none;
  contain: layout paint;
  overflow-anchor: none;
}
.docx-editor-vue__hidden-pm-host {
  position: absolute;
  left: 0;
  top: 0;
  user-select: none;
  overflow-anchor: none;
}
.docx-editor-vue__hidden-hf-pm {
  position: fixed;
  left: -9999px;
  top: 0;
  opacity: 0;
  z-index: -1;
  pointer-events: none;
}
.docx-editor-vue__panels-row {
  position: relative;
  display: flex;
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
}
.docx-editor-vue__panel-scrim {
  position: absolute;
  inset: 0;
  z-index: 45;
  background: rgb(0 0 0 / 24%);
}
.docx-editor-vue__editor-scroll {
  flex: 1 1 auto;
  min-height: 0;
  min-width: 0;
  overflow: auto;
  position: relative;
}
.docx-editor-vue__editor-area {
  position: relative;
  display: flex;
  flex-direction: column;
  width: 100%;
}
.docx-editor-vue__pages-viewport {
  position: relative;
  width: 100%;
  box-sizing: border-box;
  display: flex;
  flex-direction: column;
  align-items: center;
}
/* Coordinate anchor + paint surface for the decoration overlays (anonymization,
   template directives). Covers the content wrapper so its top-left matches the
   projection origin. The wrapper scales the layers with the pages, so they
   paint in page coordinates. */
.docx-editor-vue__decoration-origin {
  position: absolute;
  top: 0;
  left: 0;
  width: 100%;
  height: 100%;
  pointer-events: none;
  z-index: 1;
}
@keyframes folio-caret-blink {
  0%,
  45% {
    opacity: 1;
  }
  50%,
  95% {
    opacity: 0;
  }
  100% {
    opacity: 1;
  }
}
.docx-editor-vue__table-insert-btn {
  position: absolute;
  z-index: 6;
  width: 20px;
  height: 20px;
  transform: translate(-50%, -50%);
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 0;
  border: 1px solid var(--doc-primary, #1a73e8);
  border-radius: 50%;
  background: var(--doc-surface, #fff);
  color: var(--doc-primary, #1a73e8);
  font-size: 15px;
  line-height: 1;
  cursor: pointer;
}
.docx-editor-vue__table-insert-btn:hover {
  background: var(--doc-primary, #1a73e8);
  color: var(--doc-on-primary, #fff);
}
.docx-editor-vue__note-editor {
  position: absolute;
  right: 24px;
  bottom: 24px;
  z-index: 30;
  width: min(560px, calc(100% - 48px));
  max-height: 45%;
  overflow: auto;
  border: 1px solid var(--doc-border, rgb(0 0 0 / 18%));
  border-radius: 6px;
  background: var(--doc-canvas, #fff);
  color: var(--doc-canvas-text, #000);
  box-shadow: 0 8px 28px rgb(0 0 0 / 18%);
}
.docx-editor-vue__note-editor-header {
  position: sticky;
  top: 0;
  z-index: 1;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 8px 12px;
  border-bottom: 1px solid var(--doc-border, rgb(0 0 0 / 12%));
  background: var(--doc-canvas, #fff);
  font-size: 12px;
  font-weight: 600;
}
.docx-editor-vue__note-editor-header button {
  border: 0;
  background: transparent;
  color: inherit;
  cursor: pointer;
}
.docx-editor-vue__note-editor-host {
  min-height: 72px;
  padding: 12px 16px;
}
.docx-editor-vue__add-comment-btn {
  position: absolute;
  z-index: 50;
  transform: translate(-50%, -50%);
  width: 28px;
  height: 28px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 0;
  border: 1px solid var(--doc-border, #dadce0);
  border-radius: 6px;
  background: var(--doc-page, #fff);
  color: var(--doc-text-muted, #5f6368);
  cursor: pointer;
}
.docx-editor-vue__add-comment-btn:hover {
  background: var(--doc-shadow-subtle, #f1f3f4);
  color: var(--doc-primary, #1a73e8);
}
.docx-editor-vue__error {
  padding: 12px;
  color: var(--destructive, #b00020);
}
.docx-editor-vue__notice {
  padding: 12px;
  color: var(--foreground);
}
.docx-editor-vue[data-folio-locale-pending]
  > :not(.docx-editor-vue__locale-loading) {
  visibility: hidden;
}
.docx-editor-vue__locale-loading {
  position: absolute;
  inset: 0;
}
.docx-editor-vue__loading,
.docx-editor-vue__placeholder {
  padding: 12px;
  opacity: 0.7;
}
/* Horizontal ruler — sticky at the top of the scroll container, centered over
   the page so it tracks horizontal scrolling. Mirrors React's ruler shell. */
.docx-editor-vue__ruler-h {
  position: sticky;
  top: 0;
  z-index: 20;
  display: flex;
  justify-content: center;
  flex-shrink: 0;
  padding-block: 4px;
  background-color: var(--doc-canvas-surface, var(--doc-page, white));
}
/* Under the toolbar it lies on the veil. */
.docx-editor-vue__ruler-h.folio-toolbar-overlay-ruler {
  z-index: 42;
  background: none;
}
/* Vertical ruler — far-left gutter of the editor area; deliberately does not
   track page centering (word-processor gutter convention). */
.docx-editor-vue__ruler-v {
  position: absolute;
  left: 0;
  top: 0;
  z-index: 20;
}
</style>

<!--
  Track-changes display modes. Non-scoped: the `.docx-insertion` /
  `.docx-deletion` spans are painted by ProseMirror's `toDOM` (with inline
  author-color styles), so they never carry this SFC's scope attribute; these
  overrides must be global to win against the inline styles via `!important`.
  Ported verbatim from packages/react/src/styles/editor.css so both adapters
  render each display mode identically.

  All Markup: default — per-author colored underline / strikethrough (inline)
  No Markup: hide change styling, show final result
  Original: hide insertions, show deletions as normal text
  Simple Markup: hide inline marks, show clean text

  The body's pages are laid out from the text each view shows (the layout
  pipeline's `markupView`), so its painted runs carry no change classes in
  these views. The rules still apply to the hidden editor's change spans and
  to the header, footer and note stories, painted from their authored text.
-->
<style>
@import "prosemirror-view/style/prosemirror.css";
@import "@stll/folio-core/hidden-editor.css";
@import "@stll/folio-core/toolbar-overlay.css";

/* --- No Markup: show accepted result without change marks --- */
.folio-root--no-markup .docx-insertion {
  color: inherit !important;
  text-decoration: none !important;
  background: none !important;
}
.folio-root--no-markup .docx-deletion {
  display: none !important;
}

/* --- Original: show pre-change state --- */
.folio-root--original .docx-insertion {
  display: none !important;
}
.folio-root--original .docx-deletion {
  color: inherit !important;
  text-decoration: none !important;
  background: none !important;
}

/* --- Simple Markup: clean text (hide inline marks) --- */
.folio-root--simple-markup .docx-insertion {
  color: inherit !important;
  text-decoration: none !important;
  background: none !important;
}
.folio-root--simple-markup .docx-deletion {
  display: none !important;
}
</style>
