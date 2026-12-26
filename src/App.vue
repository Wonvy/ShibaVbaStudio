<template>
  <div
    class="ide-shell"
    :class="{ 'is-maximized': isMaximized }"
    :data-theme="theme"
    @keydown="onGlobalKeydown"
    @click="closeFloatingMenus"
  >
    <!-- 无边框一体化顶部栏（支持原生拖动、双击最大化、右上角自绘窗口控制按钮） -->
    <header class="ide-topbar" data-tauri-drag-region @dblclick.self="handleToggleMaximize">
      <div class="brand-group" @click.stop>
        <img
          :src="shibaLogoUrl"
          alt="ShibaVBA Studio"
          class="brand-logo"
          draggable="false"
          data-tauri-drag-region
        />
        <span class="brand-title" data-tauri-drag-region>ShibaVBA</span>

        <button
          type="button"
          class="title-proj-btn"
          :class="{ open: projectMenuOpen }"
          :title="t('menu.projectTooltip')"
          @click="projectMenuOpen = !projectMenuOpen"
        >
          <span>{{ workspace.manifest.name }}</span>
          <ChevronDown :size="12" />
        </button>

        <div v-if="projectMenuOpen" class="title-menu-pop title-menu-wide">
          <button type="button" class="title-menu-item" @click="runMenuAction(handleOpenWorkspace)">
            <FolderOpen :size="13" />
            <span>{{ t('menu.openWorkspace') }}</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(openInitModal)">
            <FolderPlus :size="13" />
            <span>{{ t('menu.initWorkspace') }}</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(handleOpenOfficialShowcase)">
            <BookOpen :size="13" />
            <span>{{ t('menu.openOfficialShowcase') }}</span>
          </button>

          <template v-if="recentProjects.length > 0">
            <div class="title-menu-sep"></div>
            <div class="title-menu-sec-head">
              <span>{{ t('menu.recentProjects') }}</span>
              <button
                type="button"
                class="title-menu-clear"
                @click.stop="handleClearRecentProjects"
              >
                {{ t('menu.clearRecent') }}
              </button>
            </div>
            <div class="title-recent-list">
              <div
                v-for="item in recentProjects.slice(0, 8)"
                :key="item.rootDir"
                class="title-recent-row"
                :class="{ active: isCurrentWorkspace(item.rootDir) }"
                :title="item.rootDir"
                @click="runMenuAction(() => handleOpenRecentProject(item.rootDir))"
              >
                <Check v-if="isCurrentWorkspace(item.rootDir)" :size="12" class="title-recent-chk" />
                <History v-else :size="12" class="title-recent-ic" />
                <div class="title-recent-text">
                  <span class="title-recent-name">{{ item.name }}</span>
                  <span class="title-recent-path">{{ formatShortProjectPath(item.rootDir) }}</span>
                </div>
                <button
                  type="button"
                  class="title-recent-del"
                  :title="t('menu.removeRecent')"
                  @click.stop="handleRemoveRecentProject(item.rootDir)"
                >
                  <X :size="11" />
                </button>
              </div>
            </div>
          </template>

          <div class="title-menu-sep"></div>
          <button type="button" class="title-menu-item" @click="runMenuAction(openUnpackModal)">
            <PackageOpen :size="13" />
            <span>{{ t('menu.unpackPackage') }}</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(handleSyncFromPackage)">
            <RefreshCw :size="13" />
            <span>{{ t('menu.syncFromPackage') }}</span>
          </button>
          <div class="title-menu-sep"></div>
          <button type="button" class="title-menu-item" @click="runMenuAction(openModernizeModal)">
            <Sparkles :size="13" />
            <span>{{ t('menu.modernizeForms') }}</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(() => (showActiveXModal = true))">
            <ShieldAlert :size="13" />
            <span>{{ t('menu.activexDoctor', { count: workspace.activexFindings.length }) }}</span>
          </button>
          <div class="title-menu-sep"></div>
          <button type="button" class="title-menu-item" @click="runMenuAction(() => openSettingsModal('appearance'))">
            <Settings :size="13" />
            <span>{{ t('menu.settings') }}</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(() => handleCheckForUpdates(true))">
            <Download :size="13" />
            <span>{{ t('menu.checkUpdates') }}</span>
          </button>
        </div>
      </div>

      <!-- 中央可拖动标题胶囊 -->
      <div class="topbar-drag-center" data-tauri-drag-region @dblclick="handleToggleMaximize">
        <span class="title-file-pill">
          <span>{{ activeTitle }}</span>
          <span v-if="isDirty" class="crumb-dirty" style="width: 6px; height: 6px"></span>
        </span>
      </div>

      <!-- 右侧精简核心动作 + 自绘窗口控制 -->
      <div class="topbar-right">
        <div class="topbar-actions">
          <button
            v-if="updateInfo?.hasUpdate"
            class="tb-btn update-pill-btn"
            @click="updateDialogOpen = true"
          >
            <Download :size="12" />
            <span>{{ t('topbar.updateBadge', { version: updateInfo.latestVersion }) }}</span>
          </button>

          <button
            class="tb-btn"
            :class="{ active: isDirty }"
            :disabled="!isDirty || isSaving"
            @click="handleSave"
            :title="t('topbar.saveTooltip')"
          >
            <Save :size="13" />
            <span>{{ isSaving ? t('topbar.saving') : t('topbar.save') }}</span>
          </button>

          <button
            class="tb-btn primary"
            :disabled="isBuilding"
            @click="handleBuild"
            :title="t('topbar.buildTooltip')"
          >
            <Hammer :size="13" />
            <span>{{ isBuilding ? t('topbar.building') : t('topbar.build') }}</span>
          </button>

          <div class="run-split" @click.stop>
            <button
              class="tb-btn success run-main"
              :class="{ 'has-caret': showRunCaret }"
              :disabled="isRunning"
              @click="() => handleRunActive()"
              :title="t('topbar.runTooltip')"
            >
              <Play :size="12" />
              <span>{{ runActiveLabel }}</span>
            </button>
            <button
              v-if="showRunCaret"
              class="tb-btn success run-caret"
              :class="{ open: runMenuOpen }"
              :disabled="isRunning"
              :title="t('topbar.pickMacro')"
              @click="runMenuOpen = !runMenuOpen"
            >
              <ChevronDown :size="12" />
            </button>
            <div v-if="runMenuOpen" class="title-menu-pop run-menu-pop">
              <button
                v-for="m in runnableMacros"
                :key="m.id"
                type="button"
                class="title-menu-item"
                @click="pickAndRunMacro(m.name)"
              >
                <Check v-if="m.name === selectedSub" :size="12" />
                <span v-else class="run-menu-spacer"></span>
                <span class="run-menu-name">{{ m.name }}()</span>
                <span v-if="m.visibility === 'Private'" class="run-menu-tag">Private</span>
              </button>
            </div>
          </div>
        </div>

        <div class="win-controls" aria-label="Window Controls">
          <button type="button" class="win-ctrl-btn" :title="t('window.minimize')" @click="handleMinimize">
            <Minus :size="14" :stroke-width="1.6" />
          </button>
          <button
            type="button"
            class="win-ctrl-btn"
            :title="isMaximized ? t('window.restore') : t('window.maximize')"
            @click="handleToggleMaximize"
          >
            <Copy v-if="isMaximized" :size="12" :stroke-width="1.6" />
            <Square v-else :size="12" :stroke-width="1.6" />
          </button>
          <button type="button" class="win-ctrl-btn close" :title="t('window.close')" @click="handleCloseWindow">
            <X :size="15" :stroke-width="1.6" />
          </button>
        </div>
      </div>
    </header>

    <!-- 主体：极简活动栏 + 左侧工程树 + 中央编辑/窗体设计器 + 右侧 AI 助手 -->
    <div class="ide-body">
      <nav class="vscode-activitybar" aria-label="Activity Bar">
        <div class="vsc-act-top">
          <button
            class="vsc-act-btn"
            :class="{ active: showSidebar }"
            :title="t('activity.explorer')"
            @click="showSidebar = !showSidebar"
          >
            <Files :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: rightPanelOpen && rightPanelTab === 'outline' }"
            :title="t('activity.outline')"
            @click="toggleRightPanel('outline')"
          >
            <ListTree :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: rightPanelOpen && rightPanelTab === 'help' }"
            :title="t('activity.help')"
            @click="toggleRightPanel('help')"
          >
            <BookOpenText :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: isFormActive && formViewMode !== 'code' }"
            :title="t('activity.designer')"
            @click="focusFormDesigner"
          >
            <LayoutGrid :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: showActiveXModal }"
            :title="t('activity.activex')"
            @click="showActiveXModal = true"
          >
            <ShieldAlert :size="18" :stroke-width="1.5" />
            <span v-if="workspace.activexFindings.length > 0" class="vsc-act-badge warn">
              {{ workspace.activexFindings.length }}
            </span>
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: rightPanelOpen && rightPanelTab === 'ai' }"
            :title="t('activity.ai')"
            @click="toggleRightPanel('ai')"
          >
            <Wand2 :size="18" :stroke-width="1.5" />
          </button>
        </div>

        <div class="vsc-act-bottom">
          <button
            class="vsc-act-btn"
            :title="t('settings.tabLanguage')"
            @click="openSettingsModal('language')"
          >
            <Languages :size="17" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :title="t('activity.themeToggle', { mode: themePreferenceLabel })"
            @click="toggleTheme"
          >
            <Monitor v-if="themePreference === 'system'" :size="17" :stroke-width="1.5" />
            <Sun v-else-if="theme === 'dark'" :size="17" :stroke-width="1.5" />
            <Moon v-else :size="17" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: settingsModal.open }"
            :title="t('activity.settings')"
            @click="openSettingsModal('appearance')"
          >
            <Settings :size="17" :stroke-width="1.5" />
          </button>
        </div>
      </nav>

      <div v-show="showSidebar" class="sidebar-wrap" :style="{ width: `${sidebarWidth}px` }">
        <div class="sidebar-explorer-pane">
          <SidebarExplorer
            :workspace="workspace"
            :active-key="activeKey"
            :recent-projects="recentProjects"
            @select-component="openComponent"
            @select-special="openSpecial"
            @create-component="openCreateModal"
            @open-workspace="handleOpenWorkspace"
            @open-recent="handleOpenRecentProject"
            @remove-recent="handleRemoveRecentProject"
            @clear-recent="handleClearRecentProjects"
            @init-workspace="openInitModal"
            @unpack-package="openUnpackModal"
            @open-activex-doctor="showActiveXModal = true"
          />
        </div>
      </div>

      <div
        v-show="showSidebar"
        class="vsc-splitter-v"
        :class="{ dragging: activeSplit === 'sidebar' }"
        title="拖动调整左侧工程树宽度"
        @pointerdown="startSidebarResize"
      ></div>

      <main class="ide-center">
        <!-- 极简文件标签条 -->
        <div class="editor-header">
          <div class="editor-crumb">
            <strong>{{ activeTitle }}</strong>
            <span v-if="activeMacroBreadcrumb" class="crumb-symbol" :title="`当前宏: ${activeMacroBreadcrumb.signature}`">
              › {{ activeMacroBreadcrumb.name }}()
            </span>
            <span v-if="isDirty" class="crumb-dirty" title="有未保存更改"></span>
          </div>

          <div style="display: flex; align-items: center; gap: 6px">
            <div v-if="activeComponent?.kind === 'form'" class="seg-group">
              <button class="seg-btn" :class="{ active: formViewMode === 'design' }" @click="formViewMode = 'design'">{{ t('editor.viewDesign') }}</button>
              <button class="seg-btn" :class="{ active: formViewMode === 'split' }" @click="formViewMode = 'split'">{{ t('editor.viewSplit') }}</button>
              <button class="seg-btn" :class="{ active: formViewMode === 'code' }" @click="formViewMode = 'code'">{{ t('editor.viewCode') }}</button>
            </div>
          </div>
        </div>

        <!-- 编辑区 & 窗体设计器舞台 -->
        <div ref="stageRef" class="stage-container">
          <div
            v-show="!isFormActive || formViewMode !== 'design'"
            class="stage-pane code-workbench-pane"
            :style="isFormActive && formViewMode === 'split' ? { flex: 'none', width: `${splitRatio * 100}%` } : undefined"
          >
            <div class="monaco-pane-wrap">
              <MonacoVbaEditor
                ref="monacoRef"
                v-model="editorText"
                :language="editorLanguage"
                :theme="theme"
                :diagnostics="activeDiagnostics"
                :highlighted-range="highlightedMacroRange"
                @save="handleSave"
                @cursor-change="onEditorCursorChange"
                @selection-change="(sel) => (selectedCode = sel)"
                @hover-line="(line) => (editorHoverLine = line)"
                @scroll-metrics="(m) => (editorScroll = m)"
                @run-selection="handleRunSelection"
                @show-help="openHelp"
              />
            </div>

            <CodeMinimap
              :code="editorText"
              :theme="theme"
              :language="editorLanguage"
              :scroll-top="editorScroll.scrollTop"
              :scroll-height="editorScroll.scrollHeight"
              :viewport-height="editorScroll.viewportHeight"
              :line-height="editorScroll.lineHeight"
              :highlighted-range="highlightedMacroRange"
              :diagnostics="activeDiagnostics"
              :cursor-line="cursorPos.line"
              @scroll-to="(top) => monacoRef?.setScrollTop(top)"
              @hover-line="(line) => (editorHoverLine = line)"
            />
          </div>

          <div
            v-if="isFormActive && formViewMode === 'split' && activeFormLayout"
            class="vsc-splitter-v"
            :class="{ dragging: activeSplit === 'split' }"
            title="拖动调整代码编辑器与窗体设计器比例"
            @pointerdown="startSplitResize"
          ></div>

          <div v-if="isFormActive && formViewMode !== 'code' && activeFormLayout" class="stage-pane">
            <FormDesigner
              :layout="activeFormLayout"
              :code="editorText"
              @update:layout="onFormLayoutChange"
              @preview-native="() => handleRunActive()"
              @jump-code="jumpToEditorLine"
              @insert-event="insertEventStub"
              @modernized="onFormModernized"
            />
          </div>
        </div>

        <div
          v-show="!consoleCollapsed"
          class="vsc-splitter-h"
          :class="{ dragging: activeSplit === 'console' }"
          title="拖动调整底部控制台高度"
          @pointerdown="startConsoleResize"
        ></div>

        <!-- 底部构建与 Mac 体检控制台 -->
        <BuildOutputPanel
          :logs="logs"
          :diagnostics="workspace.diagnostics"
          :last-build="lastBuild"
          :height="consoleHeight"
          :collapsed="consoleCollapsed"
          @update:collapsed="(v) => (consoleCollapsed = v)"
          @jump-diagnostic="onJumpDiagnostic"
          @autofix-mac="handleAutofixMac"
          @clear-logs="logs = []"
          @reveal-path="revealInFileManager"
        />
      </main>

      <div
        v-if="rightPanelOpen"
        class="vsc-splitter-v"
        :class="{ dragging: activeSplit === 'right' }"
        @pointerdown="startRightPanelResize"
      ></div>

      <!-- 右侧标签侧栏：大纲 / 帮助 / AI 共用一列 -->
      <aside v-if="rightPanelOpen" class="right-panel" :style="{ width: `${rightPanelWidth}px` }">
        <div class="rp-tabs">
          <button
            type="button"
            class="rp-tab"
            :class="{ active: rightPanelTab === 'outline' }"
            @click="rightPanelTab = 'outline'"
          >
            <span>{{ t('panel.outline') }}</span>
            <span v-if="outlineSymbols.length" class="rp-count">{{ outlineSymbols.length }}</span>
          </button>
          <button
            type="button"
            class="rp-tab"
            :class="{ active: rightPanelTab === 'help' }"
            @click="rightPanelTab = 'help'"
          >
            <span>{{ t('panel.help') }}</span>
          </button>
          <button
            type="button"
            class="rp-tab"
            :class="{ active: rightPanelTab === 'ai' }"
            @click="rightPanelTab = 'ai'"
          >
            <span>{{ t('panel.ai') }}</span>
          </button>
          <button type="button" class="rp-close" :title="t('panel.close')" @click="rightPanelOpen = false">
            <X :size="13" />
          </button>
        </div>

        <div class="rp-body">
          <CodeOutlinePanel
            v-show="rightPanelTab === 'outline'"
            :symbols="outlineSymbols"
            :active-symbol-id="cursorSymbol?.id || null"
            :hovered-symbol-id="effectiveHoveredSymbol?.id || null"
            :can-run-macros="activeComponent?.kind === 'module'"
            @jump="onOutlineJump"
            @hover="(s) => (outlineHoveredSymbol = s)"
            @run-macro="handleRunOutlineMacro"
          />
          <HelpPanel
            v-show="rightPanelTab === 'help'"
            :topic="helpTopic"
            :symbols="outlineSymbols"
            :code="editorText"
            @open-url="handleOpenExternalUrl"
            @insert="insertHelpExample"
            @jump="jumpToEditorLine"
            @copied="showToast(t('help.copied'), 'success')"
          />
          <AiCopilotPanel
            v-if="aiMounted"
            v-show="rightPanelTab === 'ai'"
            embedded
            :active-name="activeTitle"
            :active-code="editorText"
            :is-form="isFormActive"
            @close="rightPanelOpen = false"
            @apply-code="onApplyAiCode"
            @apply-form="onApplyAiForm"
          />
        </div>
      </aside>
    </div>

    <!-- 极简低噪状态栏 -->
    <footer class="ide-statusbar">
      <div class="status-group">
        <span class="status-remote-pill">{{ platformInfo.os.toUpperCase() }}</span>
        <span
          class="status-item"
          :class="workspace.activexFindings.length > 0 ? 'warn' : 'ok'"
          style="cursor: pointer"
          :title="t('activity.activex')"
          @click="showActiveXModal = true"
        >
          {{ workspace.activexFindings.length > 0 ? t('status.activexCount', { count: workspace.activexFindings.length }) : t('status.activexOk') }}
        </span>
        <span
          class="status-item"
          style="cursor: pointer"
          :title="t('status.pptThemeTooltip')"
          @click="cycleRuntimeTheme"
        >
          {{ runtimeThemeLabel }}
        </span>
        <span
          class="status-item"
          :class="{ warn: workspace.diagnostics.length > 0 }"
          style="cursor: pointer"
          :title="t('status.diagnosticsTooltip')"
          @click="consoleCollapsed = false"
        >
          {{ t('status.diagnostics', { count: workspace.diagnostics.length }) }}
        </span>
      </div>
      <div class="status-group">
        <span
          class="status-item status-toggle"
          :class="{ on: !consoleCollapsed }"
          :title="t('topbar.toggleConsole')"
          @click="consoleCollapsed = !consoleCollapsed"
        >
          <PanelBottom :size="11" />
          <span>{{ t('status.output') }}</span>
        </span>
        <span v-if="!isFormActive || formViewMode !== 'design'" class="status-item">
          Ln {{ cursorPos.line }}, Col {{ cursorPos.col }}
        </span>
        <span
          class="status-item"
          style="cursor: pointer"
          :title="t('settings.tabLanguage')"
          @click="openSettingsModal('language')"
        >
          {{ activeLocaleLabel }}
        </span>
        <span
          class="status-item"
          :class="{ ok: updateInfo?.hasUpdate }"
          style="cursor: pointer"
          :title="t('status.versionTooltip')"
          @click="updateInfo?.hasUpdate ? (updateDialogOpen = true) : handleCheckForUpdates(true)"
        >
          v{{ appVersion }}
        </span>
        <span class="status-item">{{ editorLanguage.toUpperCase() }}</span>
        <span class="status-item">UTF-8</span>
      </div>
    </footer>

    <!-- 软件自动更新说明弹窗（含版本日志、进度条与跳过此版本） -->
    <UpdateDialog
      v-if="updateDialogOpen && updateInfo"
      :info="updateInfo"
      :downloading="updateDownloading"
      :download-done="updateDownloadDone"
      :progress="updateProgress"
      :error-msg="updateError"
      @later="updateDialogOpen = false"
      @skip="handleSkipUpdateVersion"
      @install="handleInstallUpdate"
      @open-release="handleOpenExternalUrl"
    />

    <!-- 偏好设置弹窗（亮/暗/系统主题、语言与语言包导入导出、自动更新） -->
    <SettingsModal
      v-if="settingsModal.open"
      :initial-tab="settingsModal.tab"
      :theme-preference="themePreference"
      :ppt-runtime-theme="pptRuntimeTheme"
      :app-version="appVersion"
      :auto-check-updates="autoCheckUpdates"
      :update-feed-url="updateFeedUrl"
      :skipped-version="skippedVersion"
      :checking-update="checkingUpdate"
      @close="settingsModal.open = false"
      @update:theme-preference="setThemePreference"
      @update:ppt-runtime-theme="setPptRuntimeTheme"
      @update:auto-check-updates="setAutoCheckUpdates"
      @update:update-feed-url="setUpdateFeedUrl"
      @export-lang-template="handleExportLangTemplate"
      @import-lang-pack-native="handleImportLangPackNative"
      @import-lang-pack-raw="handleImportLangPackRaw"
      @delete-lang-pack="handleDeleteLangPack"
      @check-updates="() => handleCheckForUpdates(true)"
      @clear-skipped-version="clearSkippedVersion"
      @preview-update-dialog="handlePreviewUpdateDialog"
    />

    <!-- ActiveX 一键重绘向导弹窗 -->
    <ActiveXDoctorModal
      v-if="showActiveXModal"
      :findings="workspace.activexFindings"
      :migrating="isMigrating"
      @close="showActiveXModal = false"
      @migrate-all="handleMigrateAllActiveX"
    />

    <!-- 旧窗体一键现代化改版弹窗 -->
    <div v-if="modernizeModal.open" class="modal-backdrop" @click.self="modernizeModal.open = false">
      <div class="modal-card" style="width: 500px">
        <div class="modal-header">
          <span>{{ t('modernize.title') }}</span>
          <button class="tb-btn icon-only" @click="modernizeModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>{{ t('modernize.scopeLabel') }}</label>
            <select v-model="modernizeModal.scope">
              <option value="all">{{ t('modernize.scopeAll', { count: formCount }) }}</option>
              <option v-if="isFormActive" value="current">{{ t('modernize.scopeCurrent', { name: activeComponent?.name || '' }) }}</option>
            </select>
          </div>
          <div class="form-field">
            <label>{{ t('modernize.themeLabel') }}</label>
            <select v-model="modernizeModal.theme">
              <option value="auto">{{ t('modernize.themeAuto') }}</option>
              <option value="light">{{ t('modernize.themeLight') }}</option>
              <option value="dark">{{ t('modernize.themeDark') }}</option>
            </select>
          </div>
          <label class="chk-line">
            <input v-model="modernizeModal.migrateActivex" type="checkbox" />
            <span>{{ t('modernize.optActivex') }}</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.convertButtons" type="checkbox" />
            <span>{{ t('modernize.optButtons') }}</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.restyleSurfaces" type="checkbox" />
            <span>{{ t('modernize.optSurfaces') }}</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.upgradeTypography" type="checkbox" />
            <span>{{ t('modernize.optFonts') }}</span>
          </label>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="modernizeModal.open = false">{{ t('modal.cancel') }}</button>
          <button class="tb-btn primary" :disabled="modernizeModal.busy" @click="confirmModernizeForms">
            {{ modernizeModal.busy ? t('modernize.busy') : t('modernize.confirm') }}
          </button>
        </div>
      </div>
    </div>

    <!-- 新建组件弹窗 -->
    <div v-if="createModal.open" class="modal-backdrop" @click.self="createModal.open = false">
      <div class="modal-card" style="width: 420px">
        <div class="modal-header">
          <span>{{ createModal.kind === 'form' ? t('modal.createTitleForm') : createModal.kind === 'class' ? t('modal.createTitleClass') : t('modal.createTitleModule') }}</span>
          <button class="tb-btn icon-only" @click="createModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>{{ t('modal.compNameLabel') }}</label>
            <input v-model="createModal.name" :placeholder="t('modal.compNamePlaceholder')" @keydown.enter="confirmCreateComponent" />
          </div>
          <div v-if="createModal.kind !== 'form'" class="form-field">
            <label>{{ t('modal.subfolderLabel') }}</label>
            <input v-model="createModal.subfolder" :placeholder="t('modal.subfolderPlaceholder')" />
          </div>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="createModal.open = false">{{ t('modal.cancel') }}</button>
          <button class="tb-btn primary" @click="confirmCreateComponent">{{ t('modal.createBtn') }}</button>
        </div>
      </div>
    </div>

    <!-- 解包 .pptm/.ppam 弹窗 -->
    <div v-if="unpackModal.open" class="modal-backdrop" @click.self="unpackModal.open = false">
      <div class="modal-card" style="width: 520px">
        <div class="modal-header">
          <span>{{ t('modal.unpackTitle') }}</span>
          <button class="tb-btn icon-only" @click="unpackModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>{{ t('modal.unpackSrcLabel') }}</label>
            <div style="display: flex; gap: 6px">
              <input v-model="unpackModal.packagePath" :placeholder="t('modal.unpackSrcPlaceholder')" style="flex: 1" />
              <button class="tb-btn" @click="browseUnpackPackage">{{ t('modal.browse') }}</button>
            </div>
          </div>
          <div class="form-field">
            <label>{{ t('modal.unpackOutLabel') }}</label>
            <div style="display: flex; gap: 6px">
              <input v-model="unpackModal.outputDir" :placeholder="t('modal.unpackOutPlaceholder')" style="flex: 1" />
              <button class="tb-btn" @click="browseUnpackOutDir">{{ t('modal.browse') }}</button>
            </div>
          </div>
          <label class="chk-line">
            <input v-model="unpackModal.autoMigrateActivex" type="checkbox" />
            <span>{{ t('modal.unpackOptActivex') }}</span>
          </label>
          <label class="chk-line">
            <input v-model="unpackModal.extractImages" type="checkbox" />
            <span>{{ t('modal.unpackOptImages') }}</span>
          </label>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="unpackModal.open = false">{{ t('modal.cancel') }}</button>
          <button class="tb-btn primary" :disabled="unpackModal.busy" @click="confirmUnpack">
            {{ unpackModal.busy ? t('modal.unpackBusy') : t('modal.unpackBtn') }}
          </button>
        </div>
      </div>
    </div>

    <!-- 新建模块化工程弹窗 -->
    <div v-if="initModal.open" class="modal-backdrop" @click.self="initModal.open = false">
      <div class="modal-card" style="width: 460px">
        <div class="modal-header">
          <span>{{ t('modal.initTitle') }}</span>
          <button class="tb-btn icon-only" @click="initModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>{{ t('modal.initNameLabel') }}</label>
            <input v-model="initModal.name" placeholder="MyShibaPlugin" />
          </div>
          <div class="form-field">
            <label>{{ t('modal.initHostLabel') }}</label>
            <select v-model="initModal.host">
              <option value="powerpoint">PowerPoint (.pptm / .ppam)</option>
              <option value="excel">Excel (.xlsm / .xlam)</option>
              <option value="word">Word (.docm)</option>
            </select>
          </div>
          <div class="form-field">
            <label>{{ t('modal.initDirLabel') }}</label>
            <div style="display: flex; gap: 6px">
              <input v-model="initModal.dir" :placeholder="t('modal.initDirPlaceholder')" style="flex: 1" />
              <button class="tb-btn" @click="browseInitDir">{{ t('modal.browse') }}</button>
            </div>
          </div>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="initModal.open = false">{{ t('modal.cancel') }}</button>
          <button class="tb-btn primary" @click="confirmInitWorkspace">{{ t('modal.initBtn') }}</button>
        </div>
      </div>
    </div>

    <!-- Toast 提示 -->
    <div v-if="toast" class="toast-bar" :class="toast.type">{{ toast.message }}</div>
  </div>
</template>

<script setup lang="ts">
import { computed, onMounted, reactive, ref, watch } from 'vue'
import {
  BookOpen,
  BookOpenText,
  Check,
  ChevronDown,
  Copy,
  Download,
  Files,
  FolderOpen,
  FolderPlus,
  Hammer,
  History,
  Languages,
  LayoutGrid,
  ListTree,
  Minus,
  Monitor,
  Moon,
  PackageOpen,
  PanelBottom,
  Play,
  RefreshCw,
  Save,
  Settings,
  ShieldAlert,
  Sparkles,
  Square,
  Sun,
  Wand2,
  X,
} from 'lucide-vue-next'
import type {
  BuildReport,
  ComponentKind,
  DiagnosticItem,
  DownloadProgressEvent,
  HostApp,
  ModernizeReport,
  PlatformInfo,
  ThemePreference,
  UpdateCheckResult,
  UserFormLayout,
  VbaComponent,
  WorkspaceState,
} from './types/ide'
import * as api from './api/bridge'
import shibaLogoUrl from './assets/shibavba-logo.png'
import SidebarExplorer from './components/SidebarExplorer.vue'
import CodeOutlinePanel from './components/CodeOutlinePanel.vue'
import CodeMinimap from './components/CodeMinimap.vue'
import MonacoVbaEditor, { type HighlightRange, type ScrollMetrics, type SelectionInfo } from './components/MonacoVbaEditor.vue'
import FormDesigner from './components/FormDesigner.vue'
import ActiveXDoctorModal from './components/ActiveXDoctorModal.vue'
import BuildOutputPanel, { type LogEntry } from './components/BuildOutputPanel.vue'
import AiCopilotPanel from './components/AiCopilotPanel.vue'
import HelpPanel from './components/HelpPanel.vue'
import { setVbaHelpHost } from './help/vbaHelpProviders'
import UpdateDialog from './components/UpdateDialog.vue'
import SettingsModal from './components/SettingsModal.vue'
import { findSymbolAtLine, parseVbaOutline, type VbaOutlineSymbol } from './utils/vbaOutline'
import {
  buildLanguagePackTemplate,
  computePackCoverage,
  hydrateCustomPacks,
  parseLanguagePackClient,
  removeCustomPackLocal,
  upsertCustomPack,
  useI18n,
} from './i18n'
import {
  clearRecentProjects,
  formatShortProjectPath,
  loadRecentProjects,
  normalizeProjectPathKey,
  recordRecentProject,
  removeRecentProject,
  type RecentProjectEntry,
} from './utils/recentProjects'

const recentProjects = ref<RecentProjectEntry[]>(loadRecentProjects())

const { t, locale, availableLocales, setLocale } = useI18n()

const systemPrefersDark = ref<boolean>(
  typeof window !== 'undefined' && window.matchMedia
    ? window.matchMedia('(prefers-color-scheme: dark)').matches
    : true
)
const savedThemePref = localStorage.getItem('shiba_theme_pref') || localStorage.getItem('shiba_theme')
const themePreference = ref<ThemePreference>(
  savedThemePref === 'light' || savedThemePref === 'dark' || savedThemePref === 'system'
    ? savedThemePref
    : 'dark'
)
const theme = computed<'dark' | 'light'>(() =>
  themePreference.value === 'system'
    ? systemPrefersDark.value
      ? 'dark'
      : 'light'
    : themePreference.value
)
const themePreferenceLabel = computed(() => {
  if (themePreference.value === 'system') return t('settings.themeSystem')
  return themePreference.value === 'light' ? t('settings.themeLight') : t('settings.themeDark')
})

watch(
  theme,
  (val) => {
    document.documentElement.setAttribute('data-theme', val)
  },
  { immediate: true }
)

const appVersion = ref('0.1.0')
const autoCheckUpdates = ref(localStorage.getItem('shiba_auto_update') !== 'false')
const updateFeedUrl = ref(localStorage.getItem('shiba_update_feed') || '')
const skippedVersion = ref(localStorage.getItem('shiba_skipped_version') || '')
const checkingUpdate = ref(false)
const updateInfo = ref<UpdateCheckResult | null>(null)
const updateDialogOpen = ref(false)
const updateDownloading = ref(false)
const updateDownloadDone = ref(false)
const updateError = ref('')
const updateProgress = ref<DownloadProgressEvent>({ downloaded: 0, total: null, percent: 0 })

const settingsModal = reactive<{ open: boolean; tab: 'appearance' | 'language' | 'updates' | 'editor' }>({
  open: false,
  tab: 'appearance',
})

const activeLocaleLabel = computed(() => {
  const found = availableLocales.value.find((item) => item.code === locale.value)
  return found ? found.nativeName : locale.value
})

const pptRuntimeTheme = computed<'auto' | 'light' | 'dark'>(() => {
  const m = (workspace.value.manifest.shibaRuntime?.theme || 'auto').toLowerCase()
  return m === 'dark' || m === 'light' ? m : 'auto'
})
const workspace = ref<WorkspaceState>(api.createDemoWorkspace())
const platformInfo = ref<PlatformInfo>({
  os: 'windows',
  arch: 'x86_64',
  canRunNativeOffice: true,
  runnerDescription: '就绪',
})

const activeKey = ref('comp:frm_ShibaStudio')
const activeComponentName = ref<string | null>('frm_ShibaStudio')
const activeSpecial = ref<'manifest' | 'ribbon' | null>(null)
const formViewMode = ref<'code' | 'split' | 'design'>('design')
const selectedSub = ref('')

const editorText = ref('')
const savedEditorText = ref('')
const activeFormLayout = ref<UserFormLayout | null>(null)
const layoutDirty = ref(false)
/** 当前窗体布局的磁盘版本，放弃修改时用来还原内存中的镜像 */
let savedFormLayout: UserFormLayout | null = null
const cursorPos = ref({ line: 1, col: 1 })
const editorHoverLine = ref<number | null>(null)
const outlineHoveredSymbol = ref<VbaOutlineSymbol | null>(null)
const selectedCode = ref<SelectionInfo>({ text: '', startLine: 1, endLine: 1 })
const editorScroll = ref<ScrollMetrics>({ scrollTop: 0, scrollHeight: 400, viewportHeight: 400, lineHeight: 20 })
const monacoRef = ref<InstanceType<typeof MonacoVbaEditor> | null>(null)

const isSaving = ref(false)
const isBuilding = ref(false)
const isRunning = ref(false)
const isMigrating = ref(false)
const showActiveXModal = ref(false)
const showSidebar = ref(true)
const projectMenuOpen = ref(false)
const runMenuOpen = ref(false)
const isMaximized = ref(false)
const stageRef = ref<HTMLElement | null>(null)

// 可拖拽面板尺寸（持久化到 localStorage）
const sidebarWidth = ref<number>(Number(localStorage.getItem('shiba_sidebar_w')) || 222)
const splitRatio = ref<number>(Number(localStorage.getItem('shiba_split_ratio')) || 0.48)
const consoleHeight = ref<number>(Number(localStorage.getItem('shiba_console_h')) || 156)
const consoleCollapsed = ref(true)
const activeSplit = ref<'sidebar' | 'right' | 'split' | 'console' | null>(null)

// 右侧标签侧栏（大纲 / 帮助 / AI）
type RightPanelTab = 'outline' | 'help' | 'ai'
const savedRightTab = localStorage.getItem('shiba_right_tab')
const rightPanelOpen = ref(localStorage.getItem('shiba_right_open') !== 'false')
const rightPanelTab = ref<RightPanelTab>(
  savedRightTab === 'help' || savedRightTab === 'ai' ? savedRightTab : 'outline'
)
const rightPanelWidth = ref<number>(Number(localStorage.getItem('shiba_right_w')) || 264)
// AI 面板首次打开后才挂载，之后切换标签保留对话
const aiMounted = ref(rightPanelOpen.value && rightPanelTab.value === 'ai')
watch([rightPanelOpen, rightPanelTab], ([open, tab]) => {
  localStorage.setItem('shiba_right_open', String(open))
  localStorage.setItem('shiba_right_tab', tab)
  if (open && tab === 'ai') aiMounted.value = true
})

function toggleRightPanel(tab: RightPanelTab) {
  if (rightPanelOpen.value && rightPanelTab.value === tab) {
    rightPanelOpen.value = false
  } else {
    rightPanelTab.value = tab
    rightPanelOpen.value = true
  }
}

// F1 / 悬停链接 → 右侧帮助面板
const helpTopic = ref<{ word: string | null; nonce: number } | null>(null)
let helpNonce = 0
function openHelp(word: string | null) {
  helpTopic.value = { word, nonce: ++helpNonce }
  rightPanelTab.value = 'help'
  rightPanelOpen.value = true
}

function insertHelpExample(text: string) {
  if (editorLanguage.value !== 'vba') return
  if (formViewMode.value === 'design') formViewMode.value = 'split'
  window.setTimeout(() => monacoRef.value?.insertText(text), 60)
}

function closeFloatingMenus() {
  projectMenuOpen.value = false
  runMenuOpen.value = false
}

function runMenuAction(fn: () => void) {
  projectMenuOpen.value = false
  fn()
}

async function handleMinimize() {
  await api.windowMinimize()
}

async function handleToggleMaximize() {
  isMaximized.value = await api.windowToggleMaximize()
}

async function handleCloseWindow() {
  await api.windowClose()
}

let closePromptOpen = false
/** 关闭窗口前（自绘按钮、Alt+F4、任务栏）询问未保存内容；返回是否允许关闭 */
async function confirmCloseWindow(): Promise<boolean> {
  if (closePromptOpen) return false
  if (pendingSave) await pendingSave
  if (!isDirty.value) return true
  closePromptOpen = true
  try {
    const choice = await api.askSaveChanges(t('unsaved.closePrompt', { name: activeTitle.value }))
    if (choice === 'cancel') return false
    return choice === 'discard' || (await saveAll())
  } finally {
    closePromptOpen = false
  }
}

function bindDrag(
  kind: 'sidebar' | 'right' | 'split' | 'console',
  axis: 'col' | 'row',
  onMove: (ev: PointerEvent) => void,
  onDone: () => void
) {
  activeSplit.value = kind
  const cls = axis === 'col' ? 'is-resizing-col' : 'is-resizing-row'
  document.body.classList.add(cls)
  const handleUp = () => {
    activeSplit.value = null
    document.body.classList.remove(cls)
    onDone()
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', handleUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', handleUp)
}

function startSidebarResize(e: PointerEvent) {
  e.preventDefault()
  const startX = e.clientX
  const startW = sidebarWidth.value
  bindDrag(
    'sidebar',
    'col',
    (ev) => {
      sidebarWidth.value = Math.max(170, Math.min(480, Math.round(startW + (ev.clientX - startX))))
    },
    () => localStorage.setItem('shiba_sidebar_w', String(sidebarWidth.value))
  )
}

function startSplitResize(e: PointerEvent) {
  e.preventDefault()
  const rect = stageRef.value?.getBoundingClientRect()
  if (!rect || rect.width <= 0) return
  bindDrag(
    'split',
    'col',
    (ev) => {
      const ratio = (ev.clientX - rect.left) / rect.width
      splitRatio.value = Math.max(0.2, Math.min(0.78, Number(ratio.toFixed(4))))
    },
    () => localStorage.setItem('shiba_split_ratio', String(splitRatio.value))
  )
}

function startConsoleResize(e: PointerEvent) {
  e.preventDefault()
  const startY = e.clientY
  const startH = consoleHeight.value
  bindDrag(
    'console',
    'row',
    (ev) => {
      consoleHeight.value = Math.max(85, Math.min(540, Math.round(startH - (ev.clientY - startY))))
    },
    () => localStorage.setItem('shiba_console_h', String(consoleHeight.value))
  )
}

function startRightPanelResize(e: PointerEvent) {
  e.preventDefault()
  const startX = e.clientX
  const startW = rightPanelWidth.value
  bindDrag(
    'right',
    'col',
    (ev) => {
      rightPanelWidth.value = Math.max(200, Math.min(560, Math.round(startW - (ev.clientX - startX))))
    },
    () => localStorage.setItem('shiba_right_w', String(rightPanelWidth.value))
  )
}

async function focusFormDesigner() {
  if (!isFormActive.value) {
    const firstForm = workspace.value.components.find((c) => c.kind === 'form')
    if (firstForm && !(await openComponent(firstForm))) return
  }
  formViewMode.value = formViewMode.value === 'design' ? 'split' : 'design'
}

const logs = ref<LogEntry[]>([])
const lastBuild = ref<BuildReport | null>(null)
const toast = ref<{ message: string; type: 'info' | 'success' | 'error' } | null>(null)

const createModal = reactive<{ open: boolean; kind: ComponentKind; name: string; subfolder: string }>({
  open: false,
  kind: 'form',
  name: '',
  subfolder: '',
})

const unpackModal = reactive({
  open: false,
  packagePath: '',
  outputDir: '',
  autoMigrateActivex: true,
  extractImages: true,
  busy: false,
})

const initModal = reactive<{ open: boolean; name: string; host: HostApp; dir: string }>({
  open: false,
  name: 'MyShibaPlugin',
  host: 'powerpoint',
  dir: '',
})

const modernizeModal = reactive<{
  open: boolean
  scope: 'all' | 'current'
  theme: 'auto' | 'light' | 'dark'
  migrateActivex: boolean
  convertButtons: boolean
  restyleSurfaces: boolean
  upgradeTypography: boolean
  busy: boolean
}>({
  open: false,
  scope: 'all',
  theme: 'auto',
  migrateActivex: true,
  convertButtons: true,
  restyleSurfaces: true,
  upgradeTypography: true,
  busy: false,
})

const formCount = computed(() => workspace.value.components.filter((c) => c.kind === 'form').length)

const runtimeThemeLabel = computed(() => {
  const m = (workspace.value.manifest.shibaRuntime?.theme || 'auto').toLowerCase()
  if (m === 'dark') return t('status.pptThemeDark')
  if (m === 'light') return t('status.pptThemeLight')
  return t('status.pptThemeAuto')
})

const activeComponent = computed<VbaComponent | null>(() => {
  if (!activeComponentName.value) return null
  return workspace.value.components.find((c) => c.name === activeComponentName.value) || null
})

const isFormActive = computed(() => activeComponent.value?.kind === 'form')
const isDirty = computed(() => editorText.value !== savedEditorText.value || layoutDirty.value)

const activeTitle = computed(() => {
  if (activeSpecial.value === 'manifest') return 'shiba.project.json'
  if (activeSpecial.value === 'ribbon') return 'customUI14.xml'
  return activeComponent.value?.name || '未选择文件'
})

const activeKindLabel = computed(() => {
  if (activeSpecial.value === 'manifest') return '工程配置'
  if (activeSpecial.value === 'ribbon') return 'RibbonX'
  const k = activeComponent.value?.kind
  if (k === 'form') return '窗体'
  if (k === 'class') return '类模块'
  return '标准模块'
})

const activeRelPath = computed(() => {
  if (activeSpecial.value === 'manifest') return 'shiba.project.json'
  if (activeSpecial.value === 'ribbon') return workspace.value.manifest.ribbon?.xml || 'ribbon/customUI14.xml'
  return activeComponent.value?.relativePath || ''
})

const editorLanguage = computed(() => {
  if (activeSpecial.value === 'manifest') return 'json'
  if (activeSpecial.value === 'ribbon') return 'xml'
  return 'vba'
})

// 代码大纲节点解析 + 鼠标/光标自动宏高亮
const outlineSymbols = computed<VbaOutlineSymbol[]>(() => {
  if (editorLanguage.value !== 'vba') return []
  return parseVbaOutline(editorText.value)
})

const runnableMacros = computed(() =>
  outlineSymbols.value.filter((s) => s.isDirectlyRunnable)
)

const cursorSymbol = computed(() => findSymbolAtLine(outlineSymbols.value, cursorPos.value.line))

const editorHoveredSymbol = computed(() => findSymbolAtLine(outlineSymbols.value, editorHoverLine.value))

const effectiveHoveredSymbol = computed(() => outlineHoveredSymbol.value || editorHoveredSymbol.value)

const highlightedMacroRange = computed<HighlightRange | null>(() => {
  if (editorLanguage.value !== 'vba') return null
  const hov = effectiveHoveredSymbol.value
  if (hov && hov.isMacro) {
    return { startLine: hov.startLine, endLine: hov.endLine, isHover: true }
  }
  const cur = cursorSymbol.value
  if (cur && cur.isMacro) {
    return { startLine: cur.startLine, endLine: cur.endLine, isHover: false }
  }
  return null
})

const activeMacroBreadcrumb = computed(() => {
  const hov = effectiveHoveredSymbol.value
  if (hov && hov.isMacro) return hov
  const cur = cursorSymbol.value
  if (cur && cur.isMacro) return cur
  return null
})

const showRunCaret = computed(
  () => activeComponent.value?.kind === 'module' && runnableMacros.value.length > 1
)

function pickAndRunMacro(name: string) {
  selectedSub.value = name
  runMenuOpen.value = false
  handleRunActive(name)
}

const runActiveLabel = computed(() => {
  if (isRunning.value) return t('topbar.running')
  if (activeComponent.value?.kind === 'form') return t('topbar.runForm')
  if (activeComponent.value?.kind === 'module') {
    const cur = cursorSymbol.value
    const targetSub =
      cur && cur.isDirectlyRunnable ? cur.name : selectedSub.value || runnableMacros.value[0]?.name
    if (targetSub) return `${t('topbar.runMacro')} ${targetSub}`
  }
  return t('topbar.runMacro')
})

function onEditorCursorChange(pos: { line: number; col: number }) {
  cursorPos.value = pos
  // Auto-sync selectedSub when cursor moves into a runnable macro inside a standard module
  if (activeComponent.value?.kind === 'module') {
    const sym = findSymbolAtLine(outlineSymbols.value, pos.line)
    if (sym && sym.isDirectlyRunnable) {
      selectedSub.value = sym.name
    }
  }
}

function onOutlineJump(sym: VbaOutlineSymbol) {
  if (activeComponent.value?.kind === 'module' && sym.isDirectlyRunnable) {
    selectedSub.value = sym.name
  }
  jumpToEditorLine(sym.startLine)
}

const activeDiagnostics = computed(() => {
  if (!activeComponent.value) return []
  return workspace.value.diagnostics.filter(
    (d) => d.component.toLowerCase() === activeComponent.value!.name.toLowerCase()
  )
})

function log(text: string, level: LogEntry['level'] = 'info') {
  const now = new Date()
  const time = now.toTimeString().slice(0, 8)
  logs.value.push({ time, level, text })
}

let toastTimer: number | undefined
function showToast(message: string, type: 'info' | 'success' | 'error' = 'info') {
  toast.value = { message, type }
  window.clearTimeout(toastTimer)
  toastTimer = window.setTimeout(() => {
    toast.value = null
  }, 3200)
}

function setThemePreference(pref: ThemePreference) {
  themePreference.value = pref
  localStorage.setItem('shiba_theme_pref', pref)
  localStorage.setItem('shiba_theme', theme.value)
  document.documentElement.setAttribute('data-theme', theme.value)
  showToast(t('toast.themeChanged', { mode: themePreferenceLabel.value }), 'info')
}

function toggleTheme() {
  const next: ThemePreference =
    themePreference.value === 'dark' ? 'light' : themePreference.value === 'light' ? 'system' : 'dark'
  setThemePreference(next)
}

function openSettingsModal(tab: 'appearance' | 'language' | 'updates' | 'editor' = 'appearance') {
  settingsModal.tab = tab
  settingsModal.open = true
}

async function setPptRuntimeTheme(next: 'auto' | 'light' | 'dark') {
  try {
    await api.setWorkspaceRuntimeTheme(workspace.value.rootDir, next)
    if (!workspace.value.manifest.shibaRuntime) {
      workspace.value.manifest.shibaRuntime = {
        theme: next,
        flatUI: true,
        macCompat: true,
        treeShake: true,
        convertCommandButtons: false,
      }
    } else {
      workspace.value.manifest.shibaRuntime.theme = next
    }
    showToast(runtimeThemeLabel.value, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function setAutoCheckUpdates(enabled: boolean) {
  autoCheckUpdates.value = enabled
  localStorage.setItem('shiba_auto_update', String(enabled))
}

function setUpdateFeedUrl(url: string) {
  updateFeedUrl.value = url
  localStorage.setItem('shiba_update_feed', url.trim())
}

function clearSkippedVersion() {
  skippedVersion.value = ''
  localStorage.removeItem('shiba_skipped_version')
}

async function handleCheckForUpdates(force = false) {
  if (checkingUpdate.value) return
  checkingUpdate.value = true
  updateError.value = ''
  try {
    const res = await api.checkForUpdates(
      updateFeedUrl.value.trim() || null,
      skippedVersion.value || null,
      force
    )
    appVersion.value = res.currentVersion || appVersion.value
    updateInfo.value = res
    if (res.shouldPrompt) {
      updateDownloading.value = false
      updateDownloadDone.value = false
      updateProgress.value = { downloaded: 0, total: res.assetSize || null, percent: 0 }
      updateDialogOpen.value = true
    } else if (force) {
      if (res.noReleasesYet) {
        showToast(t('toast.noReleasesYet', { ver: res.currentVersion }), 'info')
      } else if (!res.hasUpdate) {
        showToast(t('toast.upToDate', { ver: res.currentVersion }), 'success')
      } else {
        updateDialogOpen.value = true
      }
    }
  } catch (err) {
    if (force) {
      log(String(err), 'warn')
      showToast(String(err), 'error')
    }
  } finally {
    checkingUpdate.value = false
  }
}

function handleSkipUpdateVersion(ver: string) {
  skippedVersion.value = ver
  localStorage.setItem('shiba_skipped_version', ver)
  updateDialogOpen.value = false
  showToast(t('toast.updateSkipped', { ver }), 'info')
}

async function handleInstallUpdate(info: UpdateCheckResult) {
  if (!info.downloadUrl || updateDownloading.value) return
  // The installer may close the app
  if (!(await ensureSaved())) return
  updateDownloading.value = true
  updateDownloadDone.value = false
  updateError.value = ''
  updateProgress.value = { downloaded: 0, total: info.assetSize || null, percent: 0 }
  try {
    const savedPath = await api.downloadAndInstallUpdate(info.downloadUrl, info.assetName || null)
    updateDownloadDone.value = true
    log(`Update package downloaded and launched: ${savedPath}`, 'success')
  } catch (err) {
    updateError.value = String(err)
    showToast(String(err), 'error')
  } finally {
    updateDownloading.value = false
  }
}

async function handleOpenExternalUrl(url: string) {
  try {
    await api.openExternalUrl(url)
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function handlePreviewUpdateDialog() {
  settingsModal.open = false
  updateDownloading.value = false
  updateDownloadDone.value = false
  updateError.value = ''
  updateProgress.value = { downloaded: 0, total: 7960000, percent: 0 }
  const isZh = locale.value.toLowerCase().startsWith('zh')
  updateInfo.value = {
    currentVersion: appVersion.value,
    latestVersion: '0.2.0',
    hasUpdate: true,
    isSkipped: false,
    shouldPrompt: true,
    releaseName: 'ShibaVBA Studio v0.2.0',
    releaseNotes: isZh
      ? '## 新增特性\n- 支持 **自动检查 GitHub Releases 更新**，弹出更新说明弹窗并允许「跳过此版本」\n- 完整 **简体中文 / English** 双语界面，并支持导出 JSON 模板翻译后导入自定义语言包\n- 全面优化 **亮色 / 暗色 / 跟随系统** 主题切换\n\n## 优化与修复\n- 全量 19 类 VBA 控件支持跟随 PowerPoint 亮暗色自动切换\n- 纯自绘扁平 `ShibaListView` 彻底移除原生 Win95 滚动条'
      : '## Highlights\n- **Auto-Update via GitHub Releases** with formatted release notes, real-time download progress, and **Skip This Version**\n- Complete **English & Simplified Chinese** localization + **Export / Translate / Import custom JSON language packs**\n- Polished **Dark / Light / Follow System** IDE theme switcher\n\n## Improvements\n- All 19 VBA UserForm controls auto-adapt to PowerPoint Light/Dark themes\n- Pure self-drawn flat `ShibaListView` with zero legacy Win95 scrollbars',
    publishedAt: new Date().toISOString(),
    htmlUrl: 'https://github.com/Wonvy/ShibaVbaStudio/releases',
    downloadUrl: null,
    assetName: 'ShibaVBA_Studio_0.2.0_x64-setup.exe',
    assetSize: 7960000,
    noReleasesYet: false,
  }
  updateDialogOpen.value = true
}

async function handleExportLangTemplate(base: 'zh-CN' | 'en-US') {
  const fileName = `shibavba-lang-template-${base}.json`
  const content = buildLanguagePackTemplate(base)
  try {
    if (api.isTauriEnv()) {
      const dst = await api.saveJsonFileDialog(fileName, t('settings.langExportZh'))
      if (!dst) return
      await api.exportTextFile(dst, content)
      showToast(t('toast.langExported', { name: dst }), 'success')
      log(`Exported language pack template -> ${dst}`, 'success')
    } else {
      const blob = new Blob([content], { type: 'application/json;charset=utf-8' })
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = fileName
      a.click()
      URL.revokeObjectURL(url)
      showToast(t('toast.langExported', { name: fileName }), 'success')
    }
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleImportLangPackNative() {
  try {
    const filePath = await api.pickJsonFile(t('settings.langImport'))
    if (!filePath) return
    const pack = await api.importLanguagePackFile(filePath)
    upsertCustomPack(pack)
    setLocale(pack.meta.code)
    const cov = computePackCoverage(pack.messages)
    showToast(
      t('toast.langImported', { name: pack.meta.nativeName || pack.meta.name, pct: cov.coverage }),
      'success'
    )
    log(`Imported custom language pack [${pack.meta.code}] (${cov.coverage}%)`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleImportLangPackRaw(rawJson: string, fallbackCode: string) {
  try {
    const pack = api.isTauriEnv()
      ? await api.saveLanguagePackRaw(rawJson, fallbackCode)
      : parseLanguagePackClient(rawJson, fallbackCode)
    upsertCustomPack(pack)
    setLocale(pack.meta.code)
    const cov = computePackCoverage(pack.messages)
    showToast(
      t('toast.langImported', { name: pack.meta.nativeName || pack.meta.name, pct: cov.coverage }),
      'success'
    )
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleDeleteLangPack(code: string, name: string) {
  try {
    await api.deleteLanguagePack(code)
    removeCustomPackLocal(code)
    showToast(t('toast.langDeleted', { name }), 'info')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function selectComponent(comp: VbaComponent) {
  activeSpecial.value = null
  activeComponentName.value = comp.name
  activeKey.value = `comp:${comp.name}`
  editorText.value = comp.code || ''
  savedEditorText.value = comp.code || ''
  activeFormLayout.value = comp.formLayout ? JSON.parse(JSON.stringify(comp.formLayout)) : null
  savedFormLayout = comp.formLayout ? JSON.parse(JSON.stringify(comp.formLayout)) : null
  layoutDirty.value = false
  selectedCode.value = { text: '', startLine: 1, endLine: 1 }
  editorHoverLine.value = null
  outlineHoveredSymbol.value = null
  if (comp.kind === 'module') {
    const parsed = parseVbaOutline(comp.code || '').filter((s) => s.isDirectlyRunnable)
    selectedSub.value = parsed[0]?.name || comp.subs[0] || ''
  } else {
    selectedSub.value = ''
  }
}

function selectSpecial(kind: 'manifest' | 'ribbon') {
  activeComponentName.value = null
  activeSpecial.value = kind
  activeKey.value = `meta:${kind}`
  activeFormLayout.value = null
  layoutDirty.value = false
  if (kind === 'manifest') {
    const json = JSON.stringify(workspace.value.manifest, null, 2) + '\n'
    editorText.value = json
    savedEditorText.value = json
  } else {
    const xml = workspace.value.customUiXml || ''
    editorText.value = xml
    savedEditorText.value = xml
  }
}

function onFormLayoutChange(next: UserFormLayout) {
  activeFormLayout.value = next
  layoutDirty.value = true
  // Mirror in local component state immediately
  const comp = workspace.value.components.find((c) => c.name === next.name)
  if (comp) comp.formLayout = JSON.parse(JSON.stringify(next))
}

let pendingSave: Promise<boolean> | null = null

/** 保存当前文件，返回是否成功；保存进行中时等待同一次保存 */
function handleSave(): Promise<boolean> {
  if (!pendingSave) {
    pendingSave = saveActive().finally(() => {
      pendingSave = null
    })
  }
  return pendingSave
}

/** 保存全部未保存内容（含保存期间新输入的内容）；仍有未保存内容时返回 false */
async function saveAll(): Promise<boolean> {
  for (let i = 0; i < 3 && isDirty.value; i++) {
    if (!(await handleSave())) return false
  }
  return !isDirty.value
}

/** 在替换编辑器内容前调用：先自动保存，失败时由用户决定是否放弃修改 */
async function ensureSaved(): Promise<boolean> {
  if (await saveAll()) return true
  if (!(await api.confirmDialog(t('unsaved.discardAfterFailure', { name: activeTitle.value })))) return false
  discardUnsaved()
  return true
}

function discardUnsaved() {
  if (layoutDirty.value && activeComponent.value) {
    activeComponent.value.formLayout = savedFormLayout
  }
  editorText.value = savedEditorText.value
  layoutDirty.value = false
}

/** 用户切换文件的统一入口；返回 false 表示仍停留在原文件 */
async function openComponent(comp: VbaComponent): Promise<boolean> {
  if (activeComponent.value === comp) return true
  if (!(await ensureSaved())) return false
  selectComponent(comp)
  return true
}

async function openSpecial(kind: 'manifest' | 'ribbon') {
  if (activeSpecial.value === kind) return
  if (!(await ensureSaved())) return
  selectSpecial(kind)
}

async function saveActive(): Promise<boolean> {
  isSaving.value = true
  // 保存期间用户可能继续输入，只把真正写入磁盘的内容标记为已保存
  const text = editorText.value
  try {
    if (activeSpecial.value === 'manifest') {
      const parsed = JSON.parse(text)
      await api.saveWorkspaceCode(workspace.value.rootDir, 'shiba.project.json', text)
      workspace.value.manifest = parsed
      savedEditorText.value = text
      showToast('已保存 shiba.project.json', 'success')
    } else if (activeSpecial.value === 'ribbon') {
      await api.saveCustomUiXml(workspace.value.rootDir, text)
      workspace.value.customUiXml = text
      savedEditorText.value = text
      showToast('已保存 customUI14.xml', 'success')
    } else if (activeComponent.value) {
      const comp = activeComponent.value
      if (comp.relativePath) {
        const newDiags = await api.saveWorkspaceCode(workspace.value.rootDir, comp.relativePath, text)
        comp.code = text
        savedEditorText.value = text
        // Refresh diagnostics for this component
        workspace.value.diagnostics = [
          ...workspace.value.diagnostics.filter((d) => d.component.toLowerCase() !== comp.name.toLowerCase()),
          ...newDiags,
        ]
      }
      if (comp.kind === 'form' && activeFormLayout.value) {
        const layout = activeFormLayout.value
        await api.saveWorkspaceFormLayout(workspace.value.rootDir, comp.name, layout)
        savedFormLayout = JSON.parse(JSON.stringify(layout))
        if (activeFormLayout.value === layout) layoutDirty.value = false
      }
      log(`已保存 ${comp.relativePath || comp.name}（UTF-8 模块化小文件）`, 'success')
      showToast(`已保存 ${comp.name}`, 'success')
    }
    return true
  } catch (err) {
    log(`保存失败: ${String(err)}`, 'error')
    showToast(`保存失败: ${String(err)}`, 'error')
    return false
  } finally {
    isSaving.value = false
  }
}

async function refreshWorkspace(keepSelection = true) {
  if (!api.isTauriEnv()) return
  const prevName = activeComponentName.value
  const ws = await api.loadWorkspace(workspace.value.rootDir)
  workspace.value = ws
  if (keepSelection && prevName) {
    const found = ws.components.find((c) => c.name === prevName)
    if (found) {
      selectComponent(found)
      return
    }
  }
  const firstForm = ws.components.find((c) => c.kind === 'form') || ws.components[0]
  if (firstForm) selectComponent(firstForm)
}

function isCurrentWorkspace(dir: string): boolean {
  return normalizeProjectPathKey(dir) === normalizeProjectPathKey(workspace.value.rootDir)
}

function activateLoadedWorkspace(ws: WorkspaceState, shouldRecord = true) {
  workspace.value = ws
  layoutDirty.value = false
  if (shouldRecord) {
    recentProjects.value = recordRecentProject(ws)
  }
  const first = ws.components.find((c) => c.kind === 'form') || ws.components[0]
  if (first) selectComponent(first)
}

async function handleOpenWorkspace() {
  const dir = await api.pickFolder('选择包含 shiba.project.json 的模块化 VBA 工程目录')
  if (!dir) return
  if (!(await ensureSaved())) return
  try {
    const ws = await api.loadWorkspace(dir)
    activateLoadedWorkspace(ws)
    log(`已打开模块化工程: ${dir} (${ws.components.length} 个组件，${ws.activexFindings.length} 个 ActiveX)`, 'success')
    showToast(`已加载工程 ${ws.manifest.name}`, 'success')
  } catch (err) {
    log(`打开工程失败: ${String(err)}`, 'error')
    showToast(String(err), 'error')
  }
}

async function handleOpenRecentProject(rootDir: string) {
  if (isCurrentWorkspace(rootDir)) return
  if (!(await ensureSaved())) return
  try {
    const ws = await api.loadWorkspace(rootDir)
    activateLoadedWorkspace(ws)
    log(`已切换至最近项目: ${ws.manifest.name} (${rootDir})`, 'success')
    showToast(`已打开 ${ws.manifest.name}`, 'success')
  } catch (err) {
    recentProjects.value = removeRecentProject(rootDir)
    log(`最近项目目录不存在或无法打开，已从列表移除: ${rootDir} (${String(err)})`, 'warn')
    showToast(`目录已失效，已移除: ${rootDir}`, 'error')
  }
}

async function handleOpenOfficialShowcase() {
  if (!(await ensureSaved())) return
  try {
    const officialWs = await api.openOrInitOfficialShowcase()
    activateLoadedWorkspace(officialWs)
    log(`已打开官方示例工程: ${officialWs.rootDir}`, 'success')
    showToast(`已打开 ${officialWs.manifest.name}`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function handleRemoveRecentProject(rootDir: string) {
  recentProjects.value = removeRecentProject(rootDir)
}

function handleClearRecentProjects() {
  recentProjects.value = clearRecentProjects()
}

function openCreateModal(kind: ComponentKind) {
  createModal.kind = kind
  createModal.name = kind === 'form' ? 'frm_NewDialog' : kind === 'class' ? 'cls_Helper' : 'mod_NewModule'
  createModal.subfolder = ''
  createModal.open = true
}

async function confirmCreateComponent() {
  const name = createModal.name.trim()
  if (!name) return
  if (!(await ensureSaved())) return
  try {
    const rel = await api.createWorkspaceComponent(
      workspace.value.rootDir,
      name,
      createModal.kind,
      createModal.subfolder
    )
    createModal.open = false
    if (api.isTauriEnv()) {
      await refreshWorkspace(false)
      const created = workspace.value.components.find((c) => c.name === name)
      if (created) selectComponent(created)
    } else {
      const comp: VbaComponent = {
        name,
        streamName: name,
        kind: createModal.kind,
        relativePath: rel,
        code: 'Option Explicit\n',
        subs: [],
        formLayout:
          createModal.kind === 'form'
            ? {
                name,
                caption: name,
                width: 360,
                height: 240,
                backColor: '#F4F4F6',
                foreColor: '#27272A',
                fontName: 'Microsoft YaHei UI',
                fontSize: 9,
                source: 'source',
                controls: [],
              }
            : null,
      }
      workspace.value.components.push(comp)
      selectComponent(comp)
    }
    log(`已新建组件 ${name} -> ${rel}`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function openUnpackModal() {
  unpackModal.open = true
}
async function browseUnpackPackage() {
  const f = await api.pickPackageFile()
  if (f) {
    unpackModal.packagePath = f
    if (!unpackModal.outputDir) {
      unpackModal.outputDir = f.replace(/\.(pptm|ppam|xlsm|xlam|docm)$/i, '_src')
    }
  }
}
async function browseUnpackOutDir() {
  const d = await api.pickFolder('选择解包输出目录')
  if (d) unpackModal.outputDir = d
}
async function confirmUnpack() {
  if (!unpackModal.packagePath || !unpackModal.outputDir) {
    showToast('请先选择源宏文件和输出目录', 'error')
    return
  }
  if (!(await ensureSaved())) return
  unpackModal.busy = true
  try {
    const rep = await api.unpackPackageToWorkspace(
      unpackModal.packagePath,
      unpackModal.outputDir,
      unpackModal.autoMigrateActivex,
      unpackModal.extractImages
    )
    unpackModal.open = false
    log(
      `解包成功！模块 ${rep.modulesWritten} / 类 ${rep.classesWritten} / 窗体 ${rep.formsWritten}，检出 ActiveX ${rep.activexDetected.length}（已自动重绘 ${rep.activexMigrated}）`,
      'success'
    )
    const ws = await api.loadWorkspace(rep.outputDir)
    activateLoadedWorkspace(ws)
    showToast('解包完成，已打开模块化 Git 工程', 'success')
  } catch (err) {
    log(`解包失败: ${String(err)}`, 'error')
    showToast(String(err), 'error')
  } finally {
    unpackModal.busy = false
  }
}

function openInitModal() {
  initModal.open = true
}

function openModernizeModal() {
  modernizeModal.scope = isFormActive.value ? 'current' : 'all'
  const curTheme = (workspace.value.manifest.shibaRuntime?.theme || 'auto').toLowerCase()
  modernizeModal.theme = curTheme === 'dark' || curTheme === 'light' ? curTheme : 'auto'
  modernizeModal.open = true
}

function onFormModernized(rep: ModernizeReport) {
  const summary = `已现代化改版 ${rep.formNames[0] || ''}：扁平按钮 ${rep.buttonsConverted} / ActiveX 重绘 ${rep.activexMigrated} / 卡片容器 ${rep.containersRestyled} / 扁平控件 ${rep.controlsFlattened}`
  log(`${summary}（按 Ctrl+S 保存，或 Ctrl+Z 撤销）`, 'success')
  showToast('已完成现代 UI 改版（Ctrl+S 保存 / Ctrl+Z 撤销）', 'success')
}

async function confirmModernizeForms() {
  if (modernizeModal.busy) return
  if (!(await ensureSaved())) return
  modernizeModal.busy = true
  try {
    const targetForm =
      modernizeModal.scope === 'current' && isFormActive.value && activeComponent.value
        ? activeComponent.value.name
        : null
    const rep = await api.modernizeWorkspaceForms(workspace.value.rootDir, targetForm, {
      theme: modernizeModal.theme,
      migrateActivex: modernizeModal.migrateActivex,
      convertButtons: modernizeModal.convertButtons,
      restyleSurfaces: modernizeModal.restyleSurfaces,
      upgradeTypography: modernizeModal.upgradeTypography,
    })
    modernizeModal.open = false
    if (api.isTauriEnv()) {
      const keepName = activeComponentName.value
      const ws = await api.loadWorkspace(workspace.value.rootDir)
      workspace.value = ws
      layoutDirty.value = false
      if (keepName) {
        const found = ws.components.find((c) => c.name === keepName)
        if (found) selectComponent(found)
      }
    }
    const msg = `一键现代化改版完成：${rep.formsModernized} 个窗体（ActiveX 重绘 ${rep.activexMigrated} / 按钮升级 ${rep.buttonsConverted} / 卡片容器 ${rep.containersRestyled} / 主题=${rep.themeMode}）`
    log(msg, 'success')
    showToast(msg, 'success')
  } catch (err) {
    log(`现代化改版失败: ${String(err)}`, 'error')
    showToast(String(err), 'error')
  } finally {
    modernizeModal.busy = false
  }
}

async function cycleRuntimeTheme() {
  const cur = (workspace.value.manifest.shibaRuntime?.theme || 'auto').toLowerCase()
  const next: 'auto' | 'light' | 'dark' = cur === 'auto' ? 'light' : cur === 'light' ? 'dark' : 'auto'
  try {
    await api.setWorkspaceRuntimeTheme(workspace.value.rootDir, next)
    if (!workspace.value.manifest.shibaRuntime) {
      workspace.value.manifest.shibaRuntime = {
        theme: next,
        flatUI: true,
        macCompat: true,
        treeShake: true,
        convertCommandButtons: false,
      }
    } else {
      workspace.value.manifest.shibaRuntime.theme = next
    }
    const label = next === 'auto' ? '跟随 PowerPoint 亮暗自动切换' : next === 'dark' ? '固定深色主题' : '固定浅色主题'
    log(`已切换窗体运行时主题模式为: ${label} (${next})`, 'info')
    showToast(`窗体运行时主题：${label}`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}
async function browseInitDir() {
  const d = await api.pickFolder('选择新工程存放目录')
  if (d) initModal.dir = d
}
async function confirmInitWorkspace() {
  if (!initModal.dir || !initModal.name.trim()) return
  if (!(await ensureSaved())) return
  try {
    const ws = await api.initNewWorkspace(initModal.dir, initModal.name.trim(), initModal.host)
    initModal.open = false
    activateLoadedWorkspace(ws)
    log(`已初始化新工程 ${ws.manifest.name} -> ${ws.rootDir}`, 'success')
    showToast('已创建跨平台模块化工程', 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleBuild() {
  if (isBuilding.value) return
  if (!(await saveAll())) return
  consoleCollapsed.value = false
  isBuilding.value = true
  log(`开始跨平台纯二进制编译 [${workspace.value.manifest.name}]...`)
  try {
    const rep = await api.buildWorkspace(workspace.value.rootDir)
    lastBuild.value = rep
    log(
      `编译成功 (${rep.durationMs} ms) -> 产出 ${rep.outputs.length} 个文件，Tree-Shaking 注入库: [${rep.injectedRuntimeComponents.join(', ')}]`,
      'success'
    )
    for (const o of rep.outputs) log(`  产物: ${o}`, 'info')
    for (const w of rep.warnings) log(`  警告: ${w}`, 'warn')
    showToast(`编译成功 (${rep.durationMs} ms)`, 'success')
  } catch (err) {
    log(`编译失败: ${String(err)}`, 'error')
    showToast(`编译失败: ${String(err)}`, 'error')
  } finally {
    isBuilding.value = false
  }
}

async function handleRunActive(overrideSub?: string) {
  if (!activeComponent.value || isRunning.value) return
  if (!(await saveAll())) return
  consoleCollapsed.value = false
  isRunning.value = true
  const isForm = activeComponent.value.kind === 'form' && !overrideSub
  const target = activeComponent.value.name
  const curSym = cursorSymbol.value
  const sub = isForm
    ? undefined
    : overrideSub ||
      (curSym && curSym.isDirectlyRunnable ? curSym.name : '') ||
      selectedSub.value ||
      runnableMacros.value[0]?.name ||
      activeComponent.value.subs[0]
  if (!isForm && !sub) {
    isRunning.value = false
    showToast('当前文件未找到可直接运行的无参宏，可选中代码片段点击「运行选中代码」', 'error')
    return
  }
  log(`正在编译并拉起 ${platformInfo.value.os} Office 实机运行: ${target}${sub ? '.' + sub + '()' : '.Show'}...`)
  try {
    const res = await api.runInNativeOffice(
      workspace.value.rootDir,
      isForm ? 'form' : 'sub',
      target,
      sub
    )
    if (res.success) {
      log(`[${res.platform}] ${res.message} (${res.durationMs} ms)`, 'success')
      if (res.stdout) log(res.stdout, 'info')
    } else {
      log(`[${res.platform}] 运行失败: ${res.error || res.message}`, 'error')
    }
  } catch (err) {
    log(`运行出错: ${String(err)}`, 'error')
  } finally {
    isRunning.value = false
  }
}

async function handleRunOutlineMacro(sym: VbaOutlineSymbol) {
  if (!sym.isDirectlyRunnable) {
    showToast(`${sym.name} 需要传入参数，请先在代码中选中调用语句执行`, 'error')
    return
  }
  selectedSub.value = sym.name
  await handleRunActive(sym.name)
}

async function handleRunSelection() {
  if (isRunning.value) return
  const liveSelected = (monacoRef.value?.getSelectedText() || selectedCode.value.text || '').trim()
  if (!liveSelected) {
    // If nothing selected, fall back cleanly to running the macro under cursor
    await handleRunActive()
    return
  }
  if (!(await saveAll())) return
  consoleCollapsed.value = false
  isRunning.value = true
  const target = activeComponent.value?.name || 'mod_ShibaIdeRun'
  const lineRange = `L${selectedCode.value.startLine}${
    selectedCode.value.endLine > selectedCode.value.startLine ? '-' + selectedCode.value.endLine : ''
  }`
  log(`正在编译并在 ${platformInfo.value.os} Office 中运行选中宏代码 (${target} ${lineRange})...`)
  try {
    const res = await api.runInNativeOffice(
      workspace.value.rootDir,
      'snippet',
      target,
      undefined,
      liveSelected
    )
    if (res.success) {
      log(`[${res.platform}] ${res.message} (${res.durationMs} ms)`, 'success')
      if (res.stdout) log(res.stdout, 'info')
      showToast('选中代码执行成功', 'success')
    } else {
      log(`[${res.platform}] 运行失败: ${res.error || res.message}`, 'error')
      showToast('选中代码运行出错，详见控制台输出', 'error')
    }
  } catch (err) {
    log(`运行选中代码出错: ${String(err)}`, 'error')
  } finally {
    isRunning.value = false
  }
}

async function handleMigrateAllActiveX() {
  if (!(await ensureSaved())) return
  isMigrating.value = true
  try {
    const count = await api.migrateAllActiveX(workspace.value.rootDir)
    if (api.isTauriEnv()) {
      await refreshWorkspace(true)
    } else {
      // Demo mode in-memory migration
      for (const comp of workspace.value.components) {
        if (!comp.formLayout) continue
        for (const c of comp.formLayout.controls) {
          if (c.type === 'ActiveX' && c.activexInfo?.suggestedWidget) {
            c.type = c.activexInfo.suggestedWidget
            c.widgetProps = { min: -100, max: 100, value: 0, smallChange: 1, largeChange: 10 }
            c.activexInfo = null
          }
        }
      }
      workspace.value.activexFindings = []
      if (activeComponent.value) selectComponent(activeComponent.value)
    }
    showActiveXModal.value = false
    log(`已完成 ActiveX 一键重绘迁移：共替换 ${count} 个控件为纯 MSForms 跨平台自绘控件！`, 'success')
    showToast(`已重绘 ${count} 个 ActiveX 控件，现已 100% 兼容 Mac`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  } finally {
    isMigrating.value = false
  }
}

async function handleAutofixMac() {
  if (!(await ensureSaved())) return
  try {
    const cnt = await api.autofixAllMacCompat(workspace.value.rootDir)
    await refreshWorkspace(true)
    log(`Mac 兼容性自动修复完成：共修复 ${cnt} 处代码。`, 'success')
    showToast(`已自动修复 ${cnt} 处 Mac 兼容隐患`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleSyncFromPackage() {
  const pkg = await api.pickPackageFile()
  if (!pkg) return
  if (!(await ensureSaved())) return
  try {
    const changed = await api.syncFromPackage(pkg, workspace.value.rootDir)
    await refreshWorkspace(true)
    log(`从 ${pkg} 反向同步完成，更新了 ${changed.length} 个模块化文件: ${changed.join(', ')}`, 'success')
    showToast(`反向同步更新了 ${changed.length} 个文件`, 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

function jumpToEditorLine(line: number) {
  if (formViewMode.value === 'design') formViewMode.value = 'split'
  window.setTimeout(() => monacoRef.value?.revealLine(line), 60)
}

function insertEventStub(stub: string) {
  if (formViewMode.value === 'design') formViewMode.value = 'split'
  editorText.value = editorText.value.trimEnd() + '\n' + stub
  const totalLines = editorText.value.split('\n').length
  window.setTimeout(() => monacoRef.value?.revealLine(Math.max(1, totalLines - 2)), 60)
}

async function onJumpDiagnostic(d: DiagnosticItem) {
  const comp = workspace.value.components.find((c) => c.name.toLowerCase() === d.component.toLowerCase())
  if (comp && (await openComponent(comp))) {
    jumpToEditorLine(d.line)
  }
}

function onApplyAiCode(newCode: string) {
  editorText.value = newCode
  showToast('已将 AI 生成的代码应用到编辑器', 'success')
}

function onApplyAiForm(layout: UserFormLayout) {
  if (activeComponent.value?.kind === 'form') {
    layout.name = activeComponent.value.name
    onFormLayoutChange(layout)
    showToast('已将 AI 窗体布局应用到画布', 'success')
  }
}

function revealInFileManager(path: string) {
  api.revealInFileManager(path)
}

function onGlobalKeydown(e: KeyboardEvent) {
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
    e.preventDefault()
    handleSave()
  } else if (e.key === 'F7') {
    e.preventDefault()
    handleBuild()
  } else if (e.key === 'F5' && e.shiftKey) {
    e.preventDefault()
    handleRunSelection()
  } else if (e.key === 'F5') {
    e.preventDefault()
    handleRunActive()
  } else if (e.key === 'F1' && !e.defaultPrevented) {
    // 编辑器内的 F1 由 Monaco 处理（带光标处单词）；其他位置直接打开帮助面板
    e.preventDefault()
    openHelp(null)
  } else if (e.key === 'Escape') {
    closeFloatingMenus()
  }
}

onMounted(async () => {
  setVbaHelpHost({
    openExternal: (url) => handleOpenExternalUrl(url),
    showHelp: (word) => openHelp(word),
    revealLine: (line) => jumpToEditorLine(line),
  })
  document.documentElement.setAttribute('data-theme', theme.value)
  if (typeof window !== 'undefined' && window.matchMedia) {
    const mq = window.matchMedia('(prefers-color-scheme: dark)')
    mq.addEventListener('change', (ev) => {
      systemPrefersDark.value = ev.matches
    })
  }
  platformInfo.value = await api.getPlatformInfo()
  appVersion.value = await api.getAppVersion()

  if (api.isTauriEnv()) {
    await api.onWindowCloseRequested(confirmCloseWindow)
    await api.listenWindowMaximized((m) => {
      isMaximized.value = m
    })
    await api.listenUpdateDownloadProgress((ev) => {
      updateProgress.value = ev
    })
    try {
      const diskPacks = await api.listLanguagePacks()
      if (diskPacks.length > 0) hydrateCustomPacks(diskPacks)
    } catch {
      // ignore initial empty dir errors
    }
    // Prioritize auto-reopening the user's most recent project instead of always resetting to the default showcase
    let loadedFromRecent = false
    const savedRecents = loadRecentProjects()
    for (const item of savedRecents) {
      try {
        const recentWs = await api.loadWorkspace(item.rootDir)
        activateLoadedWorkspace(recentWs, true)
        log(`已自动恢复上次打开的项目：${recentWs.manifest.name} (${recentWs.rootDir})`, 'success')
        loadedFromRecent = true
        break
      } catch {
        // Stale or moved folder: prune cleanly and try next recent project
        recentProjects.value = removeRecentProject(item.rootDir)
      }
    }

    if (!loadedFromRecent) {
      try {
        const officialWs = await api.openOrInitOfficialShowcase()
        activateLoadedWorkspace(officialWs, true)
        log(
          `已自动加载官方默认示例工程：${officialWs.rootDir}（含网页风全控件窗体 frm_ShibaStudio + 9 大常用跨平台 VBA 代码库，可直接编译与实机预览）`,
          'success'
        )
      } catch (err) {
        log(`初始化本地官方示例目录失败，回退至内置预览模式: ${String(err)}`, 'warn')
        const initial = workspace.value.components.find((c) => c.kind === 'form') || workspace.value.components[0]
        if (initial) selectComponent(initial)
      }
    }
  } else {
    log('ShibaVBA Studio 已启动。已加载官方网页风全控件示例与 9 大常用跨平台 VBA 代码库。', 'info')
    const initial = workspace.value.components.find((c) => c.kind === 'form') || workspace.value.components[0]
    if (initial) selectComponent(initial)
  }

  // Startup background update check (respects skippedVersion unless user manually triggers)
  if (autoCheckUpdates.value && api.isTauriEnv()) {
    window.setTimeout(() => {
      handleCheckForUpdates(false)
    }, 2500)
  }
})

watch(
  () => workspace.value.manifest.name,
  (n) => {
    document.title = `${n} — ShibaVBA Studio`
  }
)
</script>

<style scoped>
.sidebar-wrap {
  flex-shrink: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
}
.sidebar-explorer-pane {
  flex: 1;
  min-height: 120px;
  display: flex;
  overflow: hidden;
}
.code-workbench-pane {
  display: flex;
  flex-direction: row;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
}
.monaco-pane-wrap {
  flex: 1;
  min-width: 0;
  min-height: 0;
  height: 100%;
  overflow: hidden;
}
.right-panel {
  flex-shrink: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
  background: var(--bg-sidebar);
}
.rp-tabs {
  height: 32px;
  flex-shrink: 0;
  display: flex;
  align-items: stretch;
  gap: 2px;
  padding: 0 4px 0 8px;
  background: var(--vsc-tab-bar-bg);
  border-bottom: 1px solid var(--border);
}
.rp-tab {
  position: relative;
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 0 8px;
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 11.5px;
  font-weight: 500;
}
.rp-tab:hover,
.rp-tab.active {
  color: var(--text-main);
}
.rp-tab.active::after {
  content: "";
  position: absolute;
  left: 8px;
  right: 8px;
  bottom: -1px;
  height: 2px;
  border-radius: 1px;
  background: var(--accent);
}
.rp-count {
  font-size: 10px;
  font-weight: 400;
  color: var(--text-muted);
}
.rp-close {
  margin-left: auto;
  align-self: center;
  width: 22px;
  height: 22px;
  border: none;
  border-radius: var(--ui-radius-sm);
  background: transparent;
  color: var(--text-muted);
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.rp-close:hover {
  background: var(--bg-hover);
  color: var(--text-main);
}
.rp-body {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}
.rp-body > * {
  flex: 1;
  min-height: 0;
}
.run-split {
  position: relative;
  display: inline-flex;
  align-items: center;
}
.run-main.has-caret {
  border-top-right-radius: 0;
  border-bottom-right-radius: 0;
}
.run-caret {
  width: 20px;
  padding: 0;
  justify-content: center;
  border-left-width: 0;
  border-top-left-radius: 0;
  border-bottom-left-radius: 0;
}
.run-caret.open {
  background: hsl(var(--sh-success) / 0.32);
}
.run-menu-pop {
  left: auto;
  right: 0;
  max-height: 320px;
  overflow-y: auto;
}
.run-menu-spacer {
  width: 12px;
  flex-shrink: 0;
}
.run-menu-name {
  font-family: var(--ui-font-mono);
  font-size: 11.5px;
}
.run-menu-tag {
  margin-left: auto;
  font-size: 10px;
  color: var(--text-muted);
}
.status-toggle {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  cursor: pointer;
}
.status-toggle.on {
  color: var(--text-main);
}
.crumb-symbol {
  font-size: 11.5px;
  color: var(--text-muted);
  font-family: var(--ui-font-mono);
  white-space: nowrap;
}
.update-pill-btn {
  background: hsl(var(--sh-primary) / 0.16);
  border-color: hsl(var(--sh-primary) / 0.45);
  color: var(--accent);
  font-weight: 600;
}
.update-pill-btn:hover {
  background: hsl(var(--sh-primary) / 0.25);
}
.title-menu-wide {
  min-width: 268px;
}
.title-menu-sec-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 4px 10px 3px;
  font-size: 10.5px;
  font-weight: 600;
  color: var(--text-muted);
}
.title-menu-clear {
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 10.5px;
  padding: 0 3px;
}
.title-menu-clear:hover {
  color: var(--danger);
}
.title-recent-list {
  max-height: 210px;
  overflow-y: auto;
  padding: 0 4px 2px;
}
.title-recent-row {
  display: flex;
  align-items: center;
  gap: 7px;
  padding: 5px 8px;
  border-radius: 4px;
  cursor: pointer;
}
.title-recent-row:hover {
  background: var(--bg-hover);
}
.title-recent-row.active {
  background: hsl(var(--sh-primary) / 0.14);
}
.title-recent-chk {
  color: var(--accent);
  flex-shrink: 0;
}
.title-recent-ic {
  color: var(--text-muted);
  flex-shrink: 0;
}
.title-recent-text {
  flex: 1;
  min-width: 0;
  display: flex;
  flex-direction: column;
}
.title-recent-name {
  font-size: 12px;
  color: var(--text-main);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.title-recent-row.active .title-recent-name {
  color: var(--accent);
  font-weight: 600;
}
.title-recent-path {
  font-size: 10px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.title-recent-del {
  border: none;
  background: transparent;
  color: var(--text-muted);
  padding: 2px;
  border-radius: 3px;
  opacity: 0;
  display: inline-flex;
  align-items: center;
}
.title-recent-row:hover .title-recent-del {
  opacity: 1;
}
.title-recent-del:hover {
  color: var(--danger);
}
.form-field {
  display: flex;
  flex-direction: column;
  gap: 4px;
  margin-bottom: 10px;
}
.form-field label {
  font-size: 11.5px;
  color: var(--text-muted);
}
.form-field input,
.form-field select {
  height: 28px;
  padding: 0 8px;
  border-radius: 5px;
  border: 1px solid var(--border);
  background: var(--bg-root);
}
.chk-line {
  display: flex;
  align-items: flex-start;
  gap: 7px;
  font-size: 12px;
  margin: 8px 0;
  cursor: pointer;
}
</style>
