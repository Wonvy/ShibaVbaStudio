<template>
  <div
    class="ide-shell"
    :class="{ 'is-maximized': isMaximized }"
    :data-theme="theme"
    @keydown="onGlobalKeydown"
    @click="projectMenuOpen = false"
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
          title="工程操作（打开 / 新建 / 解包 / VBE 同步）"
          @click="projectMenuOpen = !projectMenuOpen"
        >
          <span>{{ workspace.manifest.name }}</span>
          <ChevronDown :size="12" />
        </button>

        <div v-if="projectMenuOpen" class="title-menu-pop">
          <button type="button" class="title-menu-item" @click="runMenuAction(handleOpenWorkspace)">
            <FolderOpen :size="13" />
            <span>打开模块化工程目录…</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(openInitModal)">
            <FolderPlus :size="13" />
            <span>新建官方示例工程…</span>
          </button>
          <div class="title-menu-sep"></div>
          <button type="button" class="title-menu-item" @click="runMenuAction(openUnpackModal)">
            <PackageOpen :size="13" />
            <span>从 .pptm / .ppam 解包…</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(handleSyncFromPackage)">
            <RefreshCw :size="13" />
            <span>VBE 源码反向回写同步…</span>
          </button>
          <div class="title-menu-sep"></div>
          <button type="button" class="title-menu-item" @click="runMenuAction(openModernizeModal)">
            <Sparkles :size="13" />
            <span>旧窗体一键现代化改版…</span>
          </button>
          <button type="button" class="title-menu-item" @click="runMenuAction(() => (showActiveXModal = true))">
            <ShieldAlert :size="13" />
            <span>ActiveX 跨平台体检 ({{ workspace.activexFindings.length }})</span>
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
            class="tb-btn"
            :class="{ active: isDirty }"
            :disabled="!isDirty || isSaving"
            @click="handleSave"
            title="保存当前文件 (Ctrl/Cmd+S)"
          >
            <Save :size="13" />
            <span>{{ isSaving ? '保存中' : '保存' }}</span>
          </button>

          <button
            class="tb-btn primary"
            :disabled="isBuilding"
            @click="handleBuild"
            title="离线编译为 .pptm / .ppam (F7)"
          >
            <Hammer :size="13" />
            <span>{{ isBuilding ? '编译中' : '编译' }}</span>
          </button>

          <button
            v-if="hasSelectedCode"
            class="tb-btn run-sel-btn"
            :disabled="isRunning"
            @click="handleRunSelection"
            title="运行选中的 VBA 代码片段 (Shift+F5)"
          >
            <Play :size="12" />
            <span>运行选中</span>
          </button>

          <button
            class="tb-btn success"
            :disabled="isRunning"
            @click="() => handleRunActive()"
            title="在真实 Office 中运行当前宏或预览窗体 (F5)"
          >
            <Play :size="12" />
            <span>{{ runActiveLabel }}</span>
          </button>

          <button
            class="tb-btn icon-only"
            :class="{ active: !consoleCollapsed }"
            title="切换底部输出面板"
            @click="consoleCollapsed = !consoleCollapsed"
          >
            <PanelBottom :size="14" />
          </button>
        </div>

        <div class="win-controls" aria-label="Window Controls">
          <button type="button" class="win-ctrl-btn" title="最小化" @click="handleMinimize">
            <Minus :size="14" :stroke-width="1.6" />
          </button>
          <button
            type="button"
            class="win-ctrl-btn"
            :title="isMaximized ? '向下还原' : '最大化'"
            @click="handleToggleMaximize"
          >
            <Copy v-if="isMaximized" :size="12" :stroke-width="1.6" />
            <Square v-else :size="12" :stroke-width="1.6" />
          </button>
          <button type="button" class="win-ctrl-btn close" title="关闭" @click="handleCloseWindow">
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
            title="资源管理器"
            @click="showSidebar = !showSidebar"
          >
            <Files :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: !outlineCollapsed && (!isFormActive || formViewMode !== 'design') }"
            title="右侧代码大纲（位于代码缩略图左侧）"
            @click="toggleOutlineFromBar"
          >
            <ListTree :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: isFormActive && formViewMode !== 'code' }"
            title="可视化窗体设计器"
            @click="focusFormDesigner"
          >
            <LayoutGrid :size="18" :stroke-width="1.5" />
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: showActiveXModal }"
            title="ActiveX 跨平台体检"
            @click="showActiveXModal = true"
          >
            <ShieldAlert :size="18" :stroke-width="1.5" />
            <span v-if="workspace.activexFindings.length > 0" class="vsc-act-badge warn">
              {{ workspace.activexFindings.length }}
            </span>
          </button>
          <button
            class="vsc-act-btn"
            :class="{ active: showAi }"
            title="AI 跨平台助手"
            @click="showAi = !showAi"
          >
            <Wand2 :size="18" :stroke-width="1.5" />
          </button>
        </div>

        <div class="vsc-act-bottom">
          <button
            class="vsc-act-btn"
            :title="theme === 'dark' ? '切换浅色主题' : '切换深色主题'"
            @click="toggleTheme"
          >
            <Sun v-if="theme === 'dark'" :size="17" :stroke-width="1.5" />
            <Moon v-else :size="17" :stroke-width="1.5" />
          </button>
        </div>
      </nav>

      <div v-show="showSidebar" class="sidebar-wrap" :style="{ width: `${sidebarWidth}px` }">
        <div class="sidebar-explorer-pane">
          <SidebarExplorer
            :workspace="workspace"
            :active-key="activeKey"
            @select-component="selectComponent"
            @select-special="selectSpecial"
            @create-component="openCreateModal"
            @open-workspace="handleOpenWorkspace"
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
            <select
              v-if="activeComponent?.kind === 'module' && runnableMacros.length > 0"
              v-model="selectedSub"
              class="sub-picker"
              title="选择要运行的宏 / 过程"
            >
              <option v-for="m in runnableMacros" :key="m.id" :value="m.name">
                {{ m.visibility === 'Private' ? '[Private] ' : '' }}{{ m.name }}()
              </option>
            </select>

            <div v-if="activeComponent?.kind === 'form'" class="seg-group">
              <button class="seg-btn" :class="{ active: formViewMode === 'design' }" @click="formViewMode = 'design'">设计</button>
              <button class="seg-btn" :class="{ active: formViewMode === 'split' }" @click="formViewMode = 'split'">分屏</button>
              <button class="seg-btn" :class="{ active: formViewMode === 'code' }" @click="formViewMode = 'code'">代码</button>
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
              />
            </div>

            <div
              v-show="!outlineCollapsed"
              class="vsc-splitter-v"
              :class="{ dragging: activeSplit === 'outline' }"
              title="拖动调整右侧代码大纲宽度"
              @pointerdown="startOutlineWidthResize"
            ></div>

            <div
              class="right-outline-pane"
              :style="{ width: outlineCollapsed ? '26px' : `${outlineWidth}px` }"
            >
              <CodeOutlinePanel
                :symbols="outlineSymbols"
                :active-symbol-id="cursorSymbol?.id || null"
                :hovered-symbol-id="effectiveHoveredSymbol?.id || null"
                :can-run-macros="activeComponent?.kind === 'module'"
                :collapsed="outlineCollapsed"
                @update:collapsed="(v) => (outlineCollapsed = v)"
                @jump="onOutlineJump"
                @hover="(s) => (outlineHoveredSymbol = s)"
                @run-macro="handleRunOutlineMacro"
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
        v-if="showAi"
        class="vsc-splitter-v"
        :class="{ dragging: activeSplit === 'ai' }"
        title="拖动调整 AI 助手面板宽度"
        @pointerdown="startAiResize"
      ></div>

      <div v-if="showAi" class="ai-wrap" :style="{ width: `${aiWidth}px` }">
        <AiCopilotPanel
          :active-name="activeTitle"
          :active-code="editorText"
          :is-form="isFormActive"
          @close="showAi = false"
          @apply-code="onApplyAiCode"
          @apply-form="onApplyAiForm"
        />
      </div>
    </div>

    <!-- 极简低噪状态栏 -->
    <footer class="ide-statusbar">
      <div class="status-group">
        <span class="status-remote-pill">{{ platformInfo.os.toUpperCase() }}</span>
        <span
          class="status-item"
          :class="workspace.activexFindings.length > 0 ? 'warn' : 'ok'"
          style="cursor: pointer"
          title="查看 ActiveX 跨平台体检"
          @click="showActiveXModal = true"
        >
          {{ workspace.activexFindings.length > 0 ? `ActiveX ${workspace.activexFindings.length}` : '✓ 0 ActiveX' }}
        </span>
        <span
          class="status-item"
          style="cursor: pointer"
          title="点击切换编译后窗体在 PowerPoint 中的主题模式（跟随 PPT 自动亮暗 / 固定浅色 / 固定深色）"
          @click="cycleRuntimeTheme"
        >
          {{ runtimeThemeLabel }}
        </span>
        <span
          class="status-item"
          :class="{ warn: workspace.diagnostics.length > 0 }"
          style="cursor: pointer"
          title="查看 Mac 兼容性诊断"
          @click="consoleCollapsed = false"
        >
          诊断 {{ workspace.diagnostics.length }}
        </span>
      </div>
      <div class="status-group">
        <span v-if="!isFormActive || formViewMode !== 'design'" class="status-item">
          Ln {{ cursorPos.line }}, Col {{ cursorPos.col }}
        </span>
        <span class="status-item">{{ editorLanguage.toUpperCase() }}</span>
        <span class="status-item">UTF-8</span>
      </div>
    </footer>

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
          <span>✦ 旧窗体一键现代化改版</span>
          <button class="tb-btn icon-only" @click="modernizeModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>改版范围</label>
            <select v-model="modernizeModal.scope">
              <option value="all">全部窗体（共 {{ formCount }} 个）</option>
              <option v-if="isFormActive" value="current">仅当前窗体（{{ activeComponent?.name }}）</option>
            </select>
          </div>
          <div class="form-field">
            <label>PowerPoint 运行时主题模式</label>
            <select v-model="modernizeModal.theme">
              <option value="auto">跟随 PowerPoint 当前亮暗主题自动切换（推荐）</option>
              <option value="light">固定浅色现代主题 (Light)</option>
              <option value="dark">固定深色现代主题 (Dark)</option>
            </select>
          </div>
          <label class="chk-line">
            <input v-model="modernizeModal.migrateActivex" type="checkbox" />
            <span>自动将 Windows ActiveX（Slider / ListView / ProgressBar）重绘为纯 MSForms 跨平台自绘控件</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.convertButtons" type="checkbox" />
            <span>将传统 3D 按钮 (CommandButton) 升级为语义扁平按钮（保留原控件名与 Click 事件）</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.restyleSurfaces" type="checkbox" />
            <span>清除 3D 凹凸边框与旧灰/Win 蓝底色，升级为现代卡片、细线输入框与透明选项</span>
          </label>
          <label class="chk-line">
            <input v-model="modernizeModal.upgradeTypography" type="checkbox" />
            <span>统一升级宋体 / MS Sans Serif 等旧字体为 Microsoft YaHei UI（Mac 自动映射苹方）</span>
          </label>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="modernizeModal.open = false">取消</button>
          <button class="tb-btn primary" :disabled="modernizeModal.busy" @click="confirmModernizeForms">
            {{ modernizeModal.busy ? '改版中...' : '开始一键现代化改版' }}
          </button>
        </div>
      </div>
    </div>

    <!-- 新建组件弹窗 -->
    <div v-if="createModal.open" class="modal-backdrop" @click.self="createModal.open = false">
      <div class="modal-card" style="width: 420px">
        <div class="modal-header">
          <span>新建{{ createModal.kind === 'form' ? '跨平台窗体 (UserForm)' : createModal.kind === 'class' ? '类模块 (.cls)' : '标准模块 (.bas)' }}</span>
          <button class="tb-btn icon-only" @click="createModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>组件名称（VBA 标识符）</label>
            <input v-model="createModal.name" placeholder="如 frm_Opacity / mod_Align" @keydown.enter="confirmCreateComponent" />
          </div>
          <div v-if="createModal.kind !== 'form'" class="form-field">
            <label>模块化子目录（可选，用于 Git 分类管理）</label>
            <input v-model="createModal.subfolder" placeholder="如 align / shape / ribbon" />
          </div>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="createModal.open = false">取消</button>
          <button class="tb-btn primary" @click="confirmCreateComponent">创建</button>
        </div>
      </div>
    </div>

    <!-- 解包 .pptm/.ppam 弹窗 -->
    <div v-if="unpackModal.open" class="modal-backdrop" @click.self="unpackModal.open = false">
      <div class="modal-card" style="width: 520px">
        <div class="modal-header">
          <span>从 .pptm / .ppam 一键解包为模块化 Git 工程</span>
          <button class="tb-btn icon-only" @click="unpackModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>源 Office 宏文件 (.pptm / .ppam / .xlsm)</label>
            <div style="display: flex; gap: 6px">
              <input v-model="unpackModal.packagePath" placeholder="选择 .pptm 或 .ppam 文件..." style="flex: 1" />
              <button class="tb-btn" @click="browseUnpackPackage">浏览</button>
            </div>
          </div>
          <div class="form-field">
            <label>输出 Git 模块化工程目录</label>
            <div style="display: flex; gap: 6px">
              <input v-model="unpackModal.outputDir" placeholder="选择空目录或新建目录路径..." style="flex: 1" />
              <button class="tb-btn" @click="browseUnpackOutDir">浏览</button>
            </div>
          </div>
          <label class="chk-line">
            <input v-model="unpackModal.autoMigrateActivex" type="checkbox" />
            <span>解包时自动将所有 Windows ActiveX（Slider / ListView / ProgressBar）重绘为纯 MSForms 跨平台控件</span>
          </label>
          <label class="chk-line">
            <input v-model="unpackModal.extractImages" type="checkbox" />
            <span>同时提取内置 customUI/images/*.png 到 ribbon/images/</span>
          </label>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="unpackModal.open = false">取消</button>
          <button class="tb-btn primary" :disabled="unpackModal.busy" @click="confirmUnpack">
            {{ unpackModal.busy ? '解包中...' : '开始解包并打开工程' }}
          </button>
        </div>
      </div>
    </div>

    <!-- 新建模块化工程弹窗 -->
    <div v-if="initModal.open" class="modal-backdrop" @click.self="initModal.open = false">
      <div class="modal-card" style="width: 460px">
        <div class="modal-header">
          <span>初始化全新模块化 VBA Git 工程</span>
          <button class="tb-btn icon-only" @click="initModal.open = false">×</button>
        </div>
        <div class="modal-body">
          <div class="form-field">
            <label>工程名称</label>
            <input v-model="initModal.name" placeholder="MyShibaPlugin" />
          </div>
          <div class="form-field">
            <label>目标宿主应用</label>
            <select v-model="initModal.host">
              <option value="powerpoint">PowerPoint (.pptm / .ppam)</option>
              <option value="excel">Excel (.xlsm / .xlam)</option>
              <option value="word">Word (.docm)</option>
            </select>
          </div>
          <div class="form-field">
            <label>工程目录</label>
            <div style="display: flex; gap: 6px">
              <input v-model="initModal.dir" placeholder="选择目录..." style="flex: 1" />
              <button class="tb-btn" @click="browseInitDir">浏览</button>
            </div>
          </div>
        </div>
        <div class="modal-footer">
          <button class="tb-btn" @click="initModal.open = false">取消</button>
          <button class="tb-btn primary" @click="confirmInitWorkspace">创建并打开</button>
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
  ChevronDown,
  Copy,
  Files,
  FolderOpen,
  FolderPlus,
  Hammer,
  LayoutGrid,
  ListTree,
  Minus,
  Moon,
  PackageOpen,
  PanelBottom,
  Play,
  RefreshCw,
  Save,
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
  HostApp,
  ModernizeReport,
  PlatformInfo,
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
import { findSymbolAtLine, parseVbaOutline, type VbaOutlineSymbol } from './utils/vbaOutline'

const theme = ref<'dark' | 'light'>((localStorage.getItem('shiba_theme') as 'dark' | 'light') || 'dark')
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
const showAi = ref(false)
const showSidebar = ref(true)
const outlineCollapsed = ref(false)
const projectMenuOpen = ref(false)
const isMaximized = ref(false)
const stageRef = ref<HTMLElement | null>(null)

// 可拖拽面板尺寸（持久化到 localStorage）
const sidebarWidth = ref<number>(Number(localStorage.getItem('shiba_sidebar_w')) || 222)
const outlineWidth = ref<number>(Number(localStorage.getItem('shiba_outline_w')) || 204)
const splitRatio = ref<number>(Number(localStorage.getItem('shiba_split_ratio')) || 0.48)
const consoleHeight = ref<number>(Number(localStorage.getItem('shiba_console_h')) || 156)
const consoleCollapsed = ref(true)
const aiWidth = ref<number>(Number(localStorage.getItem('shiba_ai_w')) || 300)
const activeSplit = ref<'sidebar' | 'outline' | 'split' | 'console' | 'ai' | null>(null)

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

function bindDrag(
  kind: 'sidebar' | 'outline' | 'split' | 'console' | 'ai',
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

function startAiResize(e: PointerEvent) {
  e.preventDefault()
  const startX = e.clientX
  const startW = aiWidth.value
  bindDrag(
    'ai',
    'col',
    (ev) => {
      aiWidth.value = Math.max(240, Math.min(560, Math.round(startW - (ev.clientX - startX))))
    },
    () => localStorage.setItem('shiba_ai_w', String(aiWidth.value))
  )
}

function startOutlineWidthResize(e: PointerEvent) {
  e.preventDefault()
  const startX = e.clientX
  const startW = outlineWidth.value
  bindDrag(
    'outline',
    'col',
    (ev) => {
      outlineWidth.value = Math.max(150, Math.min(420, Math.round(startW - (ev.clientX - startX))))
    },
    () => localStorage.setItem('shiba_outline_w', String(outlineWidth.value))
  )
}

function toggleOutlineFromBar() {
  if (isFormActive.value && formViewMode.value === 'design') {
    formViewMode.value = 'split'
    outlineCollapsed.value = false
  } else {
    outlineCollapsed.value = !outlineCollapsed.value
  }
}

function focusFormDesigner() {
  if (!isFormActive.value) {
    const firstForm = workspace.value.components.find((c) => c.kind === 'form')
    if (firstForm) selectComponent(firstForm)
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
  if (m === 'dark') return 'PPT主题: 深色'
  if (m === 'light') return 'PPT主题: 浅色'
  return 'PPT主题: 自动跟随'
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

const hasSelectedCode = computed(
  () => editorLanguage.value === 'vba' && selectedCode.value.text.trim().length > 0
)

const runActiveLabel = computed(() => {
  if (activeComponent.value?.kind === 'form') return '预览'
  if (activeComponent.value?.kind === 'module') {
    const cur = cursorSymbol.value
    const targetSub =
      cur && cur.isDirectlyRunnable ? cur.name : selectedSub.value || runnableMacros.value[0]?.name
    if (targetSub) return `运行 ${targetSub}`
  }
  return '运行'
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

function toggleTheme() {
  theme.value = theme.value === 'dark' ? 'light' : 'dark'
  document.documentElement.setAttribute('data-theme', theme.value)
  localStorage.setItem('shiba_theme', theme.value)
}

function selectComponent(comp: VbaComponent) {
  activeSpecial.value = null
  activeComponentName.value = comp.name
  activeKey.value = `comp:${comp.name}`
  editorText.value = comp.code || ''
  savedEditorText.value = comp.code || ''
  activeFormLayout.value = comp.formLayout ? JSON.parse(JSON.stringify(comp.formLayout)) : null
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

async function handleSave() {
  if (isSaving.value) return
  isSaving.value = true
  try {
    if (activeSpecial.value === 'manifest') {
      const parsed = JSON.parse(editorText.value)
      await api.saveWorkspaceCode(workspace.value.rootDir, 'shiba.project.json', editorText.value)
      workspace.value.manifest = parsed
      savedEditorText.value = editorText.value
      showToast('已保存 shiba.project.json', 'success')
    } else if (activeSpecial.value === 'ribbon') {
      await api.saveCustomUiXml(workspace.value.rootDir, editorText.value)
      workspace.value.customUiXml = editorText.value
      savedEditorText.value = editorText.value
      showToast('已保存 customUI14.xml', 'success')
    } else if (activeComponent.value) {
      const comp = activeComponent.value
      if (comp.relativePath) {
        const newDiags = await api.saveWorkspaceCode(workspace.value.rootDir, comp.relativePath, editorText.value)
        comp.code = editorText.value
        savedEditorText.value = editorText.value
        // Refresh diagnostics for this component
        workspace.value.diagnostics = [
          ...workspace.value.diagnostics.filter((d) => d.component.toLowerCase() !== comp.name.toLowerCase()),
          ...newDiags,
        ]
      }
      if (comp.kind === 'form' && activeFormLayout.value) {
        await api.saveWorkspaceFormLayout(workspace.value.rootDir, comp.name, activeFormLayout.value)
        comp.formLayout = JSON.parse(JSON.stringify(activeFormLayout.value))
        layoutDirty.value = false
      }
      log(`已保存 ${comp.relativePath || comp.name}（UTF-8 模块化小文件）`, 'success')
      showToast(`已保存 ${comp.name}`, 'success')
    }
  } catch (err) {
    log(`保存失败: ${String(err)}`, 'error')
    showToast(`保存失败: ${String(err)}`, 'error')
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

async function handleOpenWorkspace() {
  const dir = await api.pickFolder('选择包含 shiba.project.json 的模块化 VBA 工程目录')
  if (!dir) return
  try {
    const ws = await api.loadWorkspace(dir)
    workspace.value = ws
    const first = ws.components.find((c) => c.kind === 'form') || ws.components[0]
    if (first) selectComponent(first)
    log(`已打开模块化工程: ${dir} (${ws.components.length} 个组件，${ws.activexFindings.length} 个 ActiveX)`, 'success')
    showToast(`已加载工程 ${ws.manifest.name}`, 'success')
  } catch (err) {
    log(`打开工程失败: ${String(err)}`, 'error')
    showToast(String(err), 'error')
  }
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
    workspace.value = ws
    const first = ws.components.find((c) => c.kind === 'form') || ws.components[0]
    if (first) selectComponent(first)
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
  try {
    const ws = await api.initNewWorkspace(initModal.dir, initModal.name.trim(), initModal.host)
    workspace.value = ws
    initModal.open = false
    const first = ws.components.find((c) => c.kind === 'form') || ws.components[0]
    if (first) selectComponent(first)
    log(`已初始化新工程 ${ws.manifest.name} -> ${ws.rootDir}`, 'success')
    showToast('已创建跨平台模块化工程', 'success')
  } catch (err) {
    showToast(String(err), 'error')
  }
}

async function handleBuild() {
  if (isBuilding.value) return
  if (isDirty.value) await handleSave()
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
  if (isDirty.value) await handleSave()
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
  if (isDirty.value) await handleSave()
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

function onJumpDiagnostic(d: DiagnosticItem) {
  const comp = workspace.value.components.find((c) => c.name.toLowerCase() === d.component.toLowerCase())
  if (comp) {
    selectComponent(comp)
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
  }
}

onMounted(async () => {
  document.documentElement.setAttribute('data-theme', theme.value)
  platformInfo.value = await api.getPlatformInfo()
  if (api.isTauriEnv()) {
    await api.listenWindowMaximized((m) => {
      isMaximized.value = m
    })
    try {
      const officialWs = await api.openOrInitOfficialShowcase()
      workspace.value = officialWs
      log(
        `已自动加载官方默认示例工程：${officialWs.rootDir}（含网页风全控件窗体 frm_ShibaStudio + 9 大常用跨平台 VBA 代码库，可直接编译与实机预览）`,
        'success'
      )
    } catch (err) {
      log(`初始化本地官方示例目录失败，回退至内置预览模式: ${String(err)}`, 'warn')
    }
  } else {
    log('ShibaVBA Studio 已启动。已加载官方网页风全控件示例与 9 大常用跨平台 VBA 代码库。', 'info')
  }
  const initial = workspace.value.components.find((c) => c.kind === 'form') || workspace.value.components[0]
  if (initial) selectComponent(initial)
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
.right-outline-pane {
  flex-shrink: 0;
  height: 100%;
  min-height: 0;
  display: flex;
  overflow: hidden;
  border-left: 1px solid var(--border);
}
.ai-wrap {
  flex-shrink: 0;
  min-height: 0;
  display: flex;
}
.crumb-symbol {
  font-size: 11.5px;
  color: #3794ff;
  font-family: var(--ui-font-mono);
  white-space: nowrap;
}
[data-theme="light"] .crumb-symbol {
  color: #005fb8;
}
.run-sel-btn {
  background: rgba(55, 148, 255, 0.2);
  border-color: rgba(55, 148, 255, 0.55);
  color: #3794ff;
  font-weight: 500;
}
[data-theme="light"] .run-sel-btn {
  color: #005fb8;
}
.run-sel-btn:hover:not(:disabled) {
  background: rgba(55, 148, 255, 0.32);
}
.sub-picker {
  height: 24px;
  border-radius: 4px;
  border: 1px solid var(--border);
  background: var(--bg-root);
  padding: 0 8px;
  font-size: 11.5px;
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
