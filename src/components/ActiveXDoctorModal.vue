<template>
  <div class="modal-backdrop" @click.self="emit('close')">
    <div class="modal-card">
      <div class="modal-header">
        <span>ActiveX 跨平台重绘迁移向导（消灭 Mac 缺少 ActiveX 报错）</span>
        <button class="tb-btn icon-only" @click="emit('close')">×</button>
      </div>

      <div class="modal-body">
        <div v-if="findings.length === 0" class="empty-ok">
          <div class="ok-icon">✓</div>
          <div class="ok-title">太棒了！当前工程未检测到任何 Windows 专用 ActiveX 控件</div>
          <div class="ok-sub">全部窗体均由纯 MSForms 原生控件与 Shiba 跨平台自绘控件构成，Windows 与 macOS Office 均可直接运行。</div>
        </div>

        <template v-else>
          <p class="intro-txt">
            检测到 <strong>{{ findings.length }}</strong> 个仅限 Windows 的 ActiveX 控件（如 <code>MSComctlLib.Slider</code> / <code>ListView</code>）。
            点击下方按钮后，编译器将自动在 <code>*.form.json</code> 中将其重绘替换为纯 MSForms 跨平台自绘控件（保留原名称、坐标、Min/Max/Value 初始值），
            并在编译为 <code>.pptm/.ppam</code> 时自动按需打包 <code>cls_ShibaSlider</code> / <code>cls_ShibaListView</code> 与清理 <code>MSComctlLib</code> 引用——原有事件代码无需重写！
          </p>

          <table class="ax-table">
            <thead>
              <tr>
                <th>所属窗体</th>
                <th>控件名</th>
                <th>原 ActiveX 类型</th>
                <th>坐标尺寸 (px)</th>
                <th>重绘目标（纯 MSForms）</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(f, i) in findings" :key="i">
                <td>{{ f.formName }}</td>
                <td><code>{{ f.controlName }}</code></td>
                <td :title="f.clsid">{{ f.progId }}</td>
                <td>{{ Math.round(f.left) }},{{ Math.round(f.top) }} ({{ Math.round(f.width) }}×{{ Math.round(f.height) }})</td>
                <td>
                  <span v-if="f.suggestedWidget" class="target-pill">→ {{ f.suggestedWidget }}</span>
                  <span v-else class="warn-pill">需手动替换</span>
                </td>
              </tr>
            </tbody>
          </table>
        </template>
      </div>

      <div class="modal-footer">
        <button class="tb-btn" @click="emit('close')">关闭</button>
        <button
          v-if="findings.length > 0"
          class="tb-btn primary"
          :disabled="migrating"
          @click="emit('migrate-all')"
        >
          {{ migrating ? '正在重绘迁移...' : `一键重绘全部 ${findings.length} 个 ActiveX 控件` }}
        </button>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import type { ActiveXFinding } from '../types/ide'

defineProps<{
  findings: ActiveXFinding[]
  migrating: boolean
}>()

const emit = defineEmits<{
  (e: 'close'): void
  (e: 'migrate-all'): void
}>()
</script>

<style scoped>
.intro-txt {
  margin: 0 0 12px;
  line-height: 1.6;
  color: var(--text-muted);
  font-size: 12px;
}
.intro-txt code {
  background: var(--bg-root);
  padding: 1px 5px;
  border-radius: 3px;
  color: var(--accent);
}
.ax-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 11.5px;
}
.ax-table th,
.ax-table td {
  padding: 6px 8px;
  border-bottom: 1px solid var(--border);
  text-align: left;
}
.ax-table th {
  background: var(--bg-surface);
  color: var(--text-muted);
  font-weight: 600;
}
.target-pill {
  padding: 2px 7px;
  border-radius: 99px;
  background: hsl(var(--sh-success) / 0.16);
  color: var(--success);
  font-weight: 600;
  font-size: 11px;
}
.warn-pill {
  padding: 2px 7px;
  border-radius: 99px;
  background: hsl(var(--sh-warning) / 0.18);
  color: var(--warning);
  font-size: 11px;
}
.empty-ok {
  text-align: center;
  padding: 28px 16px;
}
.ok-icon {
  width: 44px;
  height: 44px;
  margin: 0 auto 10px;
  border-radius: 50%;
  background: hsl(var(--sh-success) / 0.16);
  color: var(--success);
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 22px;
  font-weight: 700;
}
.ok-title { font-weight: 600; font-size: 14px; margin-bottom: 6px; }
.ok-sub { color: var(--text-muted); font-size: 12px; }
</style>
