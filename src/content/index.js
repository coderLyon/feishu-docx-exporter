/** 扩展入口：识别文档页、按需弹出导出面板并编排导出 */
import { parseDocUrl } from '../core/api.js';
import { collectResources } from './capture.js';
import { buildFilename, exportToDocx } from '../core/export.js';
import { DOCX_MIME } from '../core/ole/inject.js';
import { ExportPanel } from './ui.js';

const MOUNT_ID = 'fde-export-mount';

let panel = null;
let activeExport = null;

function isDocPage() {
  try {
    return parseDocUrl(location.href).kind !== 'sheet';
  } catch {
    return false;
  }
}

function ensurePanel() {
  if (panel) return panel;
  if (document.getElementById(MOUNT_ID)) return panel;
  const mount = document.createElement('div');
  mount.id = MOUNT_ID;
  document.documentElement.appendChild(mount);

  panel = new ExportPanel(mount, {
    onExport: (options) => runExport(panel, options),
    onCancel: () => {
      if (!activeExport || activeExport.saving) return;
      activeExport.controller.abort();
      panel.setProgress({ stage: 'cancel' });
    },
  });
  return panel;
}

/** 供工具栏图标点击调用：显示/隐藏面板 */
function togglePanel() {
  resetOnNavigation();
  if (!isDocPage()) return false;
  const target = ensurePanel();
  if (!target) return false;
  target.setVisible(!target.visible);
  return true;
}

async function runExport(currentPanel, options) {
  if (activeExport) return;
  const url = location.href;
  const task = { controller: new AbortController(), saving: false };
  activeExport = task;
  const { signal } = task.controller;
  currentPanel.setState({ mode: 'busy', visible: true, progress: { percent: 2, stage: 'resolve' } });

  try {
    clearLastResult();
    const exported = await exportToDocx({
      signal,
      url,
      options,
      collect: (expected) => collectResources({
        signal,
        expected,
        options,
        onProgress: (info) => {
          if (signal.aborted) return;
          if (info.stage === 'scroll') {
            const ratio = Math.max(0, Math.min(1, info.loaded / info.total));
            currentPanel.setProgress({ stage: 'scroll', percent: 8 + Math.round(ratio * 30) });
          } else {
            currentPanel.setProgress(info);
          }
        },
      }),
      onProgress: (info) => {
        if (!signal.aborted && info?.stage) currentPanel.setProgress(info);
      },
    });
    resetOnNavigation();
    signal.throwIfAborted();
    task.saving = true;
    currentPanel.setProgress({ stage: 'save', percent: 98 });

    const filename = buildFilename(exported.title);
    // 防御：任何后处理（OLE/zip 重打包）都可能把 MIME 换成 application/zip，
    // 而 Chrome 会据此改扩展名 —— 这里统一归一到 docx
    const docxBlob = new Blob([exported.blob], { type: DOCX_MIME });
    const objectUrl = URL.createObjectURL(docxBlob);

    let saved;
    try {
      saved = await chrome.runtime.sendMessage({ type: 'save-docx', url: objectUrl, filename });
    } catch {
      throw new Error('无法确认下载状态，请检查浏览器下载列表并刷新文档页面');
    } finally {
      URL.revokeObjectURL(objectUrl);
    }
    resetOnNavigation();
    signal.throwIfAborted();
    if (!saved?.ok) throw new Error(saved?.error || '未收到下载结果，请检查浏览器下载列表');

    const savedName = saved.path?.split(/[\\/]/).pop();
    const actualName = /\.docx$/i.test(savedName) ? savedName : filename;
    currentPanel.setState({
      mode: 'result',
      visible: true,
      result: {
        filename: actualName,
        path: saved.path ?? '',
        size: exported.blob.size,
        report: exported.report,
        stats: exported.stats,
      },
    });

    // 记录上一次导出结果：排查问题时可据此读取降级原因（自动化验证也依赖它）
    try {
      localStorage.setItem(
        'fde-last-run',
        JSON.stringify({
          ok: true,
          at: Date.now(),
          filename: actualName,
          size: exported.blob.size,
          stats: exported.stats,
          degraded: exported.report?.degraded ?? [],
          liveSheets: exported.liveSheets,
        }),
      );
    } catch {
      /* 配额不足时忽略 */
    }
  } catch (error) {
    if (signal.aborted) {
      if (currentPanel === panel) currentPanel.setState({ mode: 'panel', progress: null, result: null });
      return;
    }
    task.controller.abort();
    console.error('[fde] 导出失败', error);
    try {
      localStorage.setItem('fde-last-run', JSON.stringify({ ok: false, at: Date.now(), error: String(error.message ?? error) }));
    } catch {
      /* 忽略 */
    }
    currentPanel.setState({ mode: 'error', visible: true, error: String(error.message ?? error) });
  } finally {
    if (activeExport === task) activeExport = null;
  }
}

function clearLastResult() {
  try {
    localStorage.removeItem('fde-last-run');
  } catch {
    // 禁用网页存储时仍可导出。
  }
}

globalThis.chrome?.runtime?.onMessage?.addListener((message, sender, respond) => {
  if (message?.type === 'toggle-panel') respond({ ok: togglePanel() });
});

// DOM 是各世界共享的，打个标记便于外部确认 content script 是否已注入
document.documentElement.setAttribute('data-fde-ready', '1');

// 飞书文档内的锚点或查询参数不影响导出。跨文档时销毁旧结果并停止尚未提交的下载。
let lastPath = location.pathname;
function resetOnNavigation() {
  if (location.pathname === lastPath) return;
  lastPath = location.pathname;
  if (!panel) return;
  activeExport?.controller.abort();
  activeExport = null;
  panel.destroy();
  document.getElementById(MOUNT_ID)?.remove();
  panel = null;
}

if (window.navigation) window.navigation.addEventListener('currententrychange', resetOnNavigation);
else setInterval(resetOnNavigation, 500);

// 供自动化测试调用
window.__fdeToggle = togglePanel;

/**
 * content script 运行在隔离世界，主世界的 window 变量互不可见，
 * 但 DOM 事件是跨世界共享的，因此用自定义事件作为触发入口。
 */
document.addEventListener('fde-toggle', () => togglePanel());
