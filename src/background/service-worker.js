/**
 * 后台服务：负责工具栏、下载、视口截图和按需读取表格。
 *
 * 注意：MV3 service worker 里没有 URL.createObjectURL，
 * 因此这里只接收 content script 已创建好的 blob: URL。
 */

import { saveDocx } from './download.js';

/** 短期提示：图标角标 */
function flashBadge(tabId, text = '!') {
  try {
    chrome.action.setBadgeBackgroundColor({ color: '#FF8800', tabId });
    chrome.action.setBadgeText({ text, tabId });
    setTimeout(() => chrome.action.setBadgeText({ text: '', tabId }), 4000);
  } catch {
    /* 忽略 */
  }
}

/** 点击扩展图标 -> 显示/隐藏导出面板 */
const FEISHU_PAGE = /^https:\/\/(?:[a-z0-9-]+\.)*(?:feishu\.cn|larkoffice\.com)(?:[:/]|$)/i;

/** 系统通知：点击图标但当前页面不可用时给出明确说明 */
function notify(title, message) {
  try {
    chrome.notifications.create({
      type: 'basic',
      // 通知接口不接受相对路径，必须用扩展绝对 URL
      iconUrl: chrome.runtime.getURL('icons/icon128.png'),
      title,
      message,
      priority: 0,
    });
  } catch {
    /* 通知失败不影响主流程 */
  }
}

// MV3 后台休眠后内存会被清空。每次点击直接联系当前标签页的顶层脚本。
chrome.action.onClicked.addListener(async (tab) => {
  const url = tab?.url ?? '';
  if (!FEISHU_PAGE.test(url)) {
    // 非飞书页面：扩展没有注入内容脚本，明确告诉用户该去哪儿用
    notify('请在飞书文档页面使用', '当前页面不是飞书文档。打开 feishu.cn 的文档（地址含 /docx/ 或 /wiki/）后，再点击一次图标。');
    return;
  }

  try {
    const result = await chrome.tabs.sendMessage(tab.id, { type: 'toggle-panel' }, { frameId: 0 });
    if (!result?.ok) {
      flashBadge(tab.id);
      notify('请打开具体文档', '支持飞书和 Lark 的文档页（/docx/ 或 /wiki/）。');
    }
  } catch {
    notify('暂时无法打开导出面板', '请刷新飞书文档页面后重试。');
  }
});

const sleepMs = (ms) => new Promise((r) => setTimeout(r, ms));

/**
 * 用 chrome.debugger 发 trusted 输入，把内嵌表格的单元格数据读出来。
 *
 * 为什么必须 trusted：飞书表格是 canvas + 自绘选区，合成事件一律不触发
 * （三种组合都实测过，见 tools/probe-sheet-hook.mjs）。
 */
async function extractSheetWithDebugger(tabId, rect, signal) {
  const cmd = (method, params) => chrome.debugger.sendCommand({ tabId }, method, params);
  // attach 在「标签页已被 DevTools/CDP 接管」时会卡住不返回，必须加超时快速失败
  const attachment = chrome.debugger.attach({ tabId }, '1.3');
  let timer;
  try {
    await Promise.race([
      attachment,
      new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error('无法附加调试器，请检查 DevTools 或其他调试连接')), 4000);
      }),
    ]);
  } catch (error) {
    // 超时后 attach 仍可能完成，释放迟到的连接。
    attachment.then(() => chrome.debugger.detach({ tabId })).catch(() => {});
    throw error;
  } finally {
    clearTimeout(timer);
  }
  let interacted = false;
  try {
    signal.throwIfAborted();
    // 1) 双击进入单元格编辑态。
    //    单击只会选中块（出现蓝色边框），不会进入编辑，后续 Ctrl+A 就选不到单元格。
    await cmd('Input.dispatchMouseEvent', { type: 'mouseMoved', x: Math.round(rect.x), y: Math.round(rect.y) });
    for (const clickCount of [1, 2]) {
      signal.throwIfAborted();
      interacted = true;
      await cmd('Input.dispatchMouseEvent', {
        type: 'mousePressed', x: Math.round(rect.x), y: Math.round(rect.y), button: 'left', clickCount,
      });
      await cmd('Input.dispatchMouseEvent', {
        type: 'mouseReleased', x: Math.round(rect.x), y: Math.round(rect.y), button: 'left', clickCount,
      });
      await sleepMs(60);
    }
    await sleepMs(500);

    // 2) Ctrl+A / Ctrl+C
    for (const k of [
      { key: 'a', code: 'KeyA', vk: 65 },
      { key: 'c', code: 'KeyC', vk: 67 },
    ]) {
      signal.throwIfAborted();
      // 必须用 rawKeyDown：'keyDown' 不带 text 时 Chrome 不会把它当快捷键派发给页面
      await cmd('Input.dispatchKeyEvent', {
        type: 'rawKeyDown', modifiers: 2, key: k.key, code: k.code,
        windowsVirtualKeyCode: k.vk, nativeVirtualKeyCode: k.vk,
      });
      await cmd('Input.dispatchKeyEvent', {
        type: 'keyUp', modifiers: 2, key: k.key, code: k.code,
        windowsVirtualKeyCode: k.vk, nativeVirtualKeyCode: k.vk,
      });
      await sleepMs(320);
    }
    await sleepMs(500);

    // 剪贴板由内容脚本读（扩展有 clipboardRead 权限）；
    // 这里只负责把「真实按键」发出去 —— 这是飞书唯一认的输入方式
    return { ok: true };
  } finally {
    if (interacted) {
      try {
        await cmd('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
        await cmd('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      } catch {
        // 页面已关闭。
      }
    }
    try {
      await chrome.debugger.detach({ tabId });
    } catch {
      /* 忽略 */
    }
  }
}

// 按标签页跟踪正在进行的复制，避免取消导出后继续向页面发送下一组快捷键。
const sheetTasks = new Map();

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  // 健康检查：内容脚本用它确认后台真的活着（后台挂了时 sendMessage 会静默返回 undefined）
  if (message?.type === 'ping') {
    sendResponse({ ok: true, at: Date.now() });
    return undefined;
  }

  if (message?.type === 'save-docx') {
    saveDocx(message).then(sendResponse, (error) => sendResponse({ ok: false, error: error.message }));
    return true;
  }

  if (message?.type === 'capture-region') {
    const tabId = sender.tab?.id;
    const windowId = sender.tab?.windowId;
    (async () => {
      const activeTab = async () => (await chrome.tabs.query({ active: true, windowId }))[0]?.id;
      if (tabId == null || await activeTab() !== tabId) throw new Error('请保持导出标签页在前台');
      const dataUrl = await chrome.tabs.captureVisibleTab(windowId, { format: 'png' });
      if (await activeTab() !== tabId) throw new Error('截图期间切换了标签页');
      return { ok: true, dataUrl };
    })().then(sendResponse).catch((error) => sendResponse({ ok: false, error: error.message }));
    return true;
  }

  const tabId = sender.tab?.id;
  if (message?.type === 'cancel-sheet') {
    const task = sheetTasks.get(tabId);
    if (task && task.id === message.id) task.controller.abort();
    sendResponse({ ok: true });
    return undefined;
  }

  if (message?.type === 'extract-sheet') {
    if (tabId == null || sheetTasks.has(tabId)) {
      sendResponse({ ok: false, error: '无法在当前标签页开始读取表格' });
      return undefined;
    }
    const controller = new AbortController();
    sheetTasks.set(tabId, { id: message.id, controller });
    extractSheetWithDebugger(tabId, message.rect, controller.signal)
      .finally(() => sheetTasks.delete(tabId))
      .then(sendResponse, (error) => sendResponse({ ok: false, error: error.message }));
    return true;
  }

  return undefined;
});
