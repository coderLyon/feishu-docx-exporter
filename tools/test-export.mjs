import test from 'node:test';
import assert from 'node:assert/strict';
import { fetchDocxClientVars, loadDocument } from '../src/core/api.js';
import { exportToDocx, buildFilename } from '../src/core/export.js';
import { buildBlockTree } from '../src/core/tree.js';
import { saveDocx } from '../src/background/download.js';

function mockPages(t, next) {
  const cursors = [];
  globalThis.document = { cookie: '' };
  t.after(() => { delete globalThis.document; });
  t.mock.method(globalThis, 'fetch', async (url) => {
    const cursor = new URL(url, 'https://example.feishu.cn').searchParams.get('cursor');
    cursors.push(cursor);
    return Response.json({ code: 0, data: { block_map: {}, ...next(cursors.length) } });
  });
  return cursors;
}

test('首尾两页均读取，末页无须游标', async (t) => {
  const calls = mockPages(t, (n) => ({ has_more: n === 1, cursor: n === 1 ? 'x+y' : undefined }));
  assert.equal((await fetchDocxClientVars({ objToken: 'test' })).length, 2);
  assert.deepEqual(calls, [null, 'x+y']);
});

for (const cursors of [[null], ['a', 'a'], ['a', 'b', 'a']]) {
  test(`分页异常时停止并报告文档不全（${JSON.stringify(cursors)}）`, async (t) => {
    const calls = mockPages(t, (n) => ({ has_more: true, cursor: cursors[n - 1] }));
    await assert.rejects(fetchDocxClientVars({ objToken: 'test' }), /未读取完整/);
    assert.equal(calls.length, cursors.length);
  });
}

test('末页缺少块数据时不会把第一页当成整篇文档', async (t) => {
  mockPages(t, (n) => n === 1 ? { has_more: true, cursor: 'next' } : { block_map: null });
  await assert.rejects(fetchDocxClientVars({ objToken: 'test' }), /未读取完整/);
});

test('超过分页上限时不返回部分内容', async (t) => {
  mockPages(t, (n) => ({ has_more: true, cursor: String(n) }));
  await assert.rejects(fetchDocxClientVars({ objToken: 'test' }), /上限/);
});

test('取消后不再拉取下一页', async (t) => {
  const controller = new AbortController();
  const calls = mockPages(t, () => ({ has_more: true, cursor: 'next' }));
  await assert.rejects(fetchDocxClientVars({
    objToken: 'test', signal: controller.signal, onPage: () => controller.abort(),
  }), { name: 'AbortError' });
  assert.equal(calls.length, 1);
});

test('独立电子表格及缺少根块的文档不会生成空 Word', async (t) => {
  const calls = mockPages(t, () => ({ has_more: false }));
  await assert.rejects(loadDocument({ url: 'https://example.feishu.cn/sheet/test' }), /内嵌表格/);
  assert.equal(calls.length, 0);
  await assert.rejects(exportToDocx({ url: 'https://example.feishu.cn/docx/test', options: {} }), /文档正文/);
});

test('按 parent_id 补齐缺少 children 的父块，显式指定的子块顺序优先且不重复', () => {
  const { root } = buildBlockTree({
    documentId: 'p', blockSequence: ['p', 'a', 'b', 'c'],
    blockMap: {
      p: { type: 'page' },
      a: { type: 'bullet', parent_id: 'p', children: ['c', 'b'] },
      b: { type: 'text', parent_id: 'a', children: [] },
      c: { type: 'text', parent_id: 'a', children: [] },
    },
  });
  assert.deepEqual(root.children.map((n) => n.id), ['a']);
  assert.deepEqual(root.children[0].children.map((n) => n.id), ['c', 'b']);
});

test('长标题截断不会切开表情字符', () => {
  const title = '测'.repeat(79);
  assert.equal(buildFilename(title + '📄'), title + '.docx');
});

function mockDownload(item) {
  return {
    download: async (options) => {
      assert.equal(options.conflictAction, 'uniquify');
      return 123;
    },
    search: async ({ id }) => {
      assert.equal(id, 123);
      return [item];
    },
  };
}

test('只返回已完成下载的实际路径', async () => {
  const item = { state: 'complete', filename: '/tmp/file (1).docx' };
  const result = await saveDocx({ filename: 'file.docx' }, mockDownload(item));
  assert.equal(result.path, item.filename);
});

test('下载被取消、中断或超时均不报成功', async () => {
  await assert.rejects(saveDocx({}, mockDownload({ state: 'interrupted', error: 'USER_CANCELED' })), /取消下载/);
  await assert.rejects(saveDocx({}, mockDownload({ state: 'interrupted', error: 'FILE_FAILED' })), /下载中断/);
  await assert.rejects(saveDocx({}, mockDownload({ state: 'in_progress', filename: 'partial' }), 0), /未确认/);
});

async function simulateSheetCopy(t, cancel) {
  let receive;
  let detached = false;
  const actions = [];
  const sender = { tab: { id: 42 } };
  globalThis.chrome = {
    action: { onClicked: { addListener() {} } },
    runtime: { onMessage: { addListener(handler) { receive = handler; } } },
    debugger: {
      attach: async () => {},
      detach: async () => { detached = true; },
      sendCommand: async (_, method, params) => {
        actions.push(params.key ?? params.type);
        if (params.type === 'mousePressed' || params.type === 'mouseReleased') {
          assert.equal(params.clickCount, 1);
        }
        if (cancel && params.type === 'mouseReleased') receive({ type: 'cancel-sheet', id: 'test' }, sender, () => {});
      },
    },
  };
  t.after(() => { delete globalThis.chrome; });
  await import(`../src/background/service-worker.js?cancel=${cancel}`);
  const result = await new Promise((resolve) =>
    receive({ type: 'extract-sheet', id: 'test', rect: { x: 12, y: 23 } }, sender, resolve));
  assert.equal(detached, true);
  return { result, actions };
}

test('单击网格后全选并复制整表，退出后释放调试器', async (t) => {
  const { result, actions } = await simulateSheetCopy(t, false);
  assert.equal(result.ok, true);
  assert.deepEqual(actions, ['mouseMoved', 'mousePressed', 'mouseReleased', 'a', 'a', 'c', 'c', 'Escape', 'Escape']);
});

test('取消表格读取后不再发送复制快捷键，并释放调试器', async (t) => {
  const { result, actions } = await simulateSheetCopy(t, true);
  assert.equal(result.ok, false);
  assert.deepEqual(actions, ['mouseMoved', 'mousePressed', 'mouseReleased', 'Escape', 'Escape']);
});
