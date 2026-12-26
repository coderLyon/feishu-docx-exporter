// 在独立 Chromium 中运行构建好的扩展。拦截全部页面请求，无需飞书登录或私有文档。
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { chromium } from 'playwright';
import JSZip from 'jszip';
import { fixtureDoc } from './fixture-doc.mjs';

const extension = path.resolve(process.argv[2] ?? 'dist');
const { version } = JSON.parse(await fs.readFile(path.join(extension, 'manifest.json')));
const out = path.resolve('output');
await fs.mkdir(out, { recursive: true });
const runDir = await fs.mkdtemp(path.join(out, 'test-extension-'));
const downloadsPath = path.join(runDir, 'downloads');
await fs.mkdir(downloadsPath);
const profile = path.join(runDir, 'profile');
// 让 Chrome 按自己的重名规则落盘。CDP 的 allowAndName 会把文件名改成 GUID。
await fs.mkdir(path.join(profile, 'Default'), { recursive: true });
await fs.writeFile(path.join(profile, 'Default', 'Preferences'), JSON.stringify({
  download: { default_directory: downloadsPath, prompt_for_download: false },
}));
const url = 'https://fixture.feishu.cn/docx/test';
const html = `<!doctype html><meta charset="utf-8">
<style>body{margin:0} main{height:420px;overflow:auto} canvas,img{display:block}</style>
<main>
  <div data-block-id="image" class="image-block-container"><img width="160" height="80"></div>
  <div data-block-id="sheet" class="docx-sheet-block"><canvas></canvas></div>
  <div data-block-id="board" data-block-type="whiteboard"><canvas></canvas></div>
  <div style="height:1500px"></div>
</main>
<script>
  const [sheet, board] = document.querySelectorAll('canvas');
  for (const canvas of [sheet, board]) {
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = canvas === sheet ? 'blue' : 'green';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
  }
  document.querySelector('img').src = board.toDataURL();
  document.querySelector('main').scrollTop = 137;
</script>`;

const { blockMap, blockSequence } = fixtureDoc();
Object.assign(blockMap, {
  image: { data: { type: 'image' } }, sheet: { data: { type: 'sheet' } },
  board: { data: { type: 'whiteboard' } },
  file: { data: { type: 'file', file: { token: 'test', name: 'test.txt', size: 5 } } },
});
const media = ['image', 'sheet', 'board', 'file'];
blockMap.page.data.children.push(...media);
const pages = [blockSequence.slice(0, 3), [...blockSequence.slice(3), ...media]].map((ids, i) => ({
  id: 'page', has_more: !i, cursor: i ? '' : 'next', block_sequence: ids,
  block_map: Object.fromEntries(ids.map((key) => [key, blockMap[key]])),
}));

const context = await chromium.launchPersistentContext(profile, {
  channel: 'chromium', headless: true, viewport: { width: 1024, height: 720 },
  downloadsPath, acceptDownloads: true, ignoreDefaultArgs: ['--disable-extensions'],
  args: ['--enable-unsafe-extension-debugging'],
});
let scenario = 'invalid';
let releaseRequest;
const delayed = new Promise((resolve) => { releaseRequest = resolve; });
const cdp = await context.browser().newBrowserCDPSession();
const page = context.pages()[0];
page.setDefaultTimeout(12_000);
try {
  const { id } = await cdp.send('Extensions.loadUnpacked', { path: extension });
  await context.route('**/*', async (route) => {
    const target = new URL(route.request().url());
    if (target.origin !== new URL(url).origin) return route.abort();
    if (target.href === url) return route.fulfill({ contentType: 'text/html', body: html });
    if (target.pathname === '/space/api/box/stream/download/all/test') return route.fulfill({ body: 'hello' });
    if (target.pathname !== '/space/api/docx/pages/client_vars') return route.abort();
    if (scenario === 'delay') await delayed;
    const second = target.searchParams.get('cursor') === 'next';
    const data = scenario === 'invalid' ? pages[0] : pages[Number(second)];
    return route.fulfill({ json: { code: 0, data } });
  });
  await page.goto(url);
  await page.locator('html[data-fde-ready="1"]').waitFor({ state: 'attached' });
  const { targetInfos } = await cdp.send('Target.getTargets', { filter: [{ type: 'tab' }] });
  const tab = targetInfos.find((item) => item.url === url);
  const open = () => cdp.send('Extensions.triggerAction', { id, targetId: tab.targetId });
  const panel = page.locator('#fde-export-mount');
  const button = (name) => panel.getByRole('button', { name, exact: true });
  const start = button('开始导出');
  const cancel = button('取消导出');
  const scrollTop = () => page.locator('main').evaluate((el) => el.scrollTop);
  await open();
  await start.waitFor();
  assert.equal(await panel.locator('.fde-panel-ver').textContent(), 'v' + version);
  await panel.getByLabel('纸张').press('ArrowDown');
  await panel.getByLabel('字体').press('End');
  const toc = panel.getByRole('switch', { name: '包含目录' });
  await toc.press('Space');
  assert.equal(await toc.getAttribute('aria-checked'), 'true');
  await toc.press('Space');
  await start.click();
  await panel.getByText('导出失败', { exact: true }).waitFor();
  assert.match(await panel.locator('.fde-error').textContent(), /未读取完整/);
  assert.deepEqual(await fs.readdir(downloadsPath), []);
  await button('重试').click();
  console.log('异常分页不产生文件，面板可重试');

  scenario = 'delay';
  const pending = page.waitForRequest(/client_vars/);
  await start.click();
  await pending;
  await cancel.click();
  await start.waitFor();
  releaseRequest();
  assert.equal(await panel.getByLabel('纸张').inputValue(), 'A3');
  assert.equal(await page.evaluate(() => localStorage.getItem('fde-last-run')), null);
  console.log('读取数据时取消成功，保留选项并清除旧结果');

  scenario = 'valid';
  await start.click();
  await page.waitForFunction(() => document.querySelector('main').scrollTop === 0);
  await cancel.click();
  await start.waitFor();
  assert.equal(await scrollTop(), 137);
  assert.deepEqual(await fs.readdir(downloadsPath), []);
  console.log('采集期间取消恢复滚动位置，无下载');

  await start.click();
  await page.waitForFunction(() => document.querySelector('main').scrollTop === 0);
  await page.evaluate(() => history.pushState({}, '', '/docx/second'));
  await panel.waitFor({ state: 'detached' });
  await page.waitForFunction(() => document.querySelector('main').scrollTop === 137);
  await open();
  await start.waitFor();
  assert.equal(await panel.getByLabel('字体').inputValue(), 'kaiti');
  assert.deepEqual(await fs.readdir(downloadsPath), []);
  console.log('切换文档停止采集，重开面板保留键盘选择');

  // 用浏览器下载策略触发真实拒绝，检查失败时没有额外的页面下载。
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'deny' });
  await start.click();
  await panel.getByText('导出失败', { exact: true }).waitFor();
  assert.equal(await page.evaluate(() => JSON.parse(localStorage.getItem('fde-last-run')).ok), false);
  assert.deepEqual(await fs.readdir(downloadsPath), []);
  await button('重试').click();
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'default' });
  console.log('浏览器拒绝下载时显示失败');

  await start.click();
  await page.waitForFunction(() => localStorage.getItem('fde-last-run'));
  const summary = await page.evaluate(() => JSON.parse(localStorage.getItem('fde-last-run')));
  assert.equal(summary.ok, true, summary.error);
  await panel.getByText('导出完成', { exact: true }).waitFor();
  assert.deepEqual(summary.stats, { blocks: 11, images: 1, sheets: 1, whiteboards: 1 });
  assert.deepEqual(summary.degraded, []);
  assert.equal(await scrollTop(), 137);
  const files = await fs.readdir(downloadsPath);
  assert.deepEqual(files, ['样本文档.docx']);
  assert.equal(summary.filename, files[0]);
  const bytes = await fs.readFile(path.join(downloadsPath, files[0]));
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  const xml = await zip.file('word/document.xml').async('string');
  assert.match(xml, /样本文档/);
  assert.match(xml, /附录示例/);
  assert.match(xml, /w:pgSz w:w="16838" w:h="23811"/);
  assert.match(await zip.file('word/styles.xml').async('string'), /楷体/);
  assert.equal(xml.match(/<w:drawing>/g)?.length, 3);
  assert.ok(zip.file('word/embeddings/oleObject1.bin'));
  const docx = path.join(runDir, 'verification.docx');
  await fs.writeFile(docx, bytes);
  await button('重新导出').click();
  await start.click();
  await panel.getByText('导出完成', { exact: true }).waitFor();
  const after = await fs.readdir(downloadsPath);
  assert.equal(after.length, 2);
  const secondName = after.find((name) => name !== files[0]);
  assert.match(secondName, /\.docx$/i);
  assert.equal(await panel.locator('.fde-result-ok b').textContent(), secondName);
  assert.equal(await panel.locator('.fde-path-text').textContent(), path.join(downloadsPath, secondName));
  assert.deepEqual(await fs.readFile(path.join(downloadsPath, files[0])), bytes);
  console.log('同名下载保留原文件，面板显示 Chrome 实际文件名和路径');
  console.log('扩展按钮、两批数据、纸张字体、图片、表格、画板、附件和下载通过验证', docx);
} catch (error) {
  console.error(await page.locator('#fde-export-mount .fde-panel').allTextContents());
  throw error;
} finally {
  releaseRequest();
  await context.close();
  await fs.rm(profile, { force: true, recursive: true });
}
