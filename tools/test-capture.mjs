import assert from 'node:assert/strict';
import { build } from 'esbuild';
import { chromium } from 'playwright';
import { matchResources } from '../src/content/capture.js';

const confirmed = { id: 'b', x: 0, y: 500 };
const ambiguous = { id: null, x: 0, y: 750 };
assert.deepEqual([...matchResources(['a', 'b', 'c', 'd'], [confirmed, ambiguous])], [['b', confirmed]]);
assert.equal(matchResources(['a', 'b'], [confirmed, { id: null, x: 0, y: 40 }]).get('a').y, 40);

const bundle = await build({
  stdin: { resolveDir: process.cwd(), contents: `
    export { captureCanvasBlock } from './src/content/canvas-capture.js';
    export { collectResources } from './src/content/capture.js';
    export { buildXlsx } from './src/core/ole/xlsx.js';
    export { parseSheetHtml } from './src/core/sheet/grid.js';
    export { buildDocx } from './src/core/docx/build.js';
    export { createRenderContext, renderNode } from './src/core/render/index.js';
    export { default as JSZip } from 'jszip';
    export { findSheetPoint } from './src/content/sheet-live.js';
  ` },
  bundle: true, format: 'iife', globalName: 'capture', write: false,
});
const browser = await chromium.launch();
try {
  const page = await browser.newPage({ viewport: { width: 850, height: 620 }, deviceScaleFactor: 1.5 });
  await page.exposeFunction('captureTestViewport', async () => ({
    ok: true, dataUrl: `data:image/png;base64,${(await page.screenshot()).toString('base64')}`,
  }));
  await page.setContent(`
    <style>
      #doc {position:absolute;inset:30px 30px 30px;overflow:auto}
      .whiteboard {width:520px}
      canvas {display:block}
      .whiteboard-canvas-container {position:relative;height:1720px;overflow:hidden}
      .whiteboard-canvas-container > div {position:absolute;inset:0}
      .whiteboard-canvas-container > input {position:absolute;top:1712px;height:18px}
      #fallback canvas {background:linear-gradient(#ff0000 0% 50%, #0000ff 50% 100%)}
      #grid {width:410px;height:270px;position:relative;overflow:auto}
      #extent {width:960px;height:2700px}
      #grid canvas {position:absolute;left:0;top:0}
      .faster-wrapper {position:relative;width:552px;height:1902px}
      .embed-spreadsheet {position:absolute;border:1px solid black}
    </style>
    <main id="doc">
      <div id="board" class="whiteboard" data-block-id="board-id" data-block-type="whiteboard">
        <div class="whiteboard-canvas-container">
          <div class="whiteboad-x-auxiliary-canvas"><div class="whiteboad-x-normal-container">
            <canvas class="whiteboad-x-normal-canvas" width="520" height="1720"></canvas>
          </div></div>
          <div class="whiteboad-x-content-canvas"><div class="whiteboad-x-normal-container">
            <canvas class="whiteboad-x-normal-canvas" width="520" height="1720"></canvas>
          </div></div>
          <input aria-hidden="true" tabindex="-1">
        </div>
      </div>
      <div id="fallback" class="whiteboard"><canvas width="520" height="1420"></canvas></div>
      <div class="docx-sheet-block"><div id="grid"><div id="extent"></div><canvas></canvas></div></div>
      <div id="virtual-sheet" class="docx-sheet-block">
        <div class="faster-wrapper">
          <div class="embed-spreadsheet"><canvas class="spreadsheet-canvas" width="550"></canvas></div>
        </div>
      </div>
      <div style="height:500px"></div>
    </main>
  `);
  await page.addScriptTag({ content: bundle.outputFiles[0].text });
  const sheetXml = await page.evaluate(async () => {
    const html = `<table><tr><td style="font-size:9pt">甲✅</td><td style="font-size:12.5pt">乙</td>
      <td style="font-size:9pt">丙</td></tr></table>`;
    const options = { embeddedSheet: 'table' };
    const ctx = capture.createRenderContext({
      options, pageContentWidth: 9000, resources: { sheets: [{ table: { html } }] },
      report: { degraded: [], errors: [] },
    });
    const children = capture.renderNode({ type: 'sheet', id: 'example', data: {} }, ctx);
    const doc = await capture.buildDocx({ children, options, sheetSizes: ctx.sheetSizes });
    const zip = await capture.JSZip.loadAsync(await doc.arrayBuffer());
    return {
      xml: await zip.file('word/document.xml').async('string'),
      styles: await zip.file('word/styles.xml').async('string'),
    };
  });
  assert.doesNotMatch(sheetXml.xml, /<w:(sz|rFonts)\b/);
  assert.match(sheetXml.xml, /<w:rStyle w:val="FdeSheetEmoji"/);
  assert.match(sheetXml.styles, /w:styleId="FdeSheetEmoji"[^]*?Segoe UI Emoji/);
  for (const [size, count] of [[18, 2], [25, 1]]) {
    const id = `FdeSheetCellSize${size}`;
    assert.equal(sheetXml.xml.split(`w:val="${id}"`).length - 1, count);
    const styles = sheetXml.styles.split('</w:style>').filter((style) => style.includes(`w:styleId="${id}"`));
    assert.equal(styles.length, 1);
    assert.ok(styles[0].includes('<w:basedOn w:val="FdeSheetCell"'));
    assert.ok(styles[0].includes(`<w:sz w:val="${size}"`));
  }
  console.log('可编辑表格按字号复用段落样式，符号使用字符样式');

  const { pagedSheet, excelSheet } = await page.evaluate(async () => {
    const data = JSON.stringify([{ text: '仅', style: { foreColor: '#D51326' } }, { text: '标记' }]);
    const html = `<table><tr><td colspan="2">标题</td></tr>
      <tr><th>项目</th><th>说明</th></tr><tr><td rowspan="2">合并</td><td>甲<br>乙</td></tr>
      <tr><td>末行</td></tr>
      <tr><td data-sheet-value='${data}'>仅标记</td><td data-sheet-value='${data}'>保留原文</td></tr></table>`;
    const options = { embeddedSheet: 'table' };
    const ctx = capture.createRenderContext({
      options, pageContentWidth: 9000, resources: { sheets: [{ table: { html } }] },
      report: { degraded: [], errors: [] },
    });
    const children = capture.renderNode({ type: 'sheet', id: 'page-break', data: {} }, ctx);
    const doc = await capture.buildDocx({ children, options, sheetSizes: ctx.sheetSizes });
    const zip = await capture.JSZip.loadAsync(await doc.arrayBuffer());
    const book = await capture.JSZip.loadAsync(await capture.buildXlsx(capture.parseSheetHtml(html)));
    return {
      pagedSheet: await zip.file('word/document.xml').async('string'),
      excelSheet: await book.file('xl/worksheets/sheet1.xml').async('string'),
    };
  });
  for (const xml of [pagedSheet, excelSheet]) {
    assert.equal(xml.match(/D51326/g)?.length, 1);
    assert.match(xml, />仅<[^]*?>标记</);
    assert.match(xml, />保留原文</);
  }
  assert.equal(pagedSheet.match(/<w:tblHeader\b/g)?.length, 2);
  assert.equal(pagedSheet.match(/<w:vMerge\b/g)?.length, 2);
  assert.match(pagedSheet, />甲<[^]*?<\/w:p><w:p>[^]*?>乙</);
  assert.match(pagedSheet, />末行</);

  const points = await page.evaluate(() => {
    // 复现第一块画布为零尺寸、表格延伸到滚动容器外的页面结构。
    const view = document.createElement('div');
    view.style.cssText = 'position:fixed;left:50px;top:100px;width:400px;height:300px;overflow:hidden;z-index:10';
    view.innerHTML = `
      <div class="docx-sheet-block">
        <canvas style="display:none"></canvas>
        <canvas class="spreadsheet-canvas" width="600" height="600"></canvas>
      </div>
      <div style="position:absolute;inset:0 auto auto 0;width:0;height:0"></div>`;
    document.body.append(view);
    const sheet = view.firstElementChild;
    const cover = view.lastElementChild;
    view.scrollTop = 100;
    const point = () => capture.findSheetPoint(sheet, view);
    const visible = point();
    cover.style.cssText = 'position:absolute;inset:0 0 auto 0;height:190px';
    const partial = point();
    cover.style.height = '600px';
    const covered = point();
    cover.remove();
    sheet.lastElementChild.remove();
    const hidden = point();
    view.remove();
    return { visible, partial, covered, hidden };
  });
  assert.deepEqual(points, {
    visible: { x: 175, y: 165 }, partial: { x: 250, y: 250 }, covered: null, hidden: null,
  });
  console.log('表格取点跳过隐藏画布、避开局部遮挡，完全遮挡时停止');

  const result = await page.evaluate(async () => {
    globalThis.chrome = { runtime: { sendMessage: () => captureTestViewport() } };
    const scroller = document.querySelector('#doc');
    const board = document.querySelector('#board');
    const auxiliary = board.querySelector('.whiteboad-x-auxiliary-canvas canvas').getContext('2d');
    auxiliary.fillStyle = '#f00';
    auxiliary.fillRect(0, 0, 520, 1720);
    const boardCanvas = board.querySelector('.whiteboad-x-content-canvas canvas');
    const ctx = boardCanvas.getContext('2d');
    ctx.fillStyle = '#0f0';
    ctx.fillRect(0, 0, 520, 860);
    ctx.fillStyle = '#00f';
    ctx.fillRect(0, 860, 520, 860);

    // 虚拟画布在滚动边缘会画出不属于原表的裁切线。
    const markClippedEdges = (pen, x, y, w, h, fullWidth, fullHeight) => {
      pen.fillStyle = '#f0f';
      if (x > 0) pen.fillRect(0, 0, 8, h);
      if (y > 0) pen.fillRect(0, 0, w, 8);
      if (x + w < fullWidth) pen.fillRect(w - 8, 0, 8, h);
      if (y + h < fullHeight) pen.fillRect(0, h - 8, w, 8);
    };

    const grid = document.querySelector('#grid');
    const sheetCanvas = grid.querySelector('canvas');
    sheetCanvas.width = grid.clientWidth;
    sheetCanvas.height = grid.clientHeight;
    const paint = () => {
      const x = grid.scrollLeft;
      const y = grid.scrollTop;
      sheetCanvas.style.transform = `translate(${x}px,${y}px)`;
      const pen = sheetCanvas.getContext('2d');
      for (const [left, top, color] of [[0, 0, '#f00'], [480, 0, '#0f0'], [0, 1350, '#00f'], [480, 1350, '#ff0']]) {
        pen.fillStyle = color;
        pen.fillRect(left - x, top - y, 480, 1350);
      }
      markClippedEdges(pen, x, y, sheetCanvas.width, sheetCanvas.height, grid.scrollWidth, grid.scrollHeight);
    };
    grid.addEventListener('scroll', paint);
    grid.scrollTo(17, 22);
    paint();

    const virtualSheet = document.querySelector('#virtual-sheet');
    const wrapper = virtualSheet.querySelector('.faster-wrapper');
    const frame = wrapper.firstElementChild;
    const virtualCanvas = frame.firstElementChild;
    virtualCanvas.height = scroller.clientHeight;
    wrapper.style.height = '1872px';
    const paintVirtualSheet = () => {
      const displacement = Math.round(scroller.getBoundingClientRect().top - wrapper.getBoundingClientRect().top);
      // 模拟真实表格在第一次向下滚动时补算行高。
      if (displacement > 0) wrapper.style.height = '1902px';
      const height = wrapper.clientHeight - 2;
      const offset = Math.max(0, Math.min(height - virtualCanvas.height, displacement));
      frame.style.top = `${offset}px`;
      const pen = virtualCanvas.getContext('2d');
      for (const [top, height, color] of [[0, 700, '#f00'], [700, 720, '#0f0'], [1420, 480, '#00f']]) {
        pen.fillStyle = color;
        pen.fillRect(0, top - offset, virtualCanvas.width, height);
      }
      markClippedEdges(pen, 0, offset, virtualCanvas.width, virtualCanvas.height, virtualCanvas.width, height);
    };
    scroller.addEventListener('scroll', paintVirtualSheet);
    scroller.scrollTop = 97;
    paintVirtualSheet();

    const options = { pageSize: 'A4', pageMargin: 'normal' };
    const deadline = Date.now() + 30_000;
    const sample = async (resource, x, y) => {
      const png = await createImageBitmap(new Blob([resource.data], { type: resource.mimeType }));
      const pixel = new OffscreenCanvas(1, 1);
      const paint = pixel.getContext('2d');
      paint.drawImage(png, Math.round(x * png.width / resource.width), Math.round(y * png.height / resource.height),
        1, 1, 0, 0, 1, 1);
      png.close();
      return Array.from(paint.getImageData(0, 0, 1, 1).data);
    };

    // 先出现文字层，后续两轮绘制才有完整图形，不能在首次非空时立刻取走。
    ctx.clearRect(0, 0, 520, 860);
    setTimeout(() => {
      ctx.fillStyle = '#aaa';
      ctx.fillRect(0, 0, 520, 860);
    }, 400);
    setTimeout(() => {
      ctx.fillStyle = '#0f0';
      ctx.fillRect(0, 0, 520, 860);
    }, 760);
    const collected = await capture.collectResources({
      expected: { image: [], sheet: [], whiteboard: ['board-id'] }, options,
    });
    const capturedBoard = collected.byBlock.whiteboard.get('board-id');
    if (!capturedBoard) throw new Error('真实结构的画板未归到文档块');
    const data = [{ size: [capturedBoard.width, capturedBoard.height],
      first: await sample(capturedBoard, 15, 15), last: await sample(capturedBoard, 504, 1704) }];
    const seams = {};
    for (const [container, sheet] of [[document.querySelector('#fallback'), false], [grid.parentElement, true], [virtualSheet, true]]) {
      if (container === virtualSheet) {
        virtualCanvas.width = 1;
        setTimeout(() => {
          virtualCanvas.width = 550;
          paintVirtualSheet();
        }, 250);
      }
      const resource = await capture.captureCanvasBlock(container, scroller, { deadline, sheet });
      if (!resource) throw new Error(`采集失败 ${container.id || container.className}`);
      data.push({
        size: [resource.width, resource.height],
        first: await sample(resource, 15, 15),
        last: await sample(resource, resource.width - 16, resource.height - 16),
      });
      if (container === grid.parentElement) {
        seams.grid = await Promise.all([[406, 30], [30, 266], [406, 266]].map(([x, y]) => sample(resource, x, y)));
      }
      if (container === virtualSheet) {
        data.at(-1).middle = await sample(resource, 15, 1100);
        seams.virtualSheet = await Promise.all([556, 1004, 1452].map((y) => sample(resource, 130, y)));
      }
    }
    // 在双轴滚动中的长表上取消，应立即退出下一轮拼接并恢复两层滚动位置。
    const controller = new AbortController();
    grid.addEventListener('scroll', () => controller.abort(), { once: true });
    try {
      await capture.captureCanvasBlock(grid.parentElement, scroller, { deadline, sheet: true, signal: controller.signal });
      throw new Error('取消采集后仍返回了结果');
    } catch (error) {
      if (error.name !== 'AbortError') throw error;
    }
    return { data, seams, scroll: [scroller.scrollTop, grid.scrollLeft, grid.scrollTop] };
  });
  assert.deepEqual(result.data, [
    { size: [520, 1720], first: [0, 255, 0, 255], last: [0, 0, 255, 255] },
    { size: [520, 1420], first: [255, 0, 0, 255], last: [0, 0, 255, 255] },
    { size: [960, 2700], first: [255, 0, 0, 255], last: [255, 255, 0, 255] },
    { size: [550, 1900], first: [255, 0, 0, 255], middle: [0, 255, 0, 255], last: [0, 0, 255, 255] },
  ]);
  assert.deepEqual(result.seams, {
    grid: [[255, 0, 0, 255], [255, 0, 0, 255], [255, 0, 0, 255]],
    virtualSheet: [[255, 0, 0, 255], [0, 255, 0, 255], [0, 0, 255, 255]],
  });
  assert.deepEqual(result.scroll, [97, 17, 22]);
  console.log('完整画板、视口拼接、双轴表格、长表行高重绘、拼接处像素、取消及滚动恢复通过 Chromium 回归测试');
} finally {
  await browser.close();
}
