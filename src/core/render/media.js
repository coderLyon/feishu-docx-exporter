/** 图片 / 附件 / 内嵌电子表格 / 画板 渲染 */
import {
  AlignmentType,
  BorderStyle,
  ExternalHyperlink,
  ImageRun,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TableLayoutType,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import { PX_TO_EMU, PX_TO_TWIP } from '../../shared/constants.js';
import { sheetPreviewName } from '../ole/inject.js';
import { t } from '../../shared/messages.js';
import { sanitizeXmlText } from '../../shared/util.js';
import { parseSheetHtml } from '../sheet/grid.js';
import { computeColumnWidths } from './table.js';
import { STYLE } from '../docx/styles.js';
import { pageContentPx, useLandscapeImage } from '../../shared/page-layout.js';

function imageSize(resource, ctx, landscape) {
  const page = pageContentPx(ctx.options ?? {}, landscape);
  const contentWidth = landscape ? (ctx.landscapeContentWidth ?? 0) / PX_TO_TWIP : ctx.contentWidthPx;
  const maxWidth = Math.min(page.width, contentWidth || page.width,
    ctx.cellWidthPx ? Math.max(8, ctx.cellWidthPx - 12) : Infinity);
  const width = resource.width || maxWidth;
  const height = resource.height || width * 0.6;
  // 长图上方的标题或列表引导语需与图片同页。额外预留两行及段间距。
  const maxHeight = page.height - (ctx.mediaLead ? 56 : 0);
  const scale = Math.min(1, maxWidth / width, maxHeight / height);
  return { width: Math.max(1, Math.floor(width * scale)), height: Math.max(1, Math.floor(height * scale)) };
}

function sheetLandscape(resource, ctx) {
  return !ctx.cellWidthPx && useLandscapeImage(resource, ctx.options ?? {});
}

function imageParagraph(resource, ctx, caption, { landscape = false, name } = {}) {
  const run = new ImageRun({
    type: resource.mimeType?.includes('jpeg') ? 'jpg' : 'png',
    data: resource.data,
    transformation: imageSize(resource, ctx, landscape),
    altText: name ? { name } : undefined,
  });
  const paragraph = new Paragraph({
    children: [run], alignment: AlignmentType.CENTER, style: STYLE.image, keepLines: true,
    keepNext: caption ? true : undefined,
  });
  if (landscape) paragraph.__fdeLandscape = true;
  const result = [paragraph];
  if (caption) {
    result.push(
      new Paragraph({
        // 题注不写 size/color：由 FdeCaption 样式承载（灰、小、斜体、居中）。
        // alignment 必须用 AlignmentType 字符串枚举，写数字 1 会产出非法的
        // <w:jc w:val="1"/>，Word 打开时直接判定文档损坏
        children: [new TextRun({ text: caption })],
        style: STYLE.caption,
        alignment: AlignmentType.CENTER,
      }),
    );
  }
  return result;
}

/** 图片块 */
export function renderImage(node, ctx) {
  const captionRuns = node.data?.image?.caption?.text
    ? node.data.image.caption.text
    : null;
  const caption = captionRuns
    ? (captionRuns.initialAttributedTexts?.text?.['0'] ?? '').trim()
    : '';

  const resource = ctx.takeResource('image', node.id);
  if (!resource?.data) {
    const token = node.data?.image?.token ?? '';
    ctx.report.degraded.push(t('imageMissing', ctx.lang)(token));
    return [];
  }
  return imageParagraph(resource, ctx, caption || undefined);
}

/** 附件块：以 OLE 文件对象嵌入 */
export function renderFile(node, ctx) {
  const file = node.data?.file ?? {};
  const name = sanitizeXmlText(file.name ?? '附件');
  const sizeKb = file.size ? ` (${Math.round(file.size / 1024)} KB)` : '';
  const url = file.token ? `https://${ctx.host}/space/api/box/stream/download/all/${file.token}` : '';

  // 取到附件字节 → 输出占位段，打包后由 ole/inject.js 换成真正的 OLE 文件对象。
  // 双击即可用关联程序打开，而不是跳转浏览器链接。
  const attachment = ctx.attachments?.get?.(file.token);
  if (attachment?.bytes?.length) {
    const index = (ctx.oleSeq = (ctx.oleSeq ?? 0) + 1);
    ctx.oleObjects = ctx.oleObjects ?? [];
    ctx.oleObjects.push({ index, name, bytes: attachment.bytes, size: file.size ?? 0 });
    return [new Paragraph({ children: [new TextRun({ text: `\u0001FDE_OLE_${index}\u0001` })], style: STYLE.attachment })];
  }

  ctx.report.degraded.push(t('fileAsLink', ctx.lang)(name));

  return [
    new Paragraph({
      children: [
        new TextRun({ text: t('fileLabel', ctx.lang)() }),
        url
          ? new ExternalHyperlink({
              link: url,
              children: [new TextRun({ text: `${name}${sizeKb}`, style: 'Hyperlink' })],
            })
          : new TextRun({ text: `${name}${sizeKb}`, bold: true }),
      ],
      style: STYLE.attachment,
    }),
  ];
}

/**
 * 把文本按「emoji/符号」与「普通文字」切开分别建 run。
 * 原因：✅❌🔜 这类字符不在微软雅黑里，Word 回退后字形会错（实测变成 ☑/⊠/↔），
 * 指定 Segoe UI Emoji 才能正确显示。
 */
const EMOJI_RE = /[\u2190-\u21FF\u2600-\u27BF\u2B00-\u2BFF\uFE0F\u{1F000}-\u{1FAFF}]/u;
function splitEmojiRuns(text, cell) {
  const base = { bold: cell.bold, ...(cell.color ? { color: cell.color } : {}) };
  if (!EMOJI_RE.test(text)) return [new TextRun({ text, ...base })];

  const runs = [];
  let buf = '';
  for (const ch of text) {
    if (EMOJI_RE.test(ch)) {
      if (buf) {
        runs.push(new TextRun({ text: buf, ...base }));
        buf = '';
      }
      runs.push(new TextRun({ text: ch, ...base, style: STYLE.sheetEmoji }));
    } else {
      buf += ch;
    }
  }
  if (buf) runs.push(new TextRun({ text: buf, ...base }));
  return runs.length ? runs : [new TextRun({ text, ...base })];
}

/** 原表可能在列名前另有一行标题。只重复明确标出的表头或统一加粗的列名。 */
function headerRows(grid) {
  const first = grid.cells.filter((cell) => cell.r === 0);
  const label = (cell) => cell.text.trim() && cell.rowSpan === 1;
  const header = (cells) => cells.length > 1 && cells.every((cell) => label(cell) && (cell.header || cell.bold));
  if (header(first)) return 1;
  if (first.every((c) => c.rowSpan === 1) && first.filter(label).length === 1 &&
      header(grid.cells.filter((cell) => cell.r === 1))) return 2;
  return 0;
}

function sheetParagraphs(cell, size) {
  const lines = [[]];
  for (const segment of cell.richText ?? [cell]) {
    const parts = segment.text.split(/\r?\n/);
    for (const [i, text] of parts.entries()) {
      if (i) lines.push([]);
      lines.at(-1).push(...splitEmojiRuns(text, segment));
    }
  }
  return lines.map((children) => new Paragraph({
    alignment: cell.align,
    style: STYLE.sheetCellSize(size),
    children,
  }));
}

function buildSheetFromHtml(html, ctx) {
  const grid = parseSheetHtml(html, { maxCols: 40, maxRows: Infinity });
  if (!grid) return null;
  const { colCount, rowCount, cells, covered } = grid;
  const wide = colCount >= 7;
  const available = (wide ? ctx.landscapeContentWidth : null) ?? ctx.pageContentWidth ?? 10106;
  const columns = Array.from({ length: colCount }, () => []);
  const byRow = Array.from({ length: rowCount }, () => []);
  for (const cell of cells) {
    if (cell.colSpan === 1 && cell.text.trim()) columns[cell.c].push(cell.text);
    byRow[cell.r][cell.c] = cell;
  }
  const colWidths = computeColumnWidths(columns, available, grid.colsPx, 10);
  const repeat = headerRows(grid);
  const rows = byRow.map((row, ri) => {
    const children = [];
    for (let ci = 0; ci < colCount; ci++) {
      // docx 自动补 vMerge，不能再次生成被合并覆盖的单元格。
      if (covered.has(ri + ',' + ci)) continue;
      const cell = row[ci];
      if (!cell) {
        children.push(new TableCell({ children: [new Paragraph({ style: STYLE.sheetCell, children: [] })] }));
        continue;
      }
      const size = Math.max(2, Math.min(1638, Math.round(cell.sizePt * 2)));
      ctx.sheetSizes.add(size);
      children.push(new TableCell({
        ...(cell.colSpan > 1 ? { columnSpan: cell.colSpan } : {}),
        ...(cell.rowSpan > 1 ? { rowSpan: cell.rowSpan } : {}),
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 30, bottom: 30, left: 60, right: 60 },
        ...(cell.bg ? { shading: { type: ShadingType.CLEAR, fill: cell.bg } } : {}),
        children: sheetParagraphs(cell, size),
      }));
    }
    return new TableRow({ cantSplit: true, tableHeader: ri < repeat || undefined, children });
  });

  const border = { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' };
  const table = new Table({
    rows,
    columnWidths: colWidths,
    layout: TableLayoutType.FIXED,
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: border,
      bottom: border,
      left: border,
      right: border,
      insideHorizontal: border,
      insideVertical: border,
    },
  });
  if (wide) {
    // 交给 build.js：把这个表格单独放进横向节
    table.__fdeLandscape = true;
  }
  return [table, new Paragraph({ children: [], style: STYLE.body })];
}

/**
 * 把 TSV 单元格数据建成 Word 原生表格。
 * 返回值：段落/表格数组；数据不合法时返回 null（调用方退回截图）。
 */
function buildSheetTable(tsv, ctx) {
  const rows = String(tsv)
    .replace(/\r/g, '')
    .split('\n')
    .filter((line) => line.length)
    .map((line) => line.split('\t'));
  if (!rows.length) return null;

  const colCount = Math.max(...rows.map((r) => r.length));
  if (colCount < 1 || colCount > 40 || rows.length > 400) return null;

  const columnTexts = Array.from({ length: colCount }, (_, ci) => rows.map((r) => (r[ci] ?? '').trim()));
  const widths = computeColumnWidths(columnTexts, ctx.pageContentWidth ?? 10106);
  const titleRow = colCount > 1 && rows[0].filter((text) => text.trim()).length === 1;

  const border = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
  const table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    rows: rows.map(
      (cells, rowIndex) =>
        new TableRow({
          cantSplit: true,
          tableHeader: rowIndex === 0 || (titleRow && rowIndex === 1) || undefined,
          children: (() => {
            // 首行只有一个非空单元格 → 视为跨列标题（飞书表格常见），合并成一格
            if (rowIndex === 0 && titleRow) {
              const title = (cells.find((c2) => (c2 ?? '').trim()) ?? '').trim();
              return [
                new TableCell({
                  columnSpan: colCount,
                  margins: { top: 40, bottom: 40, left: 80, right: 80 },
                  shading: { type: ShadingType.CLEAR, fill: 'EFF0F1' },
                  children: [
                    new Paragraph({
                      children: [new TextRun({ text: title, bold: true })],
                      style: STYLE.tableText,
                    }),
                  ],
                }),
              ];
            }
            return Array.from({ length: colCount }, (_, ci) => {
              const text = (cells[ci] ?? '').trim();
              return new TableCell({
              margins: { top: 40, bottom: 40, left: 80, right: 80 },
              ...(rowIndex === 0 ? { shading: { type: ShadingType.CLEAR, fill: 'EFF0F1' } } : {}),
                children: [
                  new Paragraph({
                    children: [new TextRun({ text })],
                    style: STYLE.tableText,
                  }),
                ],
              });
            });
          })(),
        }),
    ),
  });
  return [table, new Paragraph({ children: [], style: STYLE.body })];
}

export function renderSheet(node, ctx) {
  const token = node.data?.token ?? '';
  const resource = ctx.takeResource('sheet', node.id);
  const html = resource?.table?.html;
  const tsv = typeof resource?.table === 'string' ? resource.table : resource?.table?.tsv;
  const hasImage = Boolean(resource?.data);
  const landscape = hasImage && sheetLandscape(resource, ctx);

  // 用户可在面板选择内嵌表格的导出方式：
  //   'image'（默认）—— 截图，版式最忠实
  //   'table'        —— Word 原生表格，可编辑可搜索（需要先提取到单元格数据）
  //   'excel'       —— Word 里内嵌真 Excel 对象（预览图为整表截图，双击进 Excel）
  if (ctx.options?.embeddedSheet === 'excel') {
    if (html && resource?.data) {
      ctx.xlsxObjects = ctx.xlsxObjects ?? [];
      const index = ctx.xlsxObjects.length + 1;
      const { width, height } = imageSize(resource, ctx, landscape);
      ctx.xlsxObjects.push({
        index, html, name: node.data?.name || 'Sheet1', widthPt: width * 0.75, heightPt: height * 0.75,
      });
      return imageParagraph(resource, ctx, null, { landscape, name: sheetPreviewName(index) });
    }
    if (hasImage) ctx.report.degraded.push('· 未取到带样式的单元格数据，已保留截图');
  }

  if (ctx.options?.embeddedSheet === 'table') {
    // 优先用带样式的 HTML（底色/字色/字号/合并/列宽），退回纯文本 TSV
    if (html) {
      const built = buildSheetFromHtml(html, ctx);
      if (built) return built;
    }
    if (tsv) {
      const built = buildSheetTable(tsv, ctx);
      if (built) return built;
      // 数据拿到了但版心放不下/格式异常 → 继续走图片，下面会补一条降级说明
    } else if (hasImage) {
      ctx.report.degraded.push(t('sheetNoCellData', ctx.lang)());
    }
  }

  if (hasImage) return imageParagraph(resource, ctx, null, { landscape });

  ctx.report.degraded.push(t('sheetAsLink', ctx.lang)());
  return [
    new Paragraph({
      children: [
        new TextRun({ text: t('sheetLabel', ctx.lang)(), bold: true }),
        token
          ? new ExternalHyperlink({
              link: `https://${ctx.host}/docx/${ctx.objToken ?? ''}?sheet=${token}`,
              children: [new TextRun({ text: token, style: 'Hyperlink' })],
            })
          : new TextRun({ text: t('noToken', ctx.lang)() }),
      ],
      style: STYLE.body,
    }),
  ];
}

/** 画板 / 流程图 / 思维导图 */
export function renderWhiteboard(node, ctx) {
  const resource = ctx.takeResource('whiteboard', node.id);
  if (resource?.data) return imageParagraph(resource, ctx);
  ctx.report.degraded.push(t('whiteboardMissing', ctx.lang)());
  return [
    new Paragraph({
      children: [new TextRun({ text: t('whiteboardFallback', ctx.lang)(), italics: true, color: 'FF8800' })],
      style: STYLE.body,
    }),
  ];
}

/** 多维表格：以链接占位 */
export function renderBitable(node, ctx) {
  // 有预取数据就渲染成 Word 原生表格（表头灰底、跨页重复）；没有则退回链接卡片
  const data = ctx.bitables?.get?.(node.data?.token ?? '');
  if (data?.headers?.length) {
    const cols = data.headers.length;
    const wide = cols >= 7;
    const availableTw = wide
      ? (ctx.landscapeContentWidth ?? ctx.pageContentWidth ?? 10106)
      : (ctx.pageContentWidth ?? 10106);
    const cell = (text, header) =>
      new TableCell({
        children: [
          new Paragraph({
            style: STYLE.sheetCell,
            children: [new TextRun({ text: String(text ?? ''), bold: header })],
          }),
        ],
        shading: header ? { fill: 'F5F6F7' } : undefined,
        verticalAlign: VerticalAlign.CENTER,
      });
    const table = new Table({
      rows: [
        new TableRow({
          tableHeader: true,
          children: data.headers.map((h) => cell(h, true)),
        }),
        ...data.rows.map(
          (row) =>
            new TableRow({
              children: row.map((v) => cell(v, false)),
            }),
        ),
      ],
      width: { size: availableTw, type: WidthType.DXA },
      columnWidths: Array.from({ length: cols }, () => Math.floor(availableTw / cols)),
      layout: TableLayoutType.FIXED,
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
        left: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
        right: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
        insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
        insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'DEE0E3' },
      },
    });
    if (wide) table.__fdeLandscape = true;
    return [table];
  }

  // bitable / base_refer 的 token 形如 <baseToken>_<tableId>，
  // 第一个下划线之前是 base token；有 view_id 时一并带上，点开能落到相同视图
  const raw = node.data?.token ?? '';
  const token = raw.split('_')[0];
  const tableId = raw.includes('_') ? raw.split('_').slice(1).join('_') : '';
  const viewId = node.data?.view_id ?? '';
  const query = [tableId ? `table=${tableId}` : '', viewId ? `view=${viewId}` : '']
    .filter(Boolean)
    .join('&');
  const url = token ? `https://${ctx.host}/base/${token}${query ? `?${query}` : ''}` : '';

  ctx.report.degraded.push(t('bitableAsLink', ctx.lang)());
  return [
    new Paragraph({
      children: [
        new TextRun({ text: t('bitableLabel', ctx.lang)(), bold: true }),
        token
          ? new ExternalHyperlink({
              link: url,
              children: [new TextRun({ text: token, style: 'Hyperlink' })],
            })
          : new TextRun({ text: t('noToken', ctx.lang)() }),
      ],
      style: STYLE.body,
    }),
  ];
}

export { PX_TO_EMU };
