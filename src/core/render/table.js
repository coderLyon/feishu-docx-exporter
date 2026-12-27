/** 原生表格渲染：合并单元格、列宽、单元格内嵌块 */
import {
  BorderStyle,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  WidthType,
  VerticalAlign,
} from 'docx';
import { PX_TO_TWIP } from '../../shared/constants.js';
import { parseAttributedText } from '../text.js';
import { toHexColor } from '../../shared/util.js';
import { STYLE } from '../docx/styles.js';

// 黑色 + size 4（0.5pt，Word 默认粗细）：在线是浅灰，但用户要求 Word 里用默认黑框线
// 框线用黑色 0.5pt（用户明确要求；曾一度跟随官方导出改成浅灰 DEE0E3，被指出"框线丢了"，已改回）。
// 表头底纹沿用官方导出的 EFF0F1。
const TABLE_BORDER_COLOR = '000000';
const TABLE_HEADER_FILL = 'EFF0F1';
const BORDER = { style: BorderStyle.SINGLE, size: 4, color: TABLE_BORDER_COLOR };

/** 以 em 估算中文、英文和数字实际占用的宽度。 */
function textWidth(text) {
  let width = 0;
  for (const ch of text) {
    if (/[^\x00-\x7f]/.test(ch)) width += 1;
    else if (/[ilI.,:;() ]/.test(ch)) width += 0.33;
    else width += /[A-Z]/.test(ch) ? 0.66 : 0.56;
  }
  return width;
}

/** 保留原表比例，优先满足短标签和不可断单词的最小宽度，余量分给长文本。 */
export function computeColumnWidths(columnTexts, availableTwips, widthsPx = [], fontSizePt = 10.5) {
  if (!columnTexts.length) return [];
  const em = fontSizePt * 20;
  const padding = 14 * PX_TO_TWIP;
  const cols = columnTexts.map((texts, i) => {
    let longest = 0;
    let token = 0;
    let short = 0;
    for (const raw of texts) {
      const text = String(raw ?? '');
      const width = textWidth(text);
      longest = Math.max(longest, width);
      if (width <= 2) short++;
      for (const word of text.match(/[A-Za-z0-9_\-/.%:()\[\]]+/g) ?? []) {
        token = Math.max(token, textWidth(word));
      }
    }
    // 短标签列（序号、是否等）无需统一预留四个汉字。长标识符仍允许折行。
    const label = short > texts.length / 2 ? Math.min(4, textWidth(String(texts[0] ?? ''))) : longest <= 5 ? longest : 4;
    // 宽度本来就足够的编码列尽量容纳完整标识符。
    const tokenLimit = widthsPx[i] >= 150 ? 9.5 : 7.5;
    const floor = Math.max(2, label, Math.min(token, tokenLimit)) * em + padding;
    const source = widthsPx[i] > 0 ? widthsPx[i] * PX_TO_TWIP : longest * em + padding;
    return { floor, source, short: short > texts.length / 2 && token <= 2 };
  });
  const sourceTotal = cols.reduce((sum, c) => sum + c.source, 0);
  const floorTotal = cols.reduce((sum, c) => sum + c.floor, 0);
  const extra = cols.map((c) => Math.max(0, availableTwips * c.source / sourceTotal - c.floor));
  // 优先收回短列里的空白，保留长文本列的可用宽度。
  const required = extra.reduce((a, b) => a + b, 0) + floorTotal - availableTwips;
  const spare = extra.reduce((sum, n, i) => sum + (cols[i].short ? n : 0), 0);
  if (spare && required > 0) {
    for (const [i, c] of cols.entries()) {
      if (c.short) extra[i] *= Math.max(0, 1 - required / spare);
    }
  }
  const total = extra.reduce((a, b) => a + b, 0);
  // 以累计边界取整，保证总宽始终等于版心。
  let end = 0;
  return cols.map((c, i) => {
    const start = Math.round(end);
    end += floorTotal >= availableTwips ? availableTwips * c.floor / floorTotal
      : c.floor + (availableTwips - floorTotal) * (total ? extra[i] / total : 1 / cols.length);
    return Math.round(end) - start;
  });
}

/**
 * @param {Object} node table 块
 * @param {Object} ctx 渲染上下文
 */
export function renderTable(node, ctx) {
  const data = node.data ?? {};
  const columnsId = data.columns_id ?? [];
  const rowsId = data.rows_id ?? [];
  const cellSet = data.cell_set ?? {};
  const columnSet = data.column_set ?? {};

  if (!rowsId.length || !columnsId.length) return [];

  const widthsPx = columnsId.map((id) => columnSet[id]?.column_width ?? 120);

  // 逐列统计单元格文本，算出「不让长 token 折断」所需的列宽下限
  // 注意：表格单元格块**不在 blockSequence 里**（只在 blockMap 中），
  // 所以不能只用 ctx.byId —— 之前正是这里取不到文本，导致列宽估算退化成「按原比例」，
  // 长 token（devicePlanId / VARCHAR(64)）照样被拆行。
  const getData = (id) => {
    if (!id) return null;
    const node = ctx.byId.get(id);
    if (node?.data) return node.data;
    const raw = ctx.blockMap?.[id];
    return raw?.data ?? raw ?? null;
  };
  const textOf = (data) =>
    data?.text ? Object.values(data.text.initialAttributedTexts?.text ?? {}).join('') : '';

  const columnTexts = columnsId.map((cid) => {
    const texts = [];
    for (const rid of rowsId) {
      const info = cellSet[`${rid}${cid}`];
      if (info?.merge_info?.col_span > 1) continue;
      const cellData = getData(info?.block_id);
      if (!cellData) continue;
      const plain = textOf(cellData);
      if (plain) texts.push(plain);
      for (const child of cellData.children ?? []) {
        const childText = textOf(getData(child));
        if (childText) texts.push(childText);
      }
    }
    return texts;
  });
  const widths = computeColumnWidths(columnTexts, ctx.pageContentWidth, widthsPx);

  // 表头判据来自飞书数据本身：data.header_row === true 表示 rows_id[0] 是表头。
  // false 的表首行是「请求参数（HEAD）」这类跨列合并的分节行，按表头渲染会出错。
  // 字段缺失时保守兜底：首行无列向合并、且每个单元格都有内容才当表头。
  const firstRowCells = columnsId.map((cid) => cellSet[`${rowsId[0]}${cid}`]);
  const firstRowNoMerge = firstRowCells.every(
    (info) => Math.max(1, info?.merge_info?.col_span ?? 1) === 1,
  );
  const firstRowFilled = firstRowCells.every((info) => {
    const b = info?.block_id ? ctx.byId.get(info.block_id) : null;
    return Boolean(b && (b.data?.text || b.children?.length));
  });
  const hasHeader =
    data.header_row === true ||
    (data.header_row === undefined && firstRowNoMerge && firstRowFilled);

  // 含多个小节的表格：整行合并的小节名后跟一整行加粗列名。
  // 分节续表，防止翻页后把前一小节的列名重复在后一节上方。
  function startsSection(i) {
    if (columnsId.length < 2 || i + 2 >= rowsId.length || data.header_row != null) return false;
    const title = cellSet[rowsId[i] + columnsId[0]]?.merge_info;
    if (title?.col_span !== columnsId.length || title.row_span > 1) return false;
    return columnsId.every((cid) => {
      const info = cellSet[rowsId[i + 1] + cid];
      if (info?.merge_info?.row_span > 1 || info?.merge_info?.col_span > 1) return false;
      const cell = ctx.byId.get(info?.block_id);
      const runs = cell?.children?.flatMap((node) => parseAttributedText(node.data?.text))
        .filter((run) => run.text.trim());
      return runs?.length && runs.every((run) => run.bold);
    });
  }
  const sections = [0];
  const sectionHeaders = new Set();
  if (startsSection(0)) {
    for (let i = 0; i < rowsId.length; i++) {
      if (i && !startsSection(i)) continue;
      if (i) sections.push(i);
      sectionHeaders.add(i);
      sectionHeaders.add(i + 1);
    }
  }

  const covered = new Set();
  const rows = rowsId.map((rowId, rowIndex) => {
    const cells = [];

    for (let colIndex = 0; colIndex < columnsId.length; colIndex += 1) {
      const key = `${rowIndex}:${colIndex}`;
      if (covered.has(key)) continue;

      const info = cellSet[`${rowId}${columnsId[colIndex]}`];
      const rowSpan = Math.max(1, info?.merge_info?.row_span ?? 1);
      const colSpan = Math.max(1, info?.merge_info?.col_span ?? 1);

      for (let i = 0; i < rowSpan; i += 1) {
        for (let j = 0; j < colSpan; j += 1) {
          if (i || j) covered.add(`${rowIndex + i}:${colIndex + j}`);
        }
      }

      const cellWidth = widths.slice(colIndex, colIndex + colSpan).reduce((a, b) => a + b, 0);
      let children;
      const cellBlock = info?.block_id ? ctx.byId.get(info.block_id) : null;
      // 进入单元格：切换为表格专用字号/行距，并记录该列可用宽度。
      // 单元格里的图片必须按列宽缩放，否则会按版心宽度撑破表格（实测某文档图示列被拉成竖条）
      ctx.tableDepth += 1;
      const prevCellWidth = ctx.cellWidthPx;
      ctx.cellWidthPx = Math.round(cellWidth / PX_TO_TWIP);
      try {
        if (cellBlock && cellBlock.children?.length) {
          children = ctx.renderChildren(cellBlock.children, 0);
        } else {
          children = [new Paragraph({ children: [new TextRun({ text: '' })], style: STYLE.tableText })];
        }
      } finally {
        ctx.tableDepth -= 1;
        ctx.cellWidthPx = prevCellWidth;
      }
      if (!children.length) children.push(new Paragraph({ text: '', style: STYLE.tableText }));

      const fill = toHexColor(cellBlock?.data.background_color) ??
        (hasHeader && rowIndex === 0 ? TABLE_HEADER_FILL : undefined);
      const align = cellBlock?.data.vertical_align;
      cells.push(
        new TableCell({
          children,
          ...(rowSpan > 1 ? { rowSpan } : {}),
          ...(colSpan > 1 ? { columnSpan: colSpan } : {}),
          ...(fill ? { shading: { type: ShadingType.CLEAR, fill } } : {}),
          verticalAlign: align === 'middle' ? VerticalAlign.CENTER : align === 'bottom' ? VerticalAlign.BOTTOM : undefined,
          width: { size: cellWidth, type: WidthType.DXA },
          margins: { top: 60, bottom: 60, left: 80, right: 80 },
        }),
      );
    }

    if (!cells.length) cells.push(new Paragraph({ text: '', style: STYLE.tableText }));
    return new TableRow({
      // 一行不允许被劈成两半跨页（否则单元格文字会在页边界处截断）
      cantSplit: true,
      children: cells,
      tableHeader: (hasHeader && rowIndex === 0) || sectionHeaders.has(rowIndex) || undefined,
    });
  });

  return sections.flatMap((start, i) => [
    new Table({
      rows: rows.slice(start, sections[i + 1]),
      // 固定布局：columnWidths 才会被严格采用。
      // （试过 AUTOFIT：Word 会把「字段名称」「必输」这类短列表头压成竖排，
      //   实测反而更糟；AutoFit 只适合作为参考，最终仍要给出精确列宽）
      columnWidths: widths,
      layout: TableLayoutType.FIXED,
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: BORDER,
        bottom: BORDER,
        left: BORDER,
        right: BORDER,
        insideHorizontal: BORDER,
        insideVertical: BORDER,
      },
    }),
    new Paragraph({ text: '', style: STYLE.body }),
  ]);
}
