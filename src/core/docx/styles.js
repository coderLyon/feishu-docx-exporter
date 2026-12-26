import { HEADING_REFERENCE } from './numbering.js';
/**
 * 段落 / 字符样式体系。
 *
 * 设计原则（r005）：**每类文本一种段落样式，段落上不写任何与之冲突的直接格式**。
 * 这样用户在 Word 里改一次「Fde 正文」样式，全文正文就跟着变，
 * 而不是被成百上千个 run 级 size/font 覆盖住。
 *
 * 行距统一单倍（SINGLE_LINE = line 240 / auto），只在这里定义一次。
 * 颜色：标题与序号纯黑 000000；蓝色 3370FF 只出现在三处白名单——
 *   ① Hyperlink 样式 ② @提及 ③ 引用块左边框（在线就是品牌蓝）。
 */
import { ShadingType } from 'docx';
import { FONT_SCHEMES, SINGLE_LINE, TYPO } from '../../shared/constants.js';

/** 样式 id 常量：渲染层只引用这里，不写字面量 */
export const STYLE = {
  normal: 'Normal',
  body: 'FdeBody',
  // 列表段落沿用 Word 内建的 ListParagraph id：
  // docx 对 bullet/numbering 段落会自动写 pStyle=ListParagraph，
  // 自定义 id 会导致一个 pPr 里出现两个 pStyle（Word 会判定文档损坏并修复），
  // 因此改为覆盖内建样式本身，列表就只有一种样式
  list: 'ListParagraph',
  /** 有序列表项（与正文分开，便于单独调整缩进/行距） */
  listOrdered: 'FdeListOrdered',
  /** 无序（项目符号）列表项 */
  listBullet: 'FdeListBullet',
  /** 待办列表项 */
  todo: 'FdeTodo',
  /** 标注块（高亮块）正文 */
  callout: 'FdeCallout',
  /** 附件名称 / 链接 */
  attachment: 'FdeAttachment',
  // 引用直接挂到 Word 内建的「引用」样式（id=Quote），用户在样式面板里改它即可
  quote: 'Quote',
  code: 'FdeCode',
  // 图片题注用 Word 内建「题注」(Caption)
  caption: 'Caption',
  // 代码块标题左对齐（飞书如此），图片题注才居中，两者不能共用一个样式
  codeCaption: 'FdeCodeCaption',
  tableText: 'FdeTableText',
  /** 图片 / 画板：Word 无对应内建样式，单独一类便于统一调整 */
  image: 'FdeImage',
  // 文档标题用 Word 内建「标题」(Title)
  title: 'Title',
  inlineCode: 'FdeInlineCode',
  heading: (level) => `FdeHeading${Math.min(9, Math.max(1, level))}`,
  sheetCell: 'FdeSheetCell',
  sheetCellSize: (size) => `FdeSheetCellSize${size}`,
  sheetEmoji: 'FdeSheetEmoji',
};

export const INK = '000000';
export const BODY_INK = '1F2329';
export const BRAND_BLUE = '3370FF';
const MUTED = '646A73';
/** 引用块主色：竖线与正文**同色**（用户要求；在线原为深色正文+浅灰竖线） */
export const QUOTE_INK = '646A73';
const CODE_FILL = 'F5F6F7';

const MONO = { ascii: 'Consolas', eastAsia: 'Consolas', hAnsi: 'Consolas', cs: 'Consolas' };

function runFont(font) {
  return { ascii: font.ascii, eastAsia: font.eastAsia, hAnsi: font.ascii, cs: font.ascii };
}

const spacing = (before = 0, after = 0) => ({ ...SINGLE_LINE, before, after });
const flushLeft = { alignment: 'left', indent: { left: 0, firstLine: 0 } };

/**
 * 生成 Document 的 styles 配置。
 * 中文必须显式指定 eastAsia，否则 Word 会回退成宋体。
 */
export function buildStyles(options, sheetSizes = []) {
  const font = FONT_SCHEMES[options.fontScheme] ?? FONT_SCHEMES.yahei;
  const bodyFont = runFont(font);

  /** 标题样式：name 用 "heading N"，docx 的目录生成靠 name 匹配层级 */
  const headingStyles = [1, 2, 3, 4, 5, 6, 7, 8, 9].map((level) => {
    const spec = TYPO.heading[level];
    return {
      id: STYLE.heading(level),
      // 样式库顺序：正文 → 各级标题 → 其他
      uiPriority: 3 + level,
      name: `heading ${level}`,
      quickFormat: true,
      // 回车后自动变正文：否则新建的下一段仍是标题，必须手动改样式
      next: STYLE.body,
      run: { font: bodyFont, size: spec.size, bold: true, color: INK },
      paragraph: {
        ...flushLeft,
        outlineLevel: level - 1,
        spacing: spacing(spec.before, spec.after),
        // 编号绑定在**样式**上：用户手动套用「标题 N」即自动带出对应层级编号，
        // 而不是依赖导出时逐段写入的 numPr
        numbering: { reference: HEADING_REFERENCE, level: level - 1 },
        // 标题必须与下一段同页：否则会出现「标题孤零零留在页底、内容翻到下一页」
        keepNext: true,
      },
    };
  });

  return {
    default: {
      document: {
        run: { font: bodyFont, size: TYPO.body.size, color: BODY_INK },
        paragraph: { spacing: spacing(TYPO.body.before, TYPO.body.after) },
      },
      hyperlink: {
        run: { color: BRAND_BLUE, underline: { type: 'single' } },
      },
    },

    paragraphStyles: [
      {
        id: STYLE.title,
        uiPriority: 11,
        name: '标题',
        quickFormat: true,
        run: { font: bodyFont, size: 45, bold: true, color: INK },
        paragraph: { ...flushLeft, spacing: spacing(0, 240) },
      },
      {
        // Normal 是文档的默认样式。首行缩进只应用到正文段落。
        id: STYLE.normal,
        name: 'Normal',
      },
      {
        id: STYLE.body,
        uiPriority: 1,
        name: '正文（首行缩进）',
        basedOn: STYLE.normal,
        quickFormat: true,
        run: { font: bodyFont, size: TYPO.body.size, color: BODY_INK },
        paragraph: {
          spacing: spacing(TYPO.body.before, TYPO.body.after),
          indent: { firstLine: TYPO.body.size * 20, firstLineChars: 200 },
        },
      },
      {
        // bullet / numbering 段落由 docx 自动应用，覆盖它以统一行距与字号
        id: STYLE.list,
        uiPriority: 19,
        name: '列表',
        quickFormat: true,
        run: { font: bodyFont, size: TYPO.body.size, color: BODY_INK },
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        // 有序列表：与正文同版式，单独成类便于用户只调列表缩进
        id: STYLE.listOrdered,
        uiPriority: 23,
        name: '有序列表',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.listBullet,
        uiPriority: 24,
        name: '无序列表',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.todo,
        uiPriority: 29,
        name: '待办',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.callout,
        uiPriority: 30,
        name: '标注块',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.attachment,
        uiPriority: 31,
        name: '附件',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.sheetCell,
        uiPriority: 22,
        name: '内嵌表格',
        quickFormat: true,
        basedOn: STYLE.tableText,
        paragraph: { spacing: spacing(0, 0) },
      },
      // 每种原表字号共用一个样式，用户可在 Word 里按字号批量调整。
      ...Array.from(sheetSizes, (size) => ({
        id: STYLE.sheetCellSize(size),
        name: `内嵌表格 ${size / 2} 磅`,
        basedOn: STYLE.sheetCell,
        uiPriority: 22,
        quickFormat: true,
        run: { size },
      })),
      {
        id: STYLE.image,
        uiPriority: 25,
        name: '图片',
        quickFormat: true,
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.tableText,
        uiPriority: 21,
        name: '表格文字',
        quickFormat: true,
        run: { font: bodyFont, size: TYPO.table.size, color: BODY_INK },
        paragraph: { spacing: spacing(0, 0) },
      },
      {
        id: STYLE.quote,
        uiPriority: 20,
        name: '引用',
        quickFormat: true,
        // 用户要求：引用正文与竖线保持同一颜色（值由 QUOTE_INK 统一控制）
        run: { font: bodyFont, size: TYPO.body.size, color: QUOTE_INK },
        paragraph: {
          // 引用块的竖线改由外层单格表格的左边框承载（见 renderQuoteContainer）：
          // 加在样式上会和列表编号的缩进打架，出现两条不对齐的竖线。
          // 段前段后与行距按飞书官方导出：before/after=120 twips，line=288 auto（1.2 倍）
          spacing: { before: 120, after: 120, line: 288, lineRule: 'auto' },
        },
      },
      {
        id: STYLE.code,
        uiPriority: 26,
        name: '代码',
        quickFormat: true,
        // eastAsia 也要写：代码块里常有中文注释，不写会回退宋体
        run: { font: MONO, size: 20, color: BODY_INK },
        paragraph: {
          spacing: spacing(0, 0),
          indent: { left: 120, right: 120 },
          shading: { type: ShadingType.CLEAR, fill: CODE_FILL },
        },
      },
      {
        id: STYLE.codeCaption,
        uiPriority: 27,
        name: '代码标题',
        quickFormat: true,
        run: { font: bodyFont, size: 18, color: MUTED, italics: true },
        paragraph: {
          // 代码块标题也要跟着代码块走，不能单独留在页底
          keepNext: true, spacing: spacing(40, 60), alignment: 'left' },
      },
      {
        id: STYLE.caption,
        uiPriority: 28,
        name: '题注',
        quickFormat: true,
        run: { font: bodyFont, size: 18, color: MUTED, italics: true },
        paragraph: { spacing: spacing(40, 120), alignment: 'center' },
      },
      ...headingStyles,
    ],

    characterStyles: [
      {
        id: STYLE.sheetEmoji,
        name: '内嵌表格符号',
        run: { font: 'Segoe UI Emoji' },
      },
      {
        id: STYLE.inlineCode,
        uiPriority: 40,
        name: 'Fde 行内代码',
        quickFormat: true,
        run: {
          font: MONO,
          color: BODY_INK,
          shading: { type: ShadingType.CLEAR, fill: 'F2F3F5' },
        },
      },
    ],
  };
}
