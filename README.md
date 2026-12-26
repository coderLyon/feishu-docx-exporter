# 飞书文档导出 Word

将飞书（Lark）在线文档导出为高保真 `.docx` 的 Chrome 扩展（MV3）。导出的文档无水印、内容可编辑，标题、正文、表格、引用等均映射到统一的 Word 样式，后续修改样式即可全局生效。

扩展读取飞书的结构化块数据，将正文、列表和普通表格还原为可编辑的 Word 元素。图片、画板和以图片导出的内嵌电子表格通过页面采集。导出过程只发送只读请求。

---

## 安装

1. 在 [Releases](../../releases) 页面下载最新版本的 `feishu-docx-exporter-vX.Y.Z.zip`；
2. 解压到任意固定目录（安装后请勿删除该目录）；
3. 在 Chrome 或 Edge 地址栏打开 `chrome://extensions`（Edge 为 `edge://extensions`），启用右上角的「开发者模式」；
4. 点击「加载已解压的扩展程序」，选择解压后的目录（包含 `manifest.json` 的那一层）；
5. 打开任意飞书文档（`/wiki/*`、`/docx/*`），点击浏览器工具栏上的扩展图标，能弹出导出面板即表示安装成功。

> 图标未固定显示时，可点击工具栏的拼图按钮，把本扩展「固定」到工具栏。
> 在非飞书页面点击图标，扩展会通过系统通知提示应前往的页面位置。

安装后，扩展管理页会显示「读取和更改你在 feishu.cn 上的数据」以及「调试此浏览器」权限说明，用途见「权限与隐私」一节。

**升级**时将新版本解压到原目录，在 `chrome://extensions` 点击扩展的「重新加载」，然后刷新已打开的飞书文档页。

**卸载**：在扩展管理页点击「移除」，并删除上述目录。

## 使用

1. 打开要导出的飞书文档，点击浏览器工具栏上的扩展图标唤出导出面板（面板标题右侧显示当前版本号）；
2. 按需选择纸张、页边距、字体与内嵌表格方式，点击「开始导出」；
3. 导出过程中扩展会自动滚动全文以加载懒加载内容，此期间请勿切换标签页或手动滚动；
4. 在浏览器接管下载前，可点击「取消导出」停止任务并恢复原来的滚动位置。收起面板不会取消导出；
5. 浏览器确认下载完成后，面板显示实际文件名、路径、资源数量和降级项。同名文件自动改名，保留原文件。

切换到另一篇文档会停止当前采集。若面板提示无法确认下载，请先在浏览器下载列表中查看文件状态。

导出过程只发送只读请求，不会修改原文档。

### 导出选项

| 选项 | 说明 | 默认值 |
| --- | --- | --- |
| 纸张 | A4 / A3 / Letter | A4 |
| 页边距 | 标准（左右 900 twips）/ 窄 / 宽 | 标准 |
| 字体 | 微软雅黑 / 宋体 / 仿宋 / 楷体 | 微软雅黑 |
| 包含目录 | 插入 Word 目录域，打开后按 F9 更新 | 关闭 |
| 内嵌表格 | 图片（默认）/ 可编辑表格 / Excel 对象 | 图片 |
| 宽表横向页 | 宽高比大于 2.2 的表格单独使用横向页 | 关闭 |

三种内嵌表格方式的差异：

- **图片**（默认）采集完整表格，生成一张图片并等比缩放到一页。
- **可编辑表格**：生成 Word 原生表格，可检索、可调整字号，列数较多时自动回退为图片；
- **Excel 对象**使用整表图片作预览。在支持嵌入对象的桌面版 Word 和 Excel 中可双击编辑。工作簿样式和显示值取自复制结果。读取不到带样式的单元格数据时保留图片。

选项保存在浏览器 `localStorage`（键 `fde-options`），下次导出自动沿用。

## 输出效果

| 内容 | 处理方式 |
| --- | --- |
| 标题 | 文档标题和各级标题顶格左对齐。章节编号由 Word 自动维护。「附件 / 附录」类标题不参与编号 |
| 正文 | 首行缩进 2 字符，保留粗体、斜体、删除线、行内代码、高亮与超链接 |
| 列表 | 使用 Word 原生编号和项目符号，保留嵌套层级与分组编号 |
| 表格 | Word 原生表格，首行作为表头并跨页重复 |
| 引用 | 使用 Word 内置引用样式，保留左侧竖线与内部列表 |
| 代码块 | 等宽字体与浅灰底色，按 `language` 做语法着色，标题显示在代码块上方 |
| 附件 | 以 OLE 文件对象嵌入，可在支持的桌面版 Word 双击打开原文件。下载失败时在导出结果中提示 |
| 图片 / 画板 | 嵌入文档，每个完整图像等比缩放至一页 |
| 内嵌电子表格 | 单张完整图片（默认）/ Word 表格 / Excel 嵌入对象 |
| 多维表格 | Word 原生表格，表头灰底、跨页重复 |

所有带背景色的块在导出时会校验背景亮度，确保正文与背景的对比度适合打印。

## 文档索引

| 文档 | 内容 |
| --- | --- |
| [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) | 数据流、模块划分与关键设计决策（修改代码前建议阅读） |
| [docs/STYLE-SYSTEM.md](docs/STYLE-SYSTEM.md) | Word 样式体系、字号与行距映射、自定义样式的修改方式 |
| [docs/VERIFICATION.md](docs/VERIFICATION.md) | 验证体系、断言清单与验收结果 |
| [docs/WORKFLOW.md](docs/WORKFLOW.md) | 本机登录、测试、真实飞书验证和 GitHub 发布 |
| [docs/TOOLS.md](docs/TOOLS.md) | `tools/` 目录下脚本的用途与用法 |
| [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) | 常见问题与排查方法 |
| [docs/COMPARISON.md](docs/COMPARISON.md) | 与飞书官方「下载为 Word」的对比 |
| [docs/CHANGELOG.md](docs/CHANGELOG.md) | 版本更新日志 |
| [docs/THIRD-PARTY.md](docs/THIRD-PARTY.md) | 第三方依赖与许可声明 |
| [samples/README.md](samples/README.md) | 样本数据说明 |

## 开发

```bash
npm install
npm run build     # 使用 esbuild 打包到 dist/
npm run watch     # 监听文件变更并增量构建
npm run pack      # 打包为 zip（旧包自动备份至 output/zip-backup/）
npm test          # 使用仓库内示例执行 Word 结构与编号断言
npx playwright install chromium
npm run test:capture  # 验证长画板、视口分片和双向滚动表格
npm run test:extension  # 加载 dist/，用模拟文档验证扩展按钮、取消和实际下载
```

开发时加载 `dist/` 目录。修改代码后需在 `chrome://extensions` 点击「重新加载」，并刷新文档页，否则页面中运行的仍是旧版内容脚本。

### 本机交付流程

`npm run workflow -- verify` 执行离线测试、真实飞书导出、Word 校验和打包。使用 `npm run workflow -- release` 发布已经验证的版本。首次配置和发布参数见 [本机开发与发布](docs/WORKFLOW.md)。

### 常用命令

```bash
node tools/serve-chrome.mjs <文档URL>    # 启动常驻 Chrome 实例（供自动化使用）
node tools/export-run.mjs <runId> <URL>  # 加载扩展并执行一次真实导出
node tools/check-styles.mjs <docx>       # 样式与结构断言
node tools/docx2pdf.ps1 -Src <docx> -Dst <pdf>   # 通过 Word COM 转为 PDF
```

### 环境要求

- Node.js 22 或以上（构建）
- Chrome 137 或以上（该版本起禁用 `--load-extension`，自动化装载需使用 CDP `Extensions.loadUnpacked`）
- 视觉验证需要本机安装 Word（用于转 PDF）以及 Python `pymupdf`

## 权限与隐私

本项目为非官方第三方工具，与飞书官方无任何关联，不使用开放平台 API Key。

扩展申请的权限及用途：

| 权限 | 用途 |
| --- | --- |
| `host_permissions`（`*.feishu.cn`、`*.larkoffice.com`） | 读取当前用户正在浏览的文档数据 |
| `downloads` | 保存导出的 docx 文件，核对下载状态及最终路径 |
| `activeTab` | 直接读取画布失败时，采集当前标签页可见区域并裁切到目标块 |
| `notifications` | 当前页面无法使用扩展时提示如何打开文档 |
| `clipboardRead` | 读取内嵌表格的单元格内容 |
| `debugger` | 向内嵌表格发送真实鼠标与键盘事件，以触发其复制能力（表格由 canvas 渲染，无其他数据出口） |

数据处理方式：

- 只发送只读请求，不修改任何文档内容；
- 全部处理在本地浏览器内完成，不上传文档内容至任何第三方服务器；
- 不上传使用统计。导出选项和最近一次结果（文件名、资源计数、降级信息或错误）保存在当前站点的 `localStorage` 中；
- 文件通过浏览器原生下载保存。可编辑表格和 Excel 模式会调用复制操作，可能覆盖剪贴板内容。

## 许可

代码以 MIT 许可发布，详见 [LICENSE](LICENSE)。第三方依赖与许可见 [docs/THIRD-PARTY.md](docs/THIRD-PARTY.md)。

## 已知限制

1. 选择可编辑表格或 Excel 对象时，扩展通过浏览器调试接口触发飞书的复制操作。标签页同时开启开发者工具或文档禁止复制时，会回退为图片。Excel 对象使用复制结果重建工作簿，公式和部分高级格式可能只保留显示值。
2. 代码块着色依据语言规则生成，与在线文档的配色主题不完全一致。
3. 多维表格中的人员、附件等字段以文本形式呈现。
4. 画板须在页面完成渲染。超出采集预算或无法覆盖整个滚动范围时，导出面板会报告对应的缺失资源。
