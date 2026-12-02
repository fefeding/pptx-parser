# @fefeding/ppt-parser

一个轻量级的 PPTX 解析库，让处理 PowerPoint 文件变得简单。基于纯 TypeScript 编写，零框架依赖，同时支持浏览器和 Node.js 环境。

## 特性

- **简单好用** — 只需几行代码即可解析和转换 PPTX 文件
- **不绑定框架** — 适用于任何 JavaScript/TypeScript 项目；运行时仅依赖文件与格式处理库（ZIP / DOCX / PDF / Markdown / HTML 解析）
- **双向转换** — 支持 PPTX 到 HTML 或 JSON 的解析，也能把 JSON（或链式 `PPTXComposer`）序列化回合法的 PPTX 文件
- **格式转换** — 通过可插拔转换器注册表（`@fefeding/ppt-parser/convert`）把 PPTX 导出为 DOCX / PDF / Markdown / HTML
- **元素丰富** — 文本、形状、表格、图片、图表等全面支持
- **智能单位转换** — 自动处理 EMU 到 PX 的单位转换
- **通用模块** — 同时支持 ESM 和 CommonJS
- **浏览器 & Node.js** — 两种环境均可无缝运行

## 在线示例

在线体验：[https://fefeding.github.io/pptx-parser/examples/index.html](https://fefeding.github.io/pptx-parser/examples/index.html)

## 安装

```bash
npm install @fefeding/ppt-parser
```

或直接下载 `dist` 目录下的文件在浏览器中使用。

## 快速开始

### 解析 PPTX 为 HTML

```javascript
import { pptxToHtml } from '@fefeding/ppt-parser';

const fileInput = document.querySelector('#ppt-upload');

fileInput.addEventListener('change', async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;

  const fileData = await file.arrayBuffer();
  const result = await pptxToHtml(fileData, {
    mediaProcess: true,
    themeProcess: true
  });

  // result.slides 包含解析后的幻灯片 HTML
  console.log('幻灯片数量:', result.slides.length);
  console.log('幻灯片尺寸:', result.slideSize);
  console.log('元数据:', result.metadata);
  console.log('图表:', result.charts);

  // 渲染所有幻灯片
  const container = document.getElementById('preview');
  result.slides.forEach(slide => {
    const div = document.createElement('div');
    div.innerHTML = slide.html;
    container.appendChild(div);
  });
  // 演讲者备注以隐藏的 <div class="pptx-notes" data-notes="…"> 输出，
  // 如需讲者视图可用 CSS 将其显示出来。
});
```

### 解析 PPTX 为 JSON

```javascript
import { pptxToJson } from '@fefeding/ppt-parser';

const result = await pptxToJson(fileData);
console.log('幻灯片数量:', result.slides.length);
console.log('幻灯片尺寸:', result.slideSize);
console.log('元数据:', result.metadata);
```

### 提取文件内容

```javascript
import { pptxToFiles } from '@fefeding/ppt-parser';

const result = await pptxToFiles(fileData);
console.log('文件列表:', result.files);
console.log('内容:', result.content);
```

## 序列化回 PPTX

### 链式构建（Composer）

```javascript
import { PPTXComposer } from '@fefeding/ppt-parser';

const composer = new PPTXComposer();
composer
  .title('My Deck')
  .author('me')
  .addSlide(slide => {
    slide.background('#ffffff');
    slide.addText(t => t.value('Hello World').x(100).y(80).fontSize(28).bold());
    slide.addShape({ shapeType: 'roundRect', x: 100, y: 400, width: 200, height: 80, fill: { color: '#4f46e5' } });
    slide.addImage({ data: dataUrl, x: 500, y: 400, width: 100, height: 100 });
  })
  .addSlide(slide => {
    // 超链接：外部 URL，或 '#N' 跳转到第 N 页
    slide.addText(t => t.runs([
      { text: 'External link', options: { href: 'https://example.com' } },
      { text: ' / ', options: {} },
      { text: 'Jump to slide 1', options: { href: '#1' } }
    ]).x(100).y(100));
  });

const data = await composer.save(); // Uint8Array
```

也支持对象式配置：`slide.addText({ text: 'Hi', x: 0, y: 0 })`。若要生成 PowerPoint 模板（`.potx`）而非演示文稿，给 `jsonToPptx` 或 `composer.save()` 传 `{ asTemplate: true }`——它会把 `presentation.xml` 的 ContentType 切换为 `template.main+xml`。

### JSON 转 PPTX

```javascript
import { jsonToPptx } from '@fefeding/ppt-parser';

const data = await jsonToPptx({
  metadata: { title: 'My Deck', author: 'me' },
  slideSize: { width: 1280, height: 720 },  // px，默认 16:9
  slides: [
    {
      background: '#ffffff',
      elements: [
        { type: 'text', x: 100, y: 80, width: 600, height: 60, text: 'Title\nSubtitle', fontSize: 24, color: '#1e293b' },
        { type: 'shape', shapeType: 'ellipse', x: 600, y: 300, width: 150, height: 150, fill: { color: '#ed7d31' }, line: { color: '#000', width: 1 } },
        { type: 'image', data: dataUrl, x: 100, y: 300, width: 200, height: 150 }
      ]
    }
  ]
});
```

支持的元素类型：`text`（多段落、run 内字号/颜色/粗体/斜体/下划线/字体、超链接、项目符号、编号列表、描边、阴影、动态字段）、预设形状（渐变/纯色/图片/图案填充、平铺/裁剪、阴影/发光、三维挤出、自定义几何）、图片（dataURL / base64 / 远程 `src`、裁剪/亮度/对比度/透明度）、表格（单元格边框/对角线/跨行跨列/合并/样式）、图表（2D/3D、多系列、趋势线、次坐标轴、逐点配色、网格线）、组合、图示（SmartArt）、连接线、视频/音频、OLE 嵌入对象、公式、批注、自定义文档属性等。

### 编辑已有 PPTX

```javascript
import { editPptx } from '@fefeding/ppt-parser';

const editor = await editPptx(fileData);
await editor.deleteSlide(2);                       // 删除第 2 页
await editor.moveSlide(1, 3);                      // 调整顺序
await editor.addSlide({ elements: [/* 同上的元素格式 */] });
await editor.setMetadata({ title: 'Updated', author: 'me' });
const updated = await editor.save();
```

生成的文件可经 `pptxToJson` / `pptxToHtml` 往返解析。

## 配置选项

```typescript
interface PptxParserOptions {
  // 是否处理媒体文件（图片等）
  mediaProcess?: boolean;

  // 主题处理方式
  themeProcess?: boolean | 'colorsAndImageOnly';

  // 幻灯片尺寸调整
  incSlide?: {
    width: number;
    height: number;
  };

  // 自定义样式表
  styleTable?: Record<string, { name: string; text: string; suffix?: string }>;

  // 回调函数
  callbacks?: {
    onFileStart?: () => void;
    onError?: (error: { type: string; message: string }) => void;
    onSlide?: (data: any, info: { slideNum: number; fileName: string }) => void;
    onThumbnail?: (thumbnail: string | null) => void;
    onSlideSize?: (slideSize: { width: number; height: number }) => void;
    onGlobalCSS?: (css: string) => void;
    onComplete?: (info: {
      executionTime: number;
      slideWidth: number;
      slideHeight: number;
      styleTable: any;
      settings: PptxParserOptions;
    }) => void;
  };
}
```

## Headless 编辑器内核

除命令式封装 `editPptx` 外，库内置一套**与 UI 完全无关**的编辑器内核（`src/editor`，已随包发布）。它把文档模型、PPTX 双向转换、编辑操作、图表渲染与元素几何从具体渲染层下沉到库本身，因此任意前端框架或自有 UI 都能直接复用同一套业务逻辑，无需重写。

```javascript
import {
  createStore, createActions, docFromPptx, docToPptx, renderChartSVG,
  elementRect, rotatedRect, effectMargin, absoluteElementRect, snapBox,
  normalizeDoc, normalizeElement, updateDiagramTexts, animDurationMs,
  base64ToBytes, bytesToBase64,
  EditorStore
} from '@fefeding/ppt-parser';

// 1) 创建无 UI 的文档状态（可选持久化：传入实现 getItem/setItem 的 storage 适配）
const store = createStore({ storage: localStorage });
const sem = await pptxToJson(fileData, { mode: 'semantic' });
store.setDoc(docFromPptx(sem.document));

// 2) 创建编辑操作（工厂函数，不依赖单例，便于多实例/测试）
const actions = createActions(store);
actions.addSlide({ elements: [/* 与上文一致的元素格式 */] });
actions.alignElements('hcenter');
actions.updateElement(id, { fill: { color: '#4f46e5' } });

// 3) 导出为 PPTX
const pptxDoc = docToPptx(store.doc);
const data = await jsonToPptx(pptxDoc);

// 4) 图表与几何（纯函数，宿主自行决定如何挂载）
const svg = renderChartSVG(chartElement); // 返回 SVG 字符串
const rect = elementRect(element);        // 元素实际矩形（组合取子元素并集）
```

核心 API：

- `createStore(options?)` → `EditorStore`：以公有属性 `doc` 持有文档，提供 `setDoc / update`，并可选持久化（传入 `storage` 适配 `getItem/setItem`）。
- `createActions(store)` → `EditorActions`：返回 `addSlide / deleteSelected / duplicateSelected / copySelected / paste / selectAll / nudge / zOrder / alignElements / distribute / groupSelection / ungroupSelection / toggleLock / toggleHidden / addSlide / duplicateSlide / deleteSlide / moveSlide / toggleSlideHidden / applyLayout / setBackground / setSlideSize / applyTheme / setNotes / applyTextStyleSel / setBackgroundImage / setElementGeo / resizeTable / updateElement / findInDoc / setTransition / addAnimation / updateAnimation / removeAnimation / moveAnimation`。`findInDoc(doc, id, slideIndex?)` 支持显式页码（异步对话框打开期间换页后仍能正确保存）；`updateElement(id, patch, { slideIndex? })` 透传同一选项。
- `docFromPptx(semanticDoc, { fileName? })` / `docToPptx(doc)`：编辑器文档 ↔ 标准 `PptxDocument` 的双向转换。`docFromPptx` 的标题优先级为 `core.xml 的 dc:title` > `fileName`（自动去扩展名）> `'导入的演示文稿'`；当原文件无标题元信息时，以文件名兜底，并在导出时一并写回 `core.xml`，保证来回一致。
- `renderChartSVG(chartEl)`：把图表元素渲染为 SVG 字符串（宿主决定如何挂载到 DOM）。
- `elementRect / rotatedRect / effectMargin / absoluteElementRect`：元素几何计算（组合并集矩形、旋转包围盒、阴影/发光外边距、相对某父级的绝对矩形）。
- `snapBox(box, others, size, zoom, tolerancePx?)` → `{ dx, dy, guides }`：智能吸附——把移动中的矩形对齐到兄弟元素与画布的边缘/中心；纯计算，不触碰 DOM。配套类型 `SnapBoxRect`、`SnapGuide`、`SnapResult` 均已导出。
- `animDurationMs(duration)` → `number`：动画时长/延迟归一（标准 JSON 秒 vs. OOXML 毫秒，`< 20` 视为秒），编辑器与预览端共用这一权威实现。
- `updateDiagramTexts(el, texts)` → `DiagramTextUpdate`：同时更新 SmartArt 的 `diagrams/dataN.xml`（语义 `el.texts`）与 `drawingN.xml`（缓存绘图形状）。只改 `el.texts` 不够——导出时 `__raw` 会原样回写。
- `base64ToBytes / bytesToBase64`：无重依赖的 base64 编解码（编辑器与转换引擎共用）；`stripDataUrl(dataUrl)` 去掉 `data:` 前缀（同样从包入口导出）。
- `normalizeDoc(doc)` / `normalizeElement(el)`：导入/合并后补齐缺省字段（`slideSize`、`elements`、`zIndex`、元素 `id`/`name` 等），确保文档完整。
- `EditorStore`（类型）：`createStore` 返回，结构为 `{ doc, setDoc, update, ... }`；通过 `doc` 属性读取当前文档。

## 格式转换（插件化）

通过 `@fefeding/ppt-parser/convert` 子路径，可把 PPTX 转成其它文档格式。转换引擎是一个**可插拔的转换器注册表**——内置 `docx`、`pdf`、`md`、`html` 四种，你也可以注册或覆盖自己的实现：

```javascript
import { convert, converters, registerConverter } from '@fefeding/ppt-parser/convert';

const docxBytes = await convert(pptxBytes, 'docx', { title: 'Deck', autoFont: true }); // Uint8Array
const markdown = await convert(pptxBytes, 'md');                                       // string

converters.list().map(c => c.id);      // ['docx', 'md', 'pdf', 'html']
registerConverter({
  id: 'my-format', ext: 'mf',
  async convert(input, options) { return /* Uint8Array | string */; }
});
```

- `convert(input, target, options)` — 按 `target` 分派到已注册的转换器；输入支持 `ArrayBuffer | Uint8Array | Buffer | Blob | base64 | data URL`。二进制目标返回 `Uint8Array`，文本目标返回 `string`。
- `registerConverter(converter)` / `converters`（`register/get/has/list/remove`）——运行时扩展或替换转换器。转换器形如 `{ id, ext, label?, convert(input, options) }`。
- 保真细节：DOCX 每张幻灯片插入分页（`slidePageBreak`），并把页面/小标题映射为 `Heading 1` / `Heading 2` 且保留原始 run 样式；表格单元格边框（颜色/线宽，含 `none`）从 PPTX 经块 IR 一路映射到 DOCX 单元格边框、HTML 行内 `border-*` CSS 与 PDF `drawLine` 四边；PDF/HTML 会按该页真实主题解析 `schemeClr`。中文 PDF 在 Node 下自动探测系统字体（浏览器调用方可显式传 `fonts`，仅接受 TTF——WOFF2/EOT 会被拒绝）。
- `convertPptx(input, target, options)` 仍是 `convert` 的向后兼容别名。细粒度转换器（`pptxToBlocks`、`blocksToMarkdown`、`pptxToSlideHtml`、`pptxToPdf` 等）是 `src/convert` 的内部构件，不属于公开子路径 API。

## 支持的元素

- **文本** — 多段落、run 内字号/颜色/粗体/斜体/下划线/字体、超链接（外部 URL 或 `#N` 跳转到第 N 页）、项目符号与编号列表、行距、缩进、文本框内边距、竖排文字方向、分栏、自动适配、艺术字变形、run 级描边与阴影、动态字段（页码/日期）
- **形状** — 全部预设几何（`rect`、`roundRect`、`ellipse`、`triangle`、`arrow`、`star5`、`foldedCorner` 等）；渐变（线性 + 径向 `a:path`）/ 纯色 / 图片 / 图案 / 继承组合填充（`a:grpFill`）；图片填充支持平铺（`tile`）与源矩形裁剪（`srcRect`）；线型、阴影与发光效果；几何调整（`avLst`）；水平/垂直翻转；自定义几何路径（`custGeom`）；三维挤出/斜面/相机/光照（`threeD`）
- **图片** — PNG、JPEG、GIF、BMP、WEBP、SVG；base64/dataURL 或远程 `src`；裁剪、亮度/对比度/透明度
- **表格** — 完整样式：单元格边框、对角线边框（`tlBr` / `blTr` / `both`）、单元格内边距、跨行跨列（`colSpan`/`rowSpan`）、合并（`hMerge`/`vMerge`）、填充、对齐、表格样式（`tableStyleId`）
- **图表** — 柱状/条形、折线、面积、饼/环、子母饼、散点、气泡、雷达、股票、曲面（2D 与 3D）；多系列、系列颜色、逐点配色（`pointColors`）、图例、数据标签、分组、`barDir`、`holeSize`、`ofPieType`、`bubble3D`、`wireframe`、三维视角（`view3D`）、次坐标轴、趋势线、网格线、坐标轴标题
- **组合** — `group` 元素，支持 `childrenCoordinates: 'local' | 'page' | 'relative'`；组合级填充，子元素可用 `fill: { type: 'group' }` 继承（`a:grpFill`）
- **图示** — SmartArt（list / hierarchy / process / cycle / pyramid），含缓存绘图形状与连接线
- **连接线** — `connector`（`straightConnector1` / `bentConnector3` / `curvedConnector2`），支持精确起止端点
- **媒体** — 视频（`mp4`/`m4v`）与音频（`m4a`/`mp3`），可选封面图
- **OLE** — 嵌入对象（Excel 表格等），可显示为图标
- **公式** — OMML 数学公式
- **幻灯片级** — 背景（纯色/渐变/图片）、切换（含声音/方向）、自动播放停留、动画（entr/exit/emph/path + 触发时机）、隐藏页、备注、批注、自定义文档属性
- **文档级** — 母版/版式/占位符、文档分节、嵌入字体（自动 XOR 混淆）、语义级主题（配色/字体）

## 平台使用方式

### 浏览器

```html
<script src="./dist/ppt-parser.browser.js"></script>
<script>
  const result = await pptxParser.pptxToHtml(fileData);
</script>
```

### Node.js

```javascript
const fs = require('fs');
const { pptxToHtml } = require('@fefeding/ppt-parser');

const buffer = fs.readFileSync('presentation.pptx');
const result = await pptxToHtml(buffer);
```

### Vue 示例

```vue
<script setup>
import { pptxToHtml } from '@fefeding/ppt-parser';

async function handleUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  const fileData = await file.arrayBuffer();
  const result = await pptxToHtml(fileData, {
    mediaProcess: true,
    themeProcess: true
  });

  slides.value = result.slides;
}
</script>
```

> 如需在 Vue 中渲染图表，请将 `examples/chart-lib/chart-renderer.js` 复制到项目中，并将 `echarts` 设为全局依赖。完整示例请参见 `examples/vue-demo` 目录。

## VSCode 插件

不想写代码？可以直接安装官方插件 **[PPTX Editor](https://marketplace.visualstudio.com/items?itemName=fefeding.vscode-pptx)**（[源码](https://github.com/fefeding/vscode-pptx)，MIT）——它正是基于上文「Headless 编辑器内核」（`createStore` / `docFromPptx` / `createActions` / `renderSlideInto`）构建的图形化编辑器，也是这套内核最大的实际应用场景。

安装：

```bash
code --install-extension fefeding.vscode-pptx
```

或在 VS Code 扩展面板搜索 `PPTX Editor`（扩展 ID：`fefeding.vscode-pptx`）。

主要能力：

- **默认打开 `.pptx`** — 已注册为 `*.pptx` 的默认自定义编辑器，在资源管理器里双击即可打开，无需安装 Office 等额外软件
- **幻灯片预览** — 用 `pptxToHtml` 按原始比例渲染每页（保真度最高）；左侧缩略图导航，支持「适应窗口」缩放与网格视图
- **可视化编辑** — 点选元素、拖动移动、拖拽把手缩放、拖拽旋转点旋转；属性面板可修改位置 / 尺寸 / 旋转、文本（内容 / 字号 / 颜色 / 对齐 / 粗体 / 斜体 / 下划线）、形状填充与描边、替换图片；可插入文本框、矩形与本地图片
- **线条编辑** — 连接线端点拖拽与顶点编辑（含贝塞尔控制点），靠近形状时自动吸附为连接点（glue），形状移动后自动跟随
- **页面操作** — 新增空白页、复制、删除、上移下移、设置背景色、锁定、隐藏、演讲者备注
- **排版功能** — 对齐 / 分布 / 组合 / 层级 / 查找替换
- **演示模式** — 按 `F5` 全屏放映，方向键 / 空格 / 单击翻页
- **保存与导出** — `Ctrl/Cmd+S` 保存；命令面板 `PPTX: Export Copy…` 导出副本、`PPTX: Discard Changes and Reload` 放弃修改并重新加载
- **格式转换** — 命令面板 `PPTX: Convert Document Format...`（DOCX / PDF / Markdown / HTML）；插件调用本库的 `@fefeding/ppt-parser/convert` 入口（同一注册表、同样的保真改进，与 Node/浏览器构建一致），带 60 秒超时与中文 PDF 字体自动探测
- **撤销 / 重做** — `Ctrl/Cmd+Z`、`Ctrl/Cmd+Y`

已知限制：SmartArt、OLE、公式等复杂对象以原始 OOXML（`__raw`）保留，布局不可可视化编辑（但 SmartArt **文字**可通过对话框编辑，底层调用 `updateDiagramTexts`）；保存时母版 / 版式会重写为单个空白版式，但文本、形状、图片、图表、表格等内容元素完整保留。

## 开发

```bash
# 克隆项目
git clone https://github.com/fefeding/pptx-parser.git
cd pptx-parser

# 安装依赖
npm install

# 开发模式
npm run dev

# 构建
npm run build

# 运行测试
npm test
```

VSCode 插件（`vscode/`）通过 alias 复用同一套源码，并自带转换端到端校验：

```bash
cd vscode
npm run verify:convert   # test-sample.pptx -> docx/pdf/md/html + 命令路径（31 项断言）
```

## TypeScript

本包内置 TypeScript 类型定义，所有接口和类型均从包入口导出。

## 浏览器兼容性

- Chrome >= 80
- Firefox >= 75
- Edge >= 80
- Safari >= 14

## 许可证

[MIT](LICENSE)

## AI 技能

本仓库在 [`skills/pptx-parser/`](skills/pptx-parser) 下提供了一份开箱即用的 AI 编程助手技能，同时也随 npm 包一起发布（`package.json` 的 `files` 中已包含 `skills`），因此任何依赖 `@fefeding/ppt-parser` 的项目都能直接获得它。

该技能完整描述了**把 PPTX 解析为 HTML / JSON / 标准 JSON、由 JSON 生成或编辑 PPTX、以及修复 OOXML 合规问题**的精确契约——包含可直接抄的元素配方、完整的字段参考，以及一份真实的「坑位清单」（例如 `tableCellInsets` 不是合法 OOXML、`a:lnTlToBr` 本身就是一条线、`tableStyleId` 必须在 `tableStyles.xml` 中有对应定义等）。

```
skills/pptx-parser/
├── SKILL.md                 # 入口：能力矩阵、快速上手、验证工作流、已知限制
├── references/
│   ├── api.md               # 全部导出 API 的签名、选项、返回结构
│   ├── json-schema.md       # PptxDocument 字段契约 + 单位换算
│   ├── cookbook.md          # 元素配方（文本/形状/图片/表格/图表/组合/图示/媒体/……）
│   └── ooxml-pitfalls.md    # 真实「被 PowerPoint/WPS 静默忽略」案例 + 自查清单
└── scripts/
    ├── pptx-info.mjs        # 打印文件概览（页数、元素、文本、元数据、图表）
    ├── pptx-to-html.mjs     # 渲染为自包含 HTML（Node 下需 jsdom）
    └── json-to-pptx.mjs     # JSON → PPTX，并支持 --check 往返自检
```

当你需要用代码预览、提取、生成或修改 PPTX 时，让 AI 助手读取 `skills/pptx-parser/SKILL.md`（或将其配置为一个技能）即可。

## 致谢

本项目受 [pptxjs](https://github.com/meshesha/pptxjs) 项目启发，感谢原作者提供的架构基础。
