# PPTX 生成能力补齐计划（对标 ECMA-376 / ISO 29500）

> 范围：本库 `src/serializer/*`（生成端 `jsonToPptx` / `PPTXComposer` / `editPptx`）对照
> Office Open XML **PresentationML + DrawingML** 规范的能力差距。
> 每项独立实现，并配套 vitest 测试（生成端 XML 断言为主，必要时含 round-trip）。
>
> 状态图例：⬜ 未开始 · 🔧 实现中 · ✅ 已实现并测试通过
>
> **阅读须知**：每条任务标题的 ✅ 才是当前状态；标题下的「起点（实现前）」记录的是立项当时的差距，
> 属历史背景，**不是当前仍未实现**。审计表里的 ⚠️/❌ 同样是修复前快照，当前状态请看「当前状态」列。

---

## 阶段一：高频基础能力（ROI 最高）

### T1 ✅ 表格单元格边框线
- **规范**：`a:tcPr` 的 `a:lnL / a:lnR / a:lnT / a:lnB`（及 `lnTlToBr / lnBlToTr`）
- **起点（实现前）**：`buildTableCell`（`element-builders.ts:724`）完全不生成边框 → 所有表格单元格默认无框线
- **涉及文件**：`element-builders.ts`（类型 `SerializerTableCell` + `buildTableCell` + `buildTableElement`）、`pptx-document.ts`（`PptxTableCell` / `PptxTableElement`）、可选 `json-from-pptx.ts`（回读边框）
- **实现要点**：
  - 单元格新增 `border:{color?,width?}`（四边统一）与 `borders:{left?,right?,top?,bottom?}`（分边覆盖，值为 `CellBorder|'none'`）
  - 表格元素级（`type:'table'`）新增 `border` / `borders` 作为默认
  - 优先级：单元格分边 > 单元格统一 > 表格分边 > 表格统一
  - 每条边生成 `<a:ln w=ptToEmu(width)><a:solidFill><a:srgbClr val=.../></a:solidFill></a:ln>`，置于 `tcPr` 的 `ln*` 顺序位（`fill` 之前）
  - 宽度默认 1pt，颜色默认 `#000000`
- **验收**：
  - 指定 `border` 的单元格 XML 含 `a:lnL/a:lnR/a:lnT/a:lnB` 且 `w=` 与 `val=` 正确
  - 表格级 `border` 应用到未显式声明的单元格
  - `borders:{top:'none'}` 时不生成 `a:lnT`
  - 未声明任何边框时（兼容现状）不生成 `ln*` 节点
  - round-trip：`pptxToJson` 能回读 `border` 字段（补充 `json-from-pptx.ts`）

### T2 ✅ 形状渐变填充 + 透明度 + 阴影/发光
- **规范**：`a:gradFill`、`a:alpha`、`a:effectLst`（shadow/innerShdw/glow）
- **起点（实现前）**：形状 `fill` 仅 `solidFill`/`noFill`（`buildShapeElement:499`）；背景支持渐变但形状不支持（不对称）；`a:effectLst` 仅背景空壳
- **涉及文件**：`element-builders.ts`（形状填充分支）、`pptx-document.ts`（扩展 `PptxFill` / 形状特效字段）、`composer.ts`（链式 setter）
- **实现要点**：
  - `fill` 支持 `{type:'gradient', direction, stops}`、`{type:'solid', color, transparency}`
  - 形状新增 `effects?: { shadow?: {blur?,dist?,dir?,color?,alpha?}, glow?:{...} }`
  - 边框支持 `transparency` / 虚线 `dashType`
- **验收**：生成 `a:gradFill`/`a:alpha`/`a:effectLst` 节点；round-trip 回读

### T3 ✅ 文本编号列表 + 行距/段间距/缩进
- **规范**：`a:buAutoNum`、`a:pPr` 的 `lnSpc`/`spcBef`/`spcAft`/`marL`/`marR`/`indent`
- **起点（实现前）**：`buildParagraph`（`element-builders.ts:398`）仅 `buChar`/`buNone`，无编号、无行距缩进
- **涉及文件**：`element-builders.ts`、`pptx-document.ts`（`PptxParagraph` 扩展）、`composer.ts`
- **实现要点**：段落 `bullet` 支持 `'bullet'|'number'|{char?,type:'number',fmt?}`；段落级 `lineSpacing`/`spaceBefore`/`spaceAfter`/`indent`/`marL/marR`
- **验收**：生成 `a:buAutoNum`、`a:lnSpc`（百分比或 pt）、`a:marL` 等；round-trip 回读

### T4 ✅ 组合 grpSp（元素分组）
- **规范**：`p:grpSp` + `a:xfrm`（`chOff`/`chExt`）
- **起点（实现前）**：`buildSlideRoot`（`element-builders.ts:1042`）所有元素平铺，无分组 API
- **涉及文件**：`element-builders.ts`、`pptx-document.ts`、`composer.ts`（`.addGroup()`）
- **实现要点**：元素新增 `type:'group'`，含 `children`；递归 `buildElement`；坐标以 childExt 归一化
- **验收**：生成 `p:grpSp` 嵌套 `p:sp`；`chOff/chExt` 正确

---

## 阶段二：样式与媒体增强

### T5 ✅ 主题色引用 + 自定义主题
- **规范**：`a:schemeClr`、可写 `theme/themeN.xml`
- **起点（实现前）**：仅 `srgbClr` 绝对色；`PptxTheme`（`pptx-document.ts:323`）为宽松结构未实现；`templates.ts` 主题写死
- **实现要点**：`fill`/`color` 支持 `scheme:<dk1|accent1|...>`；`jsonToPptx` 接受 `theme` 覆盖或生成多主题
- **验收**：生成 `a:schemeClr`；自定义主题写入 `theme1.xml`

### T6 ✅ 形状图片填充 + 图案填充
- **规范**：`a:blipFill`（用于 `spPr`）、`a:pattFill`
- **起点（实现前）**：`blipFill` 仅用于图片与背景图片
- **实现要点**：形状 `fill` 支持 `{type:'image', data/src}`、`{type:'pattern', prst, fg, bg}`
- **验收**：生成 `a:blipFill`/`a:pattFill`

### T7 ✅ 形状几何调整值 avLst
- **规范**：`a:prstGeom/a:avLst`（圆角半径、箭头长度/宽度、星形尖角等）
- **起点（实现前）**：`avLst` 始终为空（`element-builders.ts:538`）
- **实现要点**：形状新增 `adjust?: Record<string,number>`（如 `rectRadius`、`arrowWidth`）
- **验收**：生成 `<a:avLst><a:gd name="adj" fmla="val N"/></a:avLst>`

### T8 ✅ 水平/垂直翻转
- **规范**：`a:xfrm@flipH`/`@flipV`
- **起点（实现前）**：`buildXfrm`（`element-builders.ts:329`）无 flip
- **实现要点**：元素新增 `flipH`/`flipV`
- **验收**：生成 `flipH="1"`

### T9 ✅ 文本框内边距 + 文字方向（竖排）
- **规范**：`a:bodyPr` 的 `lIns/rIns/tIns/bIns`、`@vert`
- **起点（实现前）**：`bodyPr` 固定 `wrap:'square'`，无内边距/方向
- **实现要点**：文本元素新增 `inset?`（`{l,r,t,b}` px）、`textDirection?`（如 `wordArtVertical`/`eaVertical`）
- **验收**：生成 `lIns="..."` 与 `@vert`

### T10 ✅ 单元格内边距 + 对角线边框 + 真实表格样式
- **规范**：`a:tcPr` 的 `lnTlToBr/lnBlToTr`、`a:tableCellInsets`、引用 `tableStyles.xml`
- **起点（实现前）**：无单元格内边距；`tableStyles.xml` 仅占位（`templates.ts:61`）
- **实现要点**：`borders` 支持对角线；单元格/表格 `inset`；`tblPr` 支持 `tableStyleId` 引用内置样式
- **验收**：生成对角线 `ln*`、`a:tableCellInsets`、`tableStyleId`

### T11 ✅ 图表类型与特性扩展
- **规范**：`c:doughnutChart/c:bubbleChart/c:radarChart/c:stockChart/c:surfaceChart/c:bar3DChart` 等；`c:dLbls`/`c:axTitle`/次坐标轴/趋势线/图例位置
- **起点（实现前）**：`buildChartXml`（`element-builders.ts:662`）仅 6 种基础类型
- **实现要点**：扩展 `chartType`；系列/轴/图例样式化；数据标签
- **gauge 仪表盘（2026-10-14 新增 ✅）**：OOXML 无原生 gauge 图表类型，`type:'gauge'` 用 `blockArc` 形状组合模拟**全环进度盘**（背景环 + 值环 + 中心文本）；值环扫掠比例 = clamp((value-min)/(max-min),0,1)（OOXML 角度 1/60000 度）；支持 `unit`/`label`/`thickness`/`color`/`textColor`/`labelColor` 等。解析端 round-trip 自动拆为独立 `blockArc` 形状 + 文本（符合预期）。
- **验收**：生成对应 `c:*` 节点与 `c:dLbls`；gauge 生成两个 `blockArc` 与中心数值文本（见 test/gauge-gen.test.ts）

### T12 ✅ 图片裁剪 + 调整/透明度
- **规范**：`a:blip` 的 `a:srcRect`、`a:alphaModFix`/`a:lum`、透明色 `a:biLevel`
- **起点（实现前）**：`buildImageElement`（`element-builders.ts:551`）无裁剪/调整
- **实现要点**：图片新增 `crop?`、`adjust?`（亮度/对比度/透明度）
- **验收**：生成 `a:srcRect`、`a:lum`

---

## 阶段三：高级特性

### T13 ✅ 动画 timing + 动作/触发器
- **规范**：`p:timing`（进入/强调/退出/路径）、`p:nvPr` 动作设置
- **起点（实现前）**：仅 `transition`，无 `p:timing`
- **实现要点**：幻灯片级 `animations?[]`；元素 `onClick` 动作
- **验收**：生成 `p:timing` 与 `a:hlinkClick`/动作

### T14 ✅ 切换时序/自动播放 + 隐藏幻灯片
- **规范**：`p:transition@advance`/`@advTm`、幻灯片 `show="0"`
- **起点（实现前）**：`buildTransition`（`element-builders.ts:980`）仅有 `spd`
- **实现要点**：`transition` 支持 `advanceOnClick`/`advanceTime`；幻灯片 `hidden`
- **验收**：生成 `advance` 属性

### T15 ✅ 视频/音频 media
- **规范**：`p:pic` + `p:nvPicPr` 媒体 + `ppt/media`
- **起点（实现前）**：README 标注 planned
- **实现要点**：元素 `type:'video'|'audio'`，引用媒体部件与 `Media` 关系
- **验收**：生成媒体部件与 `p:pic` 媒体节点

### T16 ✅ SmartArt / 图示创作
- **规范**：`p:graphicFrame` + `diagrams/*`
- **起点（实现前）**：语义层 `type:'diagram'` 生成 data/layout/colors/quickStyle 四件套（`__raw` 仍支持无损回退）
- **实现要点**：语义层 `type:'diagram'` 支持简单层级/列表式图示生成
- **验收**：生成 `diagrams/dataN.xml` + `layoutN.xml` + `colorsN.xml` + `quickStyleN.xml` 及其关系
- **布局定义（改进后）**：`layoutDef` 根节点顺序对齐微软原生部件（title/desc/catLst/sampData/styleData/clrData/layoutNode），算法与 `dgm:param` 位于 `layoutNode`，`colorsDef`/`styleDef` 为四类样式标签提供完整主题色与 `a:*Ref` 引用（测试 `test/diagram-layout-def.test.ts`）；视觉仍由 `dsp:drawing` 缓存保真。
- **当前实现**：`layoutDef` 根节点顺序对齐微软原生部件，算法与 `dgm:param` 位于 `layoutNode`；`colorsDef` / `dgm:styleDef` 为 `node/asst/doc/conn` 四类标签生成主题色列表与 `a:*Ref` 样式引用（测试 `diagram-layout-def.test.ts`）。视觉由 `dsp:drawing` 缓存保证。
- **剩余边界**：新建图示在 PowerPoint 内「重新布局」的最终表现依赖目标 Office 版本的严格校验，需真机验证；本库不内置微软原版 SmartArt 模板，编辑已有图示时直接复用原件 `__raw` 部件。

### T17 ✅ 多母版/多版式/占位符
- **规范**：`slideMaster`/`slideLayout` 多实例、`p:ph`（title/ftr/sldNum/dt）
- **起点（实现前）**：`templates.ts` 写死单一空白版式
- **实现要点**：`jsonToPptx` 可接收版式定义；幻灯片可指定 `layout`；生成标题/页脚/页码占位符
- **验收**：生成多个 `slideLayoutN.xml` 与 `p:ph`

### T18 ✅ 批注 comments
- **规范**：`ppt/comments/` + `p:cm`
- **实现要点**：幻灯片 `comments?[]`
- **验收**：生成 `commentsN.xml`

### T19 ✅ 字体嵌入 / 自定义属性 / 模板
- **规范**：`ppt/fonts`、`docProps/custom.xml`、`.potx`
- **实现要点**：`metadata` 扩展 custom props；可选字体嵌入
- **验收**：生成 `custom.xml` / 字体部件

---

## 真实状态核对（2026-10 代码审计）

> 原计划 T1–T19 全部标注 ✅，但逐项核对源码后，部分项为**「文档标注达标、代码实未达标」**。
> 下表标记真实状态，避免后续误判。
>
> **注意**：下表第 3 列 ⚠️/❌ 是 2026-10 审计当时的快照，**均已在后续修复**，仅作历史追溯；
> 请以第 4 列「当前状态」和顶部 T1–T19 的 ✅ 为准。commit 6095c10 补齐了
> T5（语义级主题 + 多 `themeN.xml`）、T13（真实 preset + 触发/延迟）、T14（`@advTm`/方向/音效）、
> T17（多母版/多版式/占位符真实生成），本轮又补齐 T14 属性名规范化、T19 解析端字体回读。
> T16 的 layoutDef/colorsDef/styleDef 结构已按原生部件补齐；剩余仅为 PowerPoint 真机重排表现的环境相关验证。

| 项 | 原标注 | 历史快照（2026-10，已修复） | 当前状态（2026-11 逐项复核） |
|----|--------|--------------------------|------------------------------|
| T5 主题色 | ✅ | ⚠️ 仅整串 XML，无语义级 `PptxTheme`、无多 `themeN.xml` | ✅ **已完全实现**：`buildThemeXml` 消费 `{colors,fonts}`；按母版去重写 `theme1..N.xml`，母版 rel 各指向自己的 theme（测试 `master-layout.test.ts` / `editor-roundtrip-theme.test.ts`） |
| T13 动画 | ✅ | ⚠️ 仅 4 种 preset，其余退化为 fade；无 presetId/触发/延迟 | ✅ **已完全实现**：~30 种 presetId 表，未命中名原样透传（不再收敛 fade）；`presetClass/presetId/presetSubtype` + `trigger`(onClick/withPrev/afterPrev) + `delay` + `repeat` 全部写出，解析端 `parseTiming` 回读（测试 `advanced-ooxml.test.ts`） |
| T14 切换时序 | ✅ | ⚠️ 仅 `@spd` + 12 子元素，缺 `@advTm`/点击/方向/音效 | ✅ **已完全实现**（本轮修正属性名 + 解析回读）：`@advTm`、`dir`、`p:snd` 早已写出；禁止点击切换的属性名由错误的 `advanceOnClick` 修正为 OOXML 规范的 **`advClick`**（PowerPoint 才认）；解析端新增 `advTm`/`advClick`/`dir` 回读（测试 `transition-roundtrip.test.ts` / `advanced-ooxml.test.ts`） |
| T16 SmartArt | ✅ | 📝 已知限制：布局四件套空骨架 | ✅ **结构已补齐并对齐原生部件**：`layoutDef` 根节点顺序与原生一致、算法参数位于 `layoutNode`；`colorsDef`/`styleDef` 为四类样式标签提供完整主题色与 `a:*Ref`（测试 `diagram-layout-def.test.ts`）；视觉由 `dsp:drawing` 缓存保真。Office 内重排表现需真机验证 |
| T17 多母版/版式/占位符 | ✅ | ❌ 虚假标注：写死单一空白版式 | ✅ **已完全实现**：多 `slideMasterN.xml` / `slideLayoutN.xml` 真实生成，`slide.layout` 指定版式，`buildPlaceholderSpXml` 写出 `p:ph`（title/ftr/sldNum/dt 等）（测试 `master-layout.test.ts`） |
| T19 字体嵌入/模板 | ✅ | ⚠️ 仅 custom.xml；字体/`.potx` 0 命中 | ✅ **已完全实现**（本轮补齐解析端）：`ppt/fonts/fontN.fntdata`（16 字节 XOR 混淆）+ `fontTable.xml` + Content-Types override 真实写出；`.potx` 由 `asTemplate` 切 `template.main+xml`；解析端 `buildStandardDocument` 回读 `fontTable.xml` + `fntdata` 并解混淆挂到 `doc.fonts`（测试 `embedded-font-roundtrip.test.ts`） |

> **当前结论**：T1–T19 均已实现并测试；T16 的布局/配色/快速样式三部件结构已按原生部件补齐并测试，剩余仅为 PowerPoint 真机重排表现的环境相关验证。T14 曾误用属性名、T19 解析端曾不回读，均于本轮修复。

### 本次已修复 / 新增（commit 6095c10）

**生成端**
- 连接线 `cxnSp`、OLE 嵌入 `p:oleObj`（含显示代理图）、公式 `m:oMath`（OMML via `mc:AlternateContent`）
- 切换：支持 `@advTm` / 点击切换 / 方向 / 音效；修正 `json-to-pptx.ts` 漏接 `buildTransition` 的 `ctx`
- 动画：透传真实 preset（不再收敛为 4 种）+ `presetClass`/`presetId`/触发(`onClick`/`withPrev`)/延迟/重复
- 图表：次坐标轴、坐标轴标题、网格线控制、趋势线
- 多母版 / 多版式 / 占位符（标题/页脚/页码/日期）真实生成 + `Content-Types` 配套 override
- 语义级主题（`{colors, fonts}`）+ 多版式 `layout` 指定
- 文档节 `p:sectionLst`、嵌入字体（`ppt/fonts` + `fontTable.xml`，含 OOXML 混淆）、备注母版、缩略图
- 形状 dispatch 兼容 `type` 为具体几何名（如 `rect`）与 `type:'shape'+shapeType` 两种写法；白名单补充 `rect` 基础几何

**解析端**
- 语义链路 `group` 不再扁平化：产出 `PptxGroupElement` 并递归保留嵌套层级（DFS 编号与生成端动画 `spid` 对齐）
- `video`/`audio` 不再退化为 `image`（识别 `p:pic` 下 `a:videoFile`/`a:audioFile`）
- 动画 `preset` 透传真实名称（不再收敛为 4 种）及类别/编号/延迟/重复

### 原「剩余已知限制」核对结果（2026-11 逐项审计 + 补齐）

> 原清单多数项在 commit 6095c10 及本轮已真实实现。下表为核对后的实际状态；SmartArt 生成端三部件结构已补齐，剩余为 PowerPoint 真机重排表现验证。

| 原列项 | 现状 | 依据 |
|---|---|---|
| OMML 公式解析 | ✅ 已实现（原描述过时） | `json-from-pptx.ts` 的 `extractMathFromSp` 解析 `m:oMath`/`m:oMathPara` → `type:'math'` 元素（保留 `omml` 本体），不再仅取 fallback 图 |
| 组合图 multi-plot | ✅ 已实现（2026-10） | 解析端 `extractChart` 写 `PptxChartElement.plots`（逐 `c:*Chart`）；生成端按 `plots` 长度 >=2 写多个图表节点，共享坐标轴、series `idx/order` 全局连续，并与嵌入工作簿对齐。约束：仅类目系图表可混排；scatter/bubble/stock/surface 不支持混排；次轴组合图请用顶层单类型 + `secondaryValueAxis` |
| `a:prstTxWarp` 艺术字 | ✅ 已实现 | 解析 `json-from-pptx.ts:482`、生成 `element-builders.ts` 写 `<a:prstTxWarp prst=…>` |
| 背景 `bgRef` 主题引用 | ✅ 已实现 | `resolveThemeBgRef`（`json-from-pptx.ts`）按主题 bgFillStyleLst 解析 idx/phClr/渐变/path |
| 切换 `p:snd` 声音 | ✅ 已实现 | 解析 `extractTransition` 写 `transition.sound`（内联音频 dataURL + name），生成 `buildTransition` 写 `p:sndAc/p:snd` |
| `a:path` 径向渐变（语义层） | ✅ 已实现 | `readSpPr` 识别 `a:path` → `gradientType:'radial'`；生成端 `buildFillNode` 写 `<a:path><a:fillToRect/>` |
| `a:path` 径向渐变（HTML/SVG 预览） | ✅ 本轮补齐 | `style.ts` 的 `getGradientFill` 标记 `radial`，`getSvgGradient` 输出 `<radialGradient>` + `gradientTransform`，形状 fill 引用 `url(#linGrd_*)` 无需改动 |
| `a:grpFill` 父级继承 | ✅ 本轮补齐 | 解析 `readSpPr` → `fill:{type:'group'}`、组合 `grpSpPr` fill 写入 `group.fill`；生成 `buildFillNode` 写 `<a:grpFill/>`、`buildGroupElement` 写组合级填充 |
| 备注进 HTML | ✅ 本轮补齐 | `pptxToHtml` 渲染 `.pptx-notes`（默认隐藏）+ section 上的 `data-notes`，跳过页码/日期占位符；语义层 `slide.notes` 早已有 |
| `.potx` 模板输出 | ✅ 本轮补齐 | `jsonToPptx(..., { asTemplate: true })` / `PPTXComposer.save({ asTemplate: true })` 把 presentation.xml 的 ContentType 切换为 `template.main+xml` |
| PDF 直排 chart/diagram/video | ✅ 本轮补齐 | 图表按首个数值系列画柱条、图示还原 `drawingN.xml` 缓存形状、视频画海报或占位框（测试 `pdf-special-elements.test.ts`） |
| SmartArt 完整布局引擎（T16） | ✅ 结构补齐 | `layoutDef` 根节点顺序与算法参数按原生部件生成，colorsDef/styleDef 四类标签完整；`dsp:drawing` 保证视觉；Office 内重排表现需真机验证 |

本轮新增回归测试：`test/notes-html.test.ts`、`test/radial-gradient.test.ts`、`test/group-fill.test.ts`、`test/potx-template.test.ts`、`test/convert-registry.test.ts`、`test/parser-api-edge.test.ts`、`test/diagram-layout-def.test.ts`、`test/pdf-special-elements.test.ts`、`test/compat-libreoffice.test.ts`（全量 57 文件 / 329 用例，312 通过、17 因缺少私有样例素材跳过）。

---

## 关联：格式转换链路（PPTX → DOCX / PDF / MD / HTML）

本计划的生成端字段同时也是 `src/convert/` 转换引擎的输入契约。转换保真对齐（2026-11）复用了下列已实现能力，排障时按此对应关系定位：

| 生成端能力 | 转换链路的消费点 |
|---|---|
| T1 表格单元格边框（`PptxTableCell.borders`） | `pptxToBlocks` 映射到 `DocxCellDetail.borders` → DOCX 单元格边框 / HTML 行内 `border-*` / PDF 四边 `drawLine`；颜色、线宽与 `none` 均保留 |
| T5 主题色（`schemeClr`）+ 多 `themeN.xml` | `pptxToBlocks` 用 `withThemeColors` 按「幻灯片→版式→母版→主题」链解析，DOCX/HTML/PDF 得到正确配色 |
| 文本 run（字号/颜色/粗体） | 标题块保留原 runs，DOCX 映射 `Heading 1`/`Heading 2` 时不再丢字号与颜色 |
| 元数据 / 文档属性 | 转换输出沿用 PPTX 自带元数据；DOCX 的 producer/creator 缺省写 `@fefeding/ppt-parser` |

转换引擎已插件化下沉到主库 `@fefeding/ppt-parser/convert`（注册表 + 四个内置转换器），VSCode 插件经 alias 复用同一份源码，端到端校验为 `cd vscode && npm run verify:convert`（31 项断言）。转换端不生成 OOXML，因此不在 T1–T19 的验收范围内；但若发现某个样式在转换后丢失，优先检查上表对应的生成端/解析端字段是否完整透传。

---

## 实现与测试约定
1. 每项从对应 `⬜` 改为 `🔧`（实现中）再到 `✅`（测试通过）。
2. 类型改动同步更新 `element-builders.ts`（生成端）与 `pptx-document.ts`（统一契约）；解析端如需 round-trip 回读，同步更新 `json-from-pptx.ts`。
3. 新增测试文件 `test/<feature>.test.ts`，断言生成的 OOXML 节点存在/属性正确，必要时做 `jsonToPptx` → `pptxToJson` round-trip。
4. 运行 `npm run test:run` 保证全量通过（不引入回归）。
