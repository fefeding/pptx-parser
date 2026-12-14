/**
 * 元素构建器模块
 *
 * 将幻灯片元素（文本/形状/图片）的 JSON 描述转换为 OOXML 节点。
 * 构建过程中通过 ctx 收集图片媒体文件与超链接关系，
 * 供上层（jsonToPptx / editPptx.addSlide）打包 zip 时使用。
 *
 * 支持的元素 JSON 格式：
 * - 文本：{ type:'text', x,y,width,height, text | runs | paragraphs,
 *          align, valign, fontSize(pt), color, bold, italic, underline, fontFace, href }
 * - 形状：{ type:'shape', shapeType:'rect'|'roundRect'|'ellipse'|..., x,y,width,height,
 *          fill:{color}|'none', line:{color,width(pt)}|'none', rotation(deg) }
 * - 图片：{ type:'image', x,y,width,height, data(dataURL/base64)|src(URL), extension, href }
 *
 * @module serializer/element-builders
 */

import { xmlNode, rawXml, pxToEmu, ptToSz, ptToEmu, degToRot, colorToHex, NS, escapeXml, type BuilderNode } from './xml-builder';
import { REL_TYPES, DEFAULT_TABLE_STYLE_ID } from './templates';
import type {
    PptxBackground, PptxTransition, PptxImageSrcRect, PptxImageTile,
    PptxTrendline, Pptx3D, PptxCustomGeometry, PptxAutofit, PptxGeometryPath, PptxGeometryCommand,
    PptxDiagramShape, PptxGradientFill, PptxChartPlot
} from '../types/pptx-document';

/**
 * OOXML 预设几何（ST_PresetGeometryType）白名单。
 * 序列化时若 shapeType 不在该集合内，则回退为 'rect'，避免写出非标准 prst 导致渲染端落入未实现分支。
 */
const PRESET_GEOMETRIES = new Set<string>([
    'accentBorderCallout1', 'accentBorderCallout2', 'accentBorderCallout3', 'accentCallout1', 'accentCallout2', 'accentCallout3',
    'actionButtonBackPrevious', 'actionButtonBeginning', 'actionButtonBlank', 'actionButtonDocument', 'actionButtonEnd',
    'actionButtonForwardNext', 'actionButtonHelp', 'actionButtonHome', 'actionButtonInformation', 'actionButtonMovie',
    'actionButtonReturn', 'actionButtonSound', 'arc', 'bentArrow', 'bentUpArrow', 'bevel', 'blockArc', 'bracePair',
    'bracketPair', 'callout1', 'callout2', 'callout3', 'can', 'chartPlus', 'chartStar', 'chartX', 'chevron', 'chord',
    'circularArrow', 'cloud', 'cloudCallout', 'corner', 'cube', 'curvedDownArrow', 'curvedLeftArrow', 'curvedRightArrow',
    'curvedUpArrow', 'decagon', 'diagonalStripe', 'diamond', 'dodecagon', 'donut', 'doubleWave', 'downArrow',
    'downArrowCallout', 'ellipse', 'ellipseRibbon', 'ellipseRibbon2', 'flowChartAlternateProcess', 'flowChartCollate', 'rect',
    'flowChartConnector', 'flowChartDecision', 'flowChartDelay', 'flowChartDisplay', 'flowChartDocument', 'flowChartExtract',
    'flowChartInputOutput', 'flowChartInternalStorage', 'flowChartMagneticDrum', 'flowChartMagneticTape', 'flowChartManualInput',
    'flowChartManualOperation', 'flowChartMerge', 'flowChartMultidocument', 'flowChartOfflineStorage', 'flowChartOnlineStorage',
    'flowChartOr', 'flowChartPredefinedProcess', 'flowChartPreparation', 'flowChartProcess', 'flowChartPunchedCard',
    'flowChartPunchedTape', 'flowChartSummingJunction', 'flowChartTerminator', 'folderTab', 'frame', 'funnel', 'gear6', 'gear9',
    'halfFrame', 'heart', 'heptagon', 'hexagon', 'homePlate', 'horizontalScroll', 'irregularSeal1', 'irregularSeal2',
    'leftArrow', 'leftArrowCallout', 'leftBrace', 'leftBracket', 'leftCircularArrow', 'leftRightArrow', 'leftRightArrowCallout',
    'leftRightCircularArrow', 'leftRightUpArrow', 'leftUpArrow', 'lightningBolt', 'line', 'lineInv', 'moon',
    'nonIsoscelesTrapezoid', 'notchedRightArrow', 'octagon', 'parallelogram', 'pentagon', 'pentagonBlock', 'pie', 'pieWedge',
    'plaque', 'plus', 'plusMinus', 'quadArrow', 'quadArrowCallout', 'rectangularCallout', 'ribbon', 'ribbon2', 'rightArrow',
    'rightArrowCallout', 'rightBrace', 'rightBracket', 'round1Rect', 'round2DiagRect', 'round2SameRect', 'roundRect',
    'rtTriangle', 'snip1Rect', 'snip2DiagRect', 'snip2SameRect', 'snipRoundRect', 'sun', 'swooshArrow', 'teardrop', 'trapezoid',
    'triangle', 'upArrow', 'upArrowCallout', 'upDownArrow', 'upDownArrowCallout', 'uturnArrow', 'verticalScroll', 'wave',
    'wedgeEllipseCallout', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'x', 'foldedCorner', 'smileyFace',
    // ECMA-376 ST_ShapeType 其余成员（此前缺失会被 normalizeShapeType 误回退成 rect）
    'flowChartMagneticDisk', 'noSmoking', 'softRound', 'star4', 'star5', 'star6', 'star7', 'star8', 'star10', 'star12',
    'star16', 'star24', 'star32', 'squareTabs', 'plaqueTabs', 'stripedRightArrow', 'folderCorner', 'flowChartData',
    'flowChartDirectAccessStorage', 'flowChartOffpageConnector', 'flowChartSort',
    'mathDivide', 'mathEqual', 'mathGreaterThan', 'mathLessThan', 'mathMinus', 'mathMultiply', 'mathNotEqual', 'mathPlus',
    // 连接线（p:cxnSp 专用几何；缺省会被 normalizeShapeType 回退成 rect）
    'straightConnector1',
    'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5',
    'curvedConnector2', 'curvedConnector3', 'curvedConnector4', 'curvedConnector5'
]);

/** 校验 shapeType 是否为合法 OOXML 预设几何，非法则回退 'rect' */
function normalizeShapeType(t?: string): string {
    if (!t) return 'rect';
    return PRESET_GEOMETRIES.has(t) ? t : 'rect';
}

/**
 * p:cNvPr 公共属性：替代文本 + 元素级隐藏（p:cNvPr@hidden="1"）。
 * hidden 元素保留在 package 内但放映/编辑视图不显示——与「从 spTree 移除」语义不同。
 */
function cNvPrAttrs(el: any, id: number | string, name: string): Record<string, unknown> {
    return {
        id,
        name,
        descr: el.descr || null,
        hidden: el.hidden ? 1 : null
    };
}

/** 关系记录（写入 slide rels） */
export interface SerializerRel {
    relId: string;
    type: string;
    target: string;
    external: boolean;
}
/** 媒体文件记录 */
export interface SerializerMedia {
    name: string;
    base64: string;
}
/** 图表嵌入工作簿的行列数据（用于生成 xlsx） */
export interface ChartWorkbookData {
    /** 表头行：系列名称（A1=系列名，B1/C1...=各列名） */
    headers: string[];
    /** 数据行：每行为 [cat, val1, val2, ...] 或 [x, y, size, ...] */
    rows: (string | number)[][];
}
/** 图表部件记录 */
export interface SerializerChart {
    name: string;
    xml: string;
    /** 嵌入工作簿数据（用于生成 WPS 兼容的 xlsx） */
    workbook?: ChartWorkbookData;
}
/** SmartArt 图示部件记录（data/layout/colors/quickStyle 四件套 + drawing，编号共享） */
export interface SerializerDiagram {
    /** 部件编号（与 dataN/layoutN/colorsN/quickStyleN/drawingN 的 N 一致） */
    index: number;
    dataXml: string;
    layoutXml: string;
    colorsXml: string;
    quickStyleXml: string;
    /** 缓存绘图部件 drawingN.xml（Microsoft 标准 dsp:drawing，含按布局算好的形状/填充/文字） */
    drawingXml: string;
}
/** SmartArt 图示节点（层级结构，叶子含 text） */
export interface DiagramNode {
    /** 节点文本 */
    text: string;
    /** 子节点（层级） */
    children?: DiagramNode[];
}
/** 解析端缓存的图示绘图形状（el.shapes，PptxDiagramShape 的别名） */
type DiagramShapeCache = PptxDiagramShape;
/**
 * __raw 回退所需的附属部件（如 SmartArt 的 diagrams/*.xml）
 * media=true 表示二进制资源（以 base64 落盘，走 Default 扩展名声明）
 */
export interface SerializerPart {
    path: string;
    content?: string;
    base64?: string;
    contentType: string;
    media?: boolean;
}
/** __raw 载荷：原始 OOXML 子树 + 其依赖的关系与部件 */
export interface SerializerRawPayload {
    /** 原始节点标签名（如 p:graphicFrame） */
    tag: string;
    /** tXml simplify 形态的节点内容 */
    node: unknown;
    /** 节点引用的关系：旧 rId → { type, target, external } */
    rels?: Record<string, { type: string; target: string; external?: boolean }>;
    /** 关系指向的部件内容（自包含，保证 round-trip 不丢件） */
    parts?: SerializerPart[];
}
/** 元素构建上下文：构建过程中收集 rels / media / charts / parts */
export interface SerializerContext {
    rels: SerializerRel[];
    media: SerializerMedia[];
    charts: SerializerChart[];
    diagrams: SerializerDiagram[];
    parts: SerializerPart[];
    nextElementId: number;
    /** 编辑模型元素 id → 本次生成的数字 id（连接线写 a:stCxn/a:endCxn 时需要） */
    idMap: Record<string, number>;
    nextRelId: number;
    mediaIndex: number;
    chartIndex: number;
    diagramIndex: number;
    /**
     * 本次生成引用到的表格样式 ID：用于在 tableStyles.xml 中补上等价定义，
     * 否则 WPS/PowerPoint 找不到该 GUID 会退化成「无样式无网格」
     */
    tableStyleIds?: Set<string>;
}
/** createElementContext 的选项 */
export interface ElementContextOptions {
    /** 媒体文件起始编号（避免与已有文件冲突） */
    startMediaIndex?: number;
    /** 图表部件起始编号（避免与已有部件冲突） */
    startChartIndex?: number;
    /** 图示部件起始编号（避免与已有部件冲突） */
    startDiagramIndex?: number;
}
/** 运行级样式（文本默认样式 / 单段 run 样式均使用） */
export interface RunStyle {
    align?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    /** 东亚字体（a:ea typeface），中文实际字形；缺省时不写 a:ea */
    fontFaceEa?: string;
    href?: string;
    lang?: string;
    /**
     * 字段类型（a:fld@type）：如 'slidenum'（页码）/ 'datetime'（日期）。
     * 设置后该 run 写出 <a:fld type id><a:rPr/><a:t>text</a:t></a:fld> 而非 <a:r>。
     */
    field?: string;
    /** 文字描边（a:ln）：'none' = 显式无描边；{ color, width } = 实线描边 */
    outline?: 'none' | { color?: string; width?: number };
    /** 文字外阴影（a:effectLst/a:outerShdw） */
    shadow?: { color?: string; blur?: number; x?: number; y?: number; alpha?: number };
    /** 基线偏移（上下标）：a:rPr@baseline，1/1000 百分比；>0 上标、<0 下标 */
    baseline?: number;
    /** 字符间距（字距）：a:rPr/a:spc，单位 px（正=加宽、负=紧缩） */
    spacing?: number;
    /** 删除线（a:rPr@strike） */
    strike?: boolean;
    /** 文本高亮（a:rPr/a:highlight）：#RRGGBB */
    highlight?: string;
    /** 着重号（a:rPr/a:em@type） */
    emphasisMark?: string;
    /** 小型大写（a:rPr@cap="small"） */
    smallCaps?: boolean;
}
/** 文本运行：{ text, options } 规范格式，或扁平简写格式 */
export interface TextRunSpec extends RunStyle {
    text?: string;
    options?: RunStyle;
}
/** 段落 */
export interface ParagraphSpec {
    text?: string;
    runs?: TextRunSpec[];
    align?: string;
    bullet?: boolean | string | { char?: string; type?: 'number' | 'bullet' | 'picture'; fmt?: string; start?: number; font?: string; sizePct?: number; color?: string; data?: string; extension?: string };
    lineSpacing?: number | { type: 'pt' | 'percent'; value: number };
    spaceBefore?: number;
    spaceAfter?: number;
    indentLeft?: number;
    indentRight?: number;
    indent?: number;
    /** 从右到左段落（a:pPr@rtl="1"） */
    rtl?: boolean;
    /** 列表层级（a:pPr@lvl，0=第一级） */
    level?: number;
}
/** 单元格/表格边框：颜色 + 线宽(pt) */
export interface CellBorder {
    color?: string;
    width?: number;
}
/** 分边边框：每边为 CellBorder 或 'none'（显式无该边） */
export interface TableBorders {
    left?: CellBorder | 'none';
    right?: CellBorder | 'none';
    top?: CellBorder | 'none';
    bottom?: CellBorder | 'none';
    /** 对角线边框：'tlBr'(左上-右下) / 'blTr'(左下-右上) / 'both' */
    diagonal?: 'tlBr' | 'blTr' | 'both';
}

/** 形状填充/边框/特效（供 SerializerElement 使用） */
export interface ShapeFillSolid { type?: 'solid'; color?: string; transparency?: number; }
export interface ShapeFillGradient {
    type: 'gradient';
    direction?: 'horizontal' | 'vertical' | 'diagonal';
    stops: { color: string; position: number }[];
    /** 渐变类型：缺省为线性（a:lin），'radial' 写 a:path */
    gradientType?: 'linear' | 'radial';
    /** 径向渐变路径（a:path@path）：circle / rect / shape */
    gradientPath?: string;
}
export interface ShapeFillImage {
    type: 'image'; data?: string; src?: string; extension?: string;
    /** 源图裁剪（a:srcRect），各边裁掉的比例，取值 0~1 */
    srcRect?: PptxImageSrcRect;
    /** 平铺（a:tile）：sx/sy 每格占图片的比例，tx/ty 偏移，取值 0~1；不传则拉伸铺满 */
    tile?: PptxImageTile;
}
export interface ShapeFillPattern { type: 'pattern'; prst: string; fg?: string; bg?: string; }
/** 跟随父组合填充（a:grpFill） */
export interface ShapeFillGroup { type: 'group'; }
export interface ShapeLineSpec { color?: string; width?: number; transparency?: number; dashType?: string; cap?: 'rnd' | 'flat' | 'sq'; }
export interface ShapeShadowSpec { type?: 'outer' | 'inner'; color?: string; blur?: number; distance?: number; angle?: number; transparency?: number; }
export interface ShapeGlowSpec { color?: string; blur?: number; }
export interface ShapeEffectsSpec { shadow?: ShapeShadowSpec | boolean; glow?: ShapeGlowSpec | boolean; }

/** 表格单元格 */
export interface SerializerTableCell {
    text?: string;
    paragraphs?: ParagraphSpec[];
    colSpan?: number;
    rowSpan?: number;
    /**
     * 被水平合并吞并（a:tcPr@hMerge="1"）。
     * OOXML 中被合并区域仍需保留单元格节点，否则 PowerPoint 打开会报结构错乱。
     */
    hMerge?: boolean;
    /** 被垂直合并吞并（a:tcPr@vMerge="1"） */
    vMerge?: boolean;
    fill?: string;
    /** 四边统一边框（优先于表格级默认） */
    border?: CellBorder;
    /** 分边边框（最高优先级，覆盖统一边框） */
    borders?: TableBorders;
    align?: string;
    /** 从右到左段落（a:pPr@rtl="1"）；单段单元格走 text 简写时用于补回 rtl */
    rtl?: boolean;
    valign?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    /** 单元格内边距（px）：{ l, r, t, b } */
    inset?: { l?: number; r?: number; t?: number; b?: number };
}
/** 表格行 */
export interface SerializerTableRow {
    height?: number;
    cells: SerializerTableCell[];
}
/** 图表系列 */
export interface ChartSeriesSpec {
    name?: string;
    /** 非散点图数值 */
    values?: number[];
    /** 散点图 x / y 值 */
    x?: number[];
    y?: number[];
    /** 股票图：开盘/最高/最低/收盘值（open/high/low/close） */
    open?: number[];
    high?: number[];
    low?: number[];
    close?: number[];
    color?: string;
    /** 逐点填充色（c:dPt）：下标对应 values，undefined 表示无覆盖；渐变时传 PptxGradientFill */
    pointColors?: (string | PptxGradientFill | undefined)[];
    /** 绑定到主/次数值轴（次坐标轴）；需图表级 secondaryValueAxis 配合 */
    axis?: 'primary' | 'secondary';
    /** 该系列是否显示数据标签（覆盖图表级 dataLabels） */
    dataLabels?: boolean;
    /** 该系列趋势线（c:trendline） */
    trendlines?: PptxTrendline[];
}
/** 幻灯片元素 JSON（text / shape / image / chart） */
export interface SerializerElement {
    type?: string;
    name?: string;
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    rotation?: number;
    /** 文本：直接文本 */
    text?: string;
    runs?: TextRunSpec[];
    paragraphs?: ParagraphSpec[];
    align?: string;
    valign?: string;
    /** 段落级默认样式（纯 text 模式透传给每个段落）：列表/行距/段间距/缩进 */
    bullet?: boolean | string | { char?: string; type?: 'number' | 'bullet' | 'picture'; fmt?: string; start?: number; font?: string; sizePct?: number; color?: string; data?: string; extension?: string };
    lineSpacing?: number | { type: 'pt' | 'percent'; value: number };
    spaceBefore?: number;
    spaceAfter?: number;
    indentLeft?: number;
    indentRight?: number;
    indent?: number;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    lang?: string;
    href?: string;
    /** 形状填充：颜色串 / {type:'solid',color,transparency} / {type:'gradient',...} / {type:'image',...} / {type:'pattern',prst} / 'none' / null */
    fill?: string | ShapeFillSolid | ShapeFillGradient | ShapeFillImage | ShapeFillPattern | ShapeFillGroup | null;
    /** 形状边框：{ color, width, transparency, dashType } / 'none' / null */
    line?: ShapeLineSpec | 'none' | null;
    /** 形状特效（阴影 / 发光） */
    effects?: ShapeEffectsSpec | null;
    shapeType?: string;
    /** 图片：dataURL / base64 / 远程 URL */
    data?: string;
    src?: string;
    extension?: string;
    /** 视频封面：{ data, src, extension }（仅媒体元素） */
    poster?: { data?: string; src?: string; extension?: string };
    chartType?: string;
    categories?: string[];
    series?: ChartSeriesSpec[];
    /**
     * 组合图（多 plot）：长度 >= 2 时生成端写出多个 c:*Chart 节点，共享同一组类目/数值轴；
     * 系列 idx/order 跨 plot 全局连续，数据引用列按 plot 顺序分配。
     * 仅支持类目系图表（bar/line/area 及 3D、pie/doughnut/ofPie、radar）；
     * 不支持 secondaryValueAxis（fail-fast）。
     */
    plots?: PptxChartPlot[];
    /** 图表区填充（c:chartSpace/c:spPr）：'none' 或 #RRGGBB；缺省透明 */
    spaceFill?: string;
    varyColors?: boolean;
    barDir?: string;
    title?: string;
    legend?: boolean;
    /** 图例位置（c:legend/c:legendPos@val）：b/r/t/l */
    legendPosition?: string;
    /** 图表数据标签：true=显示值，或细粒度控制各显示项 */
    dataLabels?: boolean | { showValue?: boolean; showPercent?: boolean; showSeries?: boolean; showCategory?: boolean };
    /** 图表分组/堆叠方式：bar 系默认 clustered，line/area 系默认 standard；支持 stacked / percentStacked */
    grouping?: string;
    /** 甜甜圈内径百分比（0-100，默认 50） */
    holeSize?: number;
    /** 折线/散点平滑线 */
    smooth?: boolean;
    /** 折线/散点数据标记 */
    marker?: boolean;
    /** 子母饼图（ofPieChart）第二绘图区类型，默认 pie */
    ofPieType?: string;
    /** 数值轴与数据标签的数字格式码（如 0.00% / #,##0） */
    numberFormat?: string;
    /** 气泡图：立体显示 */
    bubble3D?: boolean;
    /** 气泡图：显示负气泡 */
    showNegBubbles?: boolean;
    /** 气泡图：气泡缩放百分比（默认 100） */
    bubbleScale?: number;
    /** 曲面图：线框模式 */
    wireframe?: boolean;
    /** 分组（type:'group'）：子元素坐标体系。'local'=相对组左上角的局部坐标（OOXML 标准，默认）；'page'=页绝对坐标（构建时减 group 偏移做相对化）；'relative'=解析端已从 chOff/chExt 空间换算为相对组左上角偏移（生成端按 local 处理） */
    childrenCoordinates?: 'local' | 'page' | 'relative';
    /** 表格：行数据 */
    rows?: SerializerTableRow[];
    /** 表格：列宽（px，缺省均分） */
    colWidths?: number[];
    /** 表格：行高（px，缺省均分） */
    rowHeights?: number[];
    /** 表格级默认边框（四边统一） */
    border?: CellBorder;
    /** 表格级分边默认边框 */
    borders?: TableBorders;
    /** 分组：子元素列表（type:'group' 时） */
    children?: SerializerElement[];
    /** 水平翻转 */
    flipH?: boolean;
    /** 垂直翻转 */
    flipV?: boolean;
    /** 纯文本框标记（p:cNvSpPr@txBox="1"）。预览端对纯文本框在无 a:lnSpc 时兜底 line-height 1.3 */
    txBox?: boolean;
    /**
     * 几何调整值，key 必须是该预设形状在 OOXML 中的 gd 名（不是自拟别名），
     * 否则 PowerPoint/WPS 会忽略并回退到默认值。
     * 常见：roundRect/snip 用 `adj`；箭头/标注/星形用 `adj1`/`adj2`/`adj3`…
     * 例：{ adj: 25000 }、{ adj1: 50000, adj2: 40000 }（rightArrow 的箭身厚度与箭头长度）
     */
    adjust?: Record<string, number>;
    /** 东亚字体（a:ea typeface），中文实际字形；见 PptxTextRun.fontFaceEa */
    fontFaceEa?: string;
    /** 文本框内边距（px）：{ l, r, t, b } */
    inset?: { l?: number; r?: number; t?: number; b?: number };
    /**
     * 文字方向（a:bodyPr/@vert，ST_TextVerticalType）：'horz' | 'vert' | 'vert270' | 'wordArtVert' | 'eaVert' | 'mongolianVert' | 'wordArtVertRtl'（默认横排）。
     * 中文竖排用 'eaVert'，逐字堆积用 'wordArtVert'。非枚举值会被 PowerPoint/WPS 忽略（回退横排），因此这里会做归一/丢弃。
     */
    textDirection?: string;
    /** 图片裁剪（百分比 0-100）：{ l, r, t, b } */
    crop?: { l?: number; r?: number; t?: number; b?: number };
    /** 图片调整：{ brightness(-100..100), contrast(-100..100), transparency(0..100) } */
    imageAdjust?: { brightness?: number; contrast?: number; transparency?: number };
    /** 表格级单元格内边距（px）：{ l, r, t, b }（单元格未显式时继承） */
    tableInset?: { l?: number; r?: number; t?: number; b?: number };
    /** 表格级对角线边框：'tlBr' / 'blTr' / 'both' */
    tableDiagonal?: 'tlBr' | 'blTr' | 'both';
    /** 表格样式 ID（引用内置 tableStyles.xml） */
    tableStyleId?: string;
    /** SmartArt 图示类型：'list' | 'hierarchy' | 'process' | 'cycle' | 'pyramid' */
    diagramType?: string;
    /** SmartArt 图示节点（层级结构，叶子含 text，创作端） */
    nodes?: DiagramNode[];
    /** 图示数据部件文本（解析端，按文档顺序） */
    texts?: string[];
    /** 图示缓存绘图形状（解析端，见 PptxDiagramShape） */
    shapes?: PptxDiagramShape[];
    /**
     * SmartArt 重布局标记（relayoutDiagram() 自动设置）：置 true 后不走 __raw 无损透传，
     * 按 nodes/shapes 重建 diagrams 部件（data/drawing 重生成，
     * layout/colors/quickStyle 复用 __raw 原件保留 SmartArt 身份与样式）
     */
    relayout?: boolean;
    /** 原始 OOXML 载荷（解析端产出，语义层未覆盖时用于无损回写） */
    __raw?: unknown;
    /** 强制以 __raw 回写（即使 type 已受语义层支持） */
    rawFallback?: boolean;
    /**
     * 来自版式/母版的非占位符装饰形状（解析端为还原视觉一并导入，标记后置于元素列表最前）。
     * 它们不属于 slide 自身的 p:spTree，**生成端必须跳过**，否则会写进 slide XML，
     * 导致导出后与版式装饰重复渲染（同一图形出现两次），并破坏 round-trip 保真。
     */
    inherited?: boolean;
    /** 替代文本（无障碍，p:cNvPr@descr） */
    descr?: string;
    /** 连接线起点胶着到的形状：{ shapeId, site }（site: top/left/bottom/right…） */
    glueBegin?: { shapeId?: string; site?: string };
    /** 连接线终点胶着到的形状：{ shapeId, site } */
    glueEnd?: { shapeId?: string; site?: string };
    /** 分栏数（a:bodyPr@numCol，默认 1；需 >1 才写出） */
    numCol?: number;
    /** 是否从右向左排布列（a:bodyPr@rtlCol，影响 RTL 文本折行） */
    rtlCol?: boolean;
    /** 栏间距 pt（a:bodyPr@spcCol） */
    spcCol?: number;
    /** 文本框自动适配：'none'(a:noAutofit) / 'normal'(a:normAutofit) / 'shape'(a:spAutoFit) */
    autofit?: PptxAutofit;
    /** 字号缩放百分比（a:normAutofit@fontScale） */
    fontScale?: number;
    /** 行距缩减百分比（a:normAutofit@lnSpcReduction） */
    lnSpcReduction?: number;
    /** 艺术字变形预设（a:bodyPr/a:prstTxWarp@prst），如 'textArchUp' */
    prstTxWarp?: string;
    /** 自定义几何（a:custGeom）；指定时优先于 shapeType */
    custGeom?: PptxCustomGeometry;
    /** 三维属性（a:sp3d + a:scene3d） */
    threeD?: Pptx3D;
    /** 连接线（type:'connector'）起点（px），优先于 x/y 推导 */
    start?: { x: number; y: number };
    /** 连接线（type:'connector'）终点（px） */
    end?: { x: number; y: number };
    /** OLE 程序标识（p:oleObj@progId），如 'Excel.Sheet.12' */
    progId?: string;
    /** OLE 嵌入文件路径或部件名 */
    oleTarget?: string;
    /** OLE 显示为图标（p:oleObj@showAsIcon） */
    showAsIcon?: boolean;
    /** 公式 OMML XML（type:'math'） */
    omml?: string;
    /** 坐标轴标题（c:axTitle） */
    axisTitles?: { category?: string; value?: string; secondaryValue?: string };
    /** 启用次数值轴（配合系列 axis:'secondary'） */
    secondaryValueAxis?: boolean;
    /** 网格线（c:majorGridlines / c:minorGridlines） */
    gridlines?: { major?: boolean; minor?: boolean };
    // ---- gauge 仪表盘（type:'gauge'，OOXML 无原生类型，生成端用 blockArc 形状组合）----
    /** 仪表盘当前值（type:'gauge'） */
    value?: number;
    /** 仪表盘最小值（默认 0） */
    min?: number;
    /** 仪表盘最大值（默认 100） */
    max?: number;
    /** 仪表盘单位（如 '%'、'分'），追加在数值之后 */
    unit?: string;
    /** 仪表盘中心标签文本 */
    label?: string;
    /** 仪表盘背景环颜色（#RRGGBB，默认浅灰 D9D9D9） */
    backgroundColor?: string;
    /** 仪表盘环厚度占比 0~1（默认 0.25） */
    thickness?: number;
    /** 仪表盘是否显示中心数值（默认 true） */
    showValue?: boolean;
    /** 仪表盘中心数值文本颜色（默认 #333333） */
    textColor?: string;
    /** 仪表盘标签文本颜色（默认 #666666） */
    labelColor?: string;
    /** 仪表盘中心数值字号（px，默认按高度 18% 自适应） */
    valueFontSize?: number;
    /** 仪表盘标签字号（px，默认按高度 9% 自适应） */
    labelFontSize?: number;
}
/** 幻灯片 JSON */
export interface SerializerSlide {
    /** 使用的版式索引（0 基，按 masters[].layouts 展平后的顺序） */
    layout?: number;
    /** 背景：纯色串 / 渐变 / 图片（与 PptxBackground 同源） */
    background?: string | PptxBackground | null;
    /** 演讲者备注 */
    notes?: string;
    /** 过渡效果 */
    transition?: PptxTransition;
    /** 自动播放：停留毫秒后切换（设置后生成 p:timing 计时） */
    advanceTime?: number;
    /** 是否允许点击切换（默认 true；与 advanceTime 配合） */
    advanceOnClick?: boolean;
    /**
     * 元素动画。type 为 OOXML preset 名（'fade'/'flyIn'/'wipe'/'zoom'/'bounce'…），
     * presetClass 支持 entr(进入) / exit(退出) / emph(强调) / path(路径)。
     */
    animations?: Array<{
        /** 编辑器元素 id（生成端按 ctx.idMap 转成 spid）或 OOXML spid 字符串 / 兼容的数字下标 */
        target?: number | string;
        type?: string;
        duration?: number;
        presetClass?: string;
        presetId?: number;
        presetSubtype?: string | number;
        delay?: number;
        repeat?: number | 'indefinite';
        direction?: string;
        path?: string;
        trigger?: string | { type?: 'afterPrev' | 'withPrev' | 'onClick'; target?: number; delay?: number };
    }>;
    /** 隐藏幻灯片（show="0"） */
    hidden?: boolean;
    /** 幻灯片批注（生成 ppt/comments/commentsN.xml） */
    comments?: SerializerComment[];
    elements?: SerializerElement[];
}

/** 幻灯片批注（commentsN.xml 的 p:cm） */
export interface SerializerComment {
    /** 批注 id（p:cm@id） */
    id?: string;
    /** 是否已解决 */
    resolved?: boolean;
    /** 回复串 */
    replies?: { author?: string; text: string; dt?: string }[];
    /** 作者（用于 commentAuthors；缺省 'Author'） */
    author?: string;
    /** 批注正文 */
    text: string;
    /** 批注时间（ISO 8601）；缺省取当前时间 */
    dt?: string;
    /** 批注锚点位置（EMU）；缺省 1 英寸处 */
    pos?: { x?: number; y?: number };
}

/**
 * 创建元素构建上下文
 * @param {Object} [options]
 * @param {number} [options.startMediaIndex=0] - 媒体文件起始编号（避免与已有文件冲突）
 * @returns {Object} 构建上下文
 */
export function createElementContext(options: ElementContextOptions = {}): SerializerContext {
    return {
        /** 关系列表 {relId, type, target, external} */
        rels: ([] as SerializerRel[]),
        /** 媒体文件列表 {name, base64} */
        media: ([] as SerializerMedia[]),
        /** __raw 回退附属部件列表 */
        parts: ([] as SerializerPart[]),
        /** 幻灯片内元素自增 id（1 被 spTree 根占用） */
        nextElementId: 2,
        /** 编辑模型元素 id → 本次生成的数字 id（连接线写 a:stCxn/a:endCxn 时需要） */
        idMap: ({} as Record<string, number>),
        /** 关系自增 id（rId1 固定为版式引用） */
        nextRelId: 2,
        /** 媒体文件自增编号 */
        mediaIndex: options.startMediaIndex || 0,
        /** 图表部件列表 {name, xml}（生成后由上层写入 ppt/charts/） */
        charts: ([] as SerializerChart[]),
        /** 图表自增编号 */
        chartIndex: options.startChartIndex || 0,
        /** 图示部件列表（生成后由上层写入 ppt/diagrams/） */
        diagrams: ([] as SerializerDiagram[]),
        /** 图示自增编号 */
        diagramIndex: options.startDiagramIndex || 0,
        /** 引用到的表格样式 ID（供 tableStyles.xml 补定义） */
        tableStyleIds: new Set<string>()
    };
}

/**
 * 添加关系并返回关系 id
 * @param {Object} ctx - 构建上下文
 * @param {string} type - 关系类型（REL_TYPES 值）
 * @param {string} target - 目标路径
 * @param {boolean} [external=false] - 是否为外部链接
 * @returns {string} 关系 id（如 rId3）
 */
function addRelationship(ctx: SerializerContext, type: string, target: string, external?: boolean) {
    const relId = `rId${ctx.nextRelId++}`;
    ctx.rels.push({ relId, type, target, external: !!external });
    return relId;
}

/**
 * 分配幻灯片内元素 id，并登记「编辑模型元素 id → 数字 id」映射。
 * 连接线的 a:stCxn/a:endCxn 需要引用目标形状的数字 id，故必须记录映射。
 * @param ctx 构建上下文
 * @param el 元素（带 id 时登记映射）
 * @returns {number} 分配到的数字 id
 */
function assignId(ctx: SerializerContext, el: any): number {
    const id = ctx.nextElementId++;
    if (el && el.id != null) ctx.idMap[String(el.id)] = id;
    return id;
}

/**
 * 解析图片来源数据
 * @param {Object} el - 图片元素
 * @returns {Promise<{base64: string, ext: string}>} 图片数据
 */
async function resolveImageData(el: SerializerElement) {
    if (el.data) {
        const str = String(el.data);
        // 兼容任意 mime 的 dataURL（如非常规扩展名产生的 data:application/octet-stream;base64,...）
        const dataUrlMatch = str.match(/^data:([^;,]*);base64,(.+)$/is);
        if (dataUrlMatch) {
            return { base64: dataUrlMatch[2], ext: el.extension || mimeToExt(dataUrlMatch[1]) };
        }
        // 裸 base64
        return { base64: str, ext: el.extension || 'png' };
    }

    if (el.src) {
        if (!/^https?:\/\//i.test(String(el.src))) {
            // 非 URL（如包内相对路径）无法下载，给出明确报错而不是交给 fetch 失败
            throw new Error(`图片元素 src 不是可下载的 URL: ${el.src}。请改用 data（dataURL/base64）或绝对 http(s) 地址`);
        }
        if (typeof fetch !== 'function') {
            throw new Error(`无法获取远程图片 ${el.src}：当前环境不支持 fetch。请将图片下载后以 data(base64/dataURL) 方式提供`);
        }
        const resp = await fetch(el.src);
        if (!resp.ok) {
            throw new Error(`下载远程图片失败: ${el.src} (HTTP ${resp.status})`);
        }
        const buffer = await resp.arrayBuffer();
        const base64 = arrayBufferToBase64(buffer);
        const mimeFromHeader = (resp.headers.get('content-type') || '').match(/^image\/([a-z0-9.+-]+)/i);
        let ext = mimeFromHeader ? mimeFromHeader[1].toLowerCase() : null;
        if (ext === 'jpg') ext = 'jpeg';
        if (ext === 'svg+xml') ext = 'svg';
        return { base64, ext: el.extension || ext || guessExtFromUrl(el.src) || 'png' };
    }

    throw new Error("图片元素需要提供 data（dataURL/base64）或 src（远程 URL）字段");
}

/**
 * mime 类型 → 文件扩展名（未知 mime 回退 png）
 * @param {string} mime - mime 类型，如 image/png
 * @returns {string} 扩展名（不含点）
 */
function mimeToExt(mime: string): string {
    const map: Record<string, string> = {
        'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif',
        'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/tiff': 'tiff', 'image/webp': 'webp',
        'image/x-icon': 'ico', 'image/vnd.microsoft.icon': 'ico',
        'image/x-emf': 'emf', 'image/x-wmf': 'wmf'
    };
    const m = String(mime || '').toLowerCase().trim();
    if (map[m]) return map[m];
    const sub = m.split('/')[1];
    if (!sub) return 'png';
    return sub.replace(/\+.*$/, '').replace(/^x-/, '');
}

/**
 * 从 URL 猜测图片扩展名
 * @param {string} url - 图片 URL
 * @returns {string|null} 扩展名
 */
function guessExtFromUrl(url: string) {
    const match = String(url).split('?')[0].match(/\.([a-z0-9]+)$/i);
    return match ? match[1].toLowerCase() : null;
}

/**
 * ArrayBuffer 转 base64（兼容浏览器与 Node）
 * @param {ArrayBuffer} buffer - 二进制数据
 * @returns {string} base64 字符串
 */
function arrayBufferToBase64(buffer: ArrayBuffer) {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
        binary += String.fromCharCode.apply(null, Array.from(bytes.subarray(i, i + chunk)));
    }
    if (typeof btoa === 'function') {
        return btoa(binary);
    }
    return Buffer.from(bytes).toString('base64');
}

/**
 * 构建位置节点（a:xfrm / p:xfrm）
 * @param {Object} el - 含 x/y/width/height/rotation 的元素
 * @param {string} tag - 节点标签：p:sp/cxnSp 内用 a:xfrm；p:graphicFrame 下必须是 p:xfrm（ECMA-376）
 * @returns {Object} xfrm 节点
 */
function buildXfrm(el: SerializerElement, tag: 'a:xfrm' | 'p:xfrm' = 'a:xfrm') {
    const xfrmAttrs: Record<string, number | string | null> = { rot: el.rotation ? degToRot(el.rotation) : null };

    // 连接线：用起点/终点推导包围盒，方向由 flipH/flipV 表达（OOXML cxnSp 语义）
    if (el.start && el.end) {
        const sx = el.start.x ?? 0;
        const sy = el.start.y ?? 0;
        const ex = el.end.x ?? 0;
        const ey = el.end.y ?? 0;
        const flipH = ex < sx;
        const flipV = ey < sy;
        if (flipH || el.flipH) xfrmAttrs.flipH = 1;
        if (flipV || el.flipV) xfrmAttrs.flipV = 1;
        return xmlNode(tag,
            xfrmAttrs,
            xmlNode('a:off', { x: pxToEmu(Math.min(sx, ex)), y: pxToEmu(Math.min(sy, ey)) }),
            xmlNode('a:ext', { cx: pxToEmu(Math.abs(ex - sx)), cy: pxToEmu(Math.abs(ey - sy)) })
        );
    }

    if (el.flipH) xfrmAttrs.flipH = 1;
    if (el.flipV) xfrmAttrs.flipV = 1;
    return xmlNode(tag,
        xfrmAttrs,
        xmlNode('a:off', { x: pxToEmu(el.x || 0), y: pxToEmu(el.y || 0) }),
        xmlNode('a:ext', { cx: pxToEmu(el.width || 0), cy: pxToEmu(el.height || 0) })
    );
}

/**
 * 构建超链接 rPr 子节点
 * @param {Object} ctx - 构建上下文
 * @param {string} href - 链接（http(s):// 外部；'#N' 内部跳转到第 N 页）
 * @returns {Object|null} a:hlinkClick 节点
 */
function buildHyperlink(ctx: SerializerContext, href: string | undefined) {
    if (!href) return null;
    const internalMatch = String(href).match(/^#(\d+)$/);
    if (internalMatch) {
        // 内部跳转：指向对应 slide 部件（slide rels 位于 ppt/slides/_rels/，同目录相对路径）
        const relId = addRelationship(ctx, REL_TYPES.slide, `slide${internalMatch[1]}.xml`);
        return xmlNode('a:hlinkClick', { 'r:id': relId, action: 'ppaction://hlinksldjump' });
    }
    const relId = addRelationship(ctx, REL_TYPES.hyperlink, String(href), true);
    return xmlNode('a:hlinkClick', { 'r:id': relId });
}

/**
 * 构建文本运行（a:r）
 * @param {Object} ctx - 构建上下文
 * @param {string} text - 运行文本
 * @param {Object} opts - 运行选项（fontSize/color/bold/italic/underline/fontFace/href）
 * @returns {Object} a:r 节点
 */
function buildTextRun(ctx: SerializerContext, text: string | undefined, opts: RunStyle = {}) {
    const rPrChildren = [];

    if (opts.color) {
        rPrChildren.push(xmlNode('a:solidFill', colorNode(opts.color)));
    }
    if (opts.fontFace) {
        rPrChildren.push(xmlNode('a:latin', { typeface: opts.fontFace }));
    }
    // 东亚字体（a:ea）：中文实际使用的字形。必须与 a:latin 分开写出，
    // 否则中文会回退到系统默认字体（宋体/黑体），与源文件不一致。
    if (opts.fontFaceEa) {
        rPrChildren.push(xmlNode('a:ea', { typeface: opts.fontFaceEa }));
    }
    // 文字描边（a:ln）：OOXML 中 a:rPr 下 a:ln 在 solidFill 之后
    if (opts.outline) {
        if (opts.outline === 'none') {
            rPrChildren.push(xmlNode('a:ln', null, xmlNode('a:noFill')));
        } else {
            const w = opts.outline.width != null ? ptToEmu(opts.outline.width) : 9525;
            const lnChildren = [];
            if (opts.outline.color) lnChildren.push(xmlNode('a:solidFill', colorNode(opts.outline.color)));
            rPrChildren.push(xmlNode('a:ln', { w }, ...lnChildren));
        }
    }
    // 文字外阴影（a:effectLst/a:outerShdw）
    if (opts.shadow && typeof opts.shadow === 'object') {
        const s = opts.shadow;
        const x = s.x || 0, y = s.y || 0;
        const dist = Math.round(Math.sqrt(x * x + y * y) * 12700); // pt → EMU
        const dir = Math.round(Math.atan2(y, x) * 60000 / Math.PI * 180);
        const blurRad = Math.round((s.blur || 0) * 12700);
        const shdwAttrs: Record<string, number | string | null> = { dist, dir, blurRad };
        const shdwChildren: BuilderNode[] = [];
        if (s.color) {
            const clr = colorNode(s.color);
            if (s.alpha != null) {
                // alpha: 0~1 → 百分比千分之一（100% = 100000）
                clr.children = [...(clr.children ?? []), xmlNode('a:alpha', { val: Math.round(s.alpha * 100000) })];
            }
            shdwChildren.push(clr);
        }
        rPrChildren.push(xmlNode('a:effectLst', null, xmlNode('a:outerShdw', shdwAttrs, ...shdwChildren)));
    }
    // 文本高亮（a:rPr/a:highlight）：背景色块
    if (opts.highlight) {
        rPrChildren.push(xmlNode('a:highlight', colorNode(opts.highlight)));
    }
    // 着重号（a:rPr/a:em@type）
    if (opts.emphasisMark) {
        rPrChildren.push(xmlNode('a:em', { type: opts.emphasisMark }));
    }
    const hlink = buildHyperlink(ctx, opts.href);
    if (hlink) rPrChildren.push(hlink);

    const rPrAttrs: Record<string, number | string | null> = {
        lang: opts.lang || 'zh-CN',
        sz: opts.fontSize !== undefined ? ptToSz(opts.fontSize) : null,
        b: opts.bold ? 1 : null,
        i: opts.italic ? 1 : null,
        u: opts.underline ? 'sng' : null,
        // 删除线（a:rPr@strike）
        strike: opts.strike ? 1 : null,
        // 小型大写（a:rPr@cap="small"）
        cap: opts.smallCaps ? 'small' : null,
        dirty: 0
    };
    // 上下标（a:rPr@baseline，1/1000 百分比）
    if (opts.baseline != null && opts.baseline !== 0) {
        rPrAttrs.baseline = Math.round(opts.baseline * 1000);
    }
    // 字符间距（字距）：a:rPr/a:spc/a:spcPts（百分之一磅）
    if (opts.spacing != null && opts.spacing !== 0) {
        const pts = opts.spacing * 72 / 96;
        rPrChildren.push(xmlNode('a:spc', null, xmlNode('a:spcPts', { val: Math.round(pts * 100) })));
    }
    const rPr = xmlNode('a:rPr', rPrAttrs, ...rPrChildren);

    // 字段（页码/日期等）：写 a:fld 而非 a:r，保留动态语义（否则会被固化为静态文本）
    if (opts.field) {
        return xmlNode('a:fld',
            { id: `{${generateGuid()}}`, type: opts.field },
            rPr,
            xmlNode('a:t', null, String(text ?? ''))
        );
    }

    return xmlNode('a:r', null, rPr, xmlNode('a:t', null, String(text)));
}

/**
 * 生成 RFC4122 v4 形式 GUID（a:fld@id 要求带花括号的 GUID 字符串）
 */
function generateGuid(): string {
    const hex = '0123456789ABCDEF';
    let out = '';
    // 8-4-4-4-12
    for (let i = 0; i < 36; i++) {
        if (i === 8 || i === 13 || i === 18 || i === 23) {
            out += '-';
        } else if (i === 14) {
            out += '4'; // version 4
        } else if (i === 19) {
            out += hex[(Math.random() * 4 | 0) + 8]; // variant 10xx
        } else {
            out += hex[Math.random() * 16 | 0];
        }
    }
    return out;
}

/**
 * a:buAutoNum/@type 的合法取值（ECMA-376 ST_TextAutonumberScheme）
 * 只列常用项；不在其中的值一律按别名映射或回退到 arabicPeriod，
 * 避免写出 WPS/PowerPoint 无法识别的 type（会被当成默认中文编号渲染）。
 */
const VALID_AUTONUM_TYPES = [
    'alphaLcParenBoth', 'alphaUcParenBoth', 'alphaLcParenR', 'alphaUcParenR', 'alphaLcPeriod', 'alphaUcPeriod',
    'arabicParenBoth', 'arabicParenR', 'arabicPeriod', 'arabicPlain',
    'romanLcParenBoth', 'romanUcParenBoth', 'romanLcParenR', 'romanUcParenR', 'romanLcPeriod', 'romanUcPeriod',
    'circleNumDbPlain', 'circleNumWdWhitePlain', 'circleNumWdBlackPlain',
    'ea1ChsPeriod', 'ea1ChsPlain', 'ea1ChtPeriod', 'ea1ChtPlain', 'ea1JpnChsDbPeriod', 'ea1JpnKorPeriod', 'ea1JpnKorPlain',
    'chineseCounting', 'chineseLegalSimplified', 'chineseCountingThousand', 'ideographDigital',
    'hebrew1', 'hebrew2', 'hebrew1Minus', 'hebrew2Minus',
    'arabicAlpha', 'arabicAbjad',
    'hindiAlpha', 'hindiAlpha1', 'hindiAlpha2', 'hindiNum1', 'hindiNum2',
    'thaiAlpha', 'thaiNum', 'koreanAlpha', 'koreanNum', 'koreanDigital',
    'ea1JpnChsDbPeriod', 'ideographEnclosedCircle', 'ideographTraditional', 'ideographZodiac'
];

/** 友好写法 → 合法 ST_TextAutonumberScheme 值 */
const AUTONUM_TYPE_ALIASES: Record<string, string> = {
    arabic: 'arabicPeriod', decimal: 'arabicPeriod', numeric: 'arabicPeriod', number: 'arabicPeriod', '1': 'arabicPeriod',
    arabicPlain: 'arabicPlain', decimalPlain: 'arabicPlain',
    alphaLc: 'alphaLcPeriod', alphaUc: 'alphaUcPeriod', alpha: 'alphaLcPeriod', letter: 'alphaLcPeriod',
    romanLc: 'romanLcPeriod', romanUc: 'romanUcPeriod', roman: 'romanUcPeriod',
    // 中文编号
    chinese: 'chineseCounting', chineseCounting: 'chineseCounting',
    chineseLegal: 'chineseLegalSimplified',
    ea1Chs: 'ea1ChsPeriod', ea1Cht: 'ea1ChtPeriod', ea1JpnKor: 'ea1JpnKorPeriod'
};

/**
 * 归一化自动编号类型：已经是合法值则原样返回，友好写法按别名表映射，其余回退 arabicPeriod
 * @param {string|undefined} fmt - 用户传入的编号格式
 * @returns {string} 合法的 ST_TextAutonumberScheme 值
 */
function normalizeAutoNumType(fmt: string | undefined): string {
    if (typeof fmt === 'string' && fmt !== '') {
        if (VALID_AUTONUM_TYPES.indexOf(fmt) !== -1) return fmt;
        if (AUTONUM_TYPE_ALIASES[fmt] !== undefined) return AUTONUM_TYPE_ALIASES[fmt];
    }
    return 'arabicPeriod';
}

/**
 * 构建段落（a:p）
 * @param {Object} ctx - 构建上下文
 * @param {Object} paragraph - 段落 { text, runs, align, bullet }
 * @param {Object} defaults - 元素级默认运行选项
 * @returns {Object} a:p 节点
 */
function buildParagraph(ctx: SerializerContext, paragraph: ParagraphSpec, defaults: RunStyle) {
    const alignMap: Record<string, string | null> = { left: 'l', center: 'ctr', right: 'r', justify: 'just' };
    const p = paragraph || {};

    const pPrAttrs: Record<string, number | string | null> = { algn: alignMap[p.align || defaults.align || 'left'] || null };
    if ((p as ParagraphSpec & { rtl?: boolean }).rtl) pPrAttrs.rtl = 1;
    if (p.indentLeft != null) pPrAttrs.marL = ptToEmu(p.indentLeft);
    if (p.indentRight != null) pPrAttrs.marR = ptToEmu(p.indentRight);
    if (p.indent != null) pPrAttrs.indent = ptToEmu(p.indent);
    // 列表层级（a:pPr@lvl）：0 为第一级，缺省不写
    if (p.level) pPrAttrs.lvl = p.level;

    const pPrChildren: BuilderNode[] = [];

    // 行距 / 段间距
    if (p.lineSpacing != null) {
        const ls = p.lineSpacing;
        if (typeof ls === 'number') {
            pPrChildren.push(xmlNode('a:lnSpc', null, xmlNode('a:spcPct', { val: Math.round(ls * 1000) })));
        } else if (ls.type === 'pt') {
            pPrChildren.push(xmlNode('a:lnSpc', null, xmlNode('a:spcPts', { val: ptToSz(ls.value) })));
        } else {
            pPrChildren.push(xmlNode('a:lnSpc', null, xmlNode('a:spcPct', { val: Math.round(ls.value * 1000) })));
        }
    }
    if (p.spaceBefore != null) pPrChildren.push(xmlNode('a:spcBef', null, xmlNode('a:spcPts', { val: ptToSz(p.spaceBefore) })));
    if (p.spaceAfter != null) pPrChildren.push(xmlNode('a:spcAft', null, xmlNode('a:spcPts', { val: ptToSz(p.spaceAfter) })));

    // 列表符号：自动编号 / 字符符号（含符号字体）/ 图片符号（buBlip）/ 无
    // 空段落（无文本、无软换行）不写项目符号：与编辑器渲染规则一致。
    // 否则 PowerPoint 会把 buChar 画成文本框末尾孤立的「➢ / ●」，
    // 而放映时空段落只占一行空白（参见 render.js paraHasContent）
    const hasContent = Array.isArray(p.runs)
        ? p.runs.some((r: TextRunSpec & { break?: boolean }) => r.text || (r as any).break)
        : !!(p.text !== undefined && String(p.text) !== '');
    const b = hasContent ? p.bullet : undefined;
    if (b === 'number' || (b && typeof b === 'object' && b.type === 'number')) {
        // fmt 需是合法的 ST_TextAutonumberScheme（'decimal' 这类写法会让 WPS/PowerPoint 回退成中文编号）
        const fmt = normalizeAutoNumType(b && typeof b === 'object' ? b.fmt : undefined);
        const start = (b && typeof b === 'object' && b.start != null) ? b.start : 1;
        pPrChildren.push(xmlNode('a:buAutoNum', { type: fmt, startAt: start }));
    } else if (b && typeof b === 'object' && (b as any).type === 'picture' && (b as any).data) {
        // 图片项目符号（a:buBlip）：data URL 落成独立媒体部件 + image 关系
        const blip = buildBulletPicture(ctx, b as any);
        if (blip) {
            if ((b as any).sizePct) pPrChildren.push(xmlNode('a:buSzPct', { val: Math.round((b as any).sizePct * 1000) }));
            pPrChildren.push(blip);
        } else {
            pPrChildren.push(xmlNode('a:buNone'));
        }
    } else if (b === true || b === 'bullet' || (b && typeof b === 'object' && (b.type === 'bullet' || b.char))) {
        const char = (b && typeof b === 'object' && b.char) ? b.char : '•';
        // CT_TextParagraphProperties 是有序 sequence：buClr → buSzPct → buFont → buChar。
        // 三个限定组顺序写反会让 PowerPoint 忽略符号字体/颜色/尺寸（Wingdings 项目符号尤其明显）。
        // 项目符号颜色（a:buClr）：显式指定时优先于段落/正文文字色
        if (b && typeof b === 'object' && b.color) {
            pPrChildren.push(xmlNode('a:buClr', null, colorNode(b.color)));
        }
        if (b && typeof b === 'object' && b.sizePct) {
            pPrChildren.push(xmlNode('a:buSzPct', { val: Math.round(b.sizePct * 1000) }));
        }
        // 符号字体（a:buFont）：Wingdings 等符号字体缺了会退化成普通字形。
        // 仅在确实指定了符号字体时才输出；缺省按 OOXML 继承段落字体
        // （早先无条件写死 Arial，既多余又让回读多出 font 字段）
        if (b && typeof b === 'object' && b.font) {
            pPrChildren.push(xmlNode('a:buFont', { typeface: b.font, pitchFamily: '2', charset: '2' }));
        }
        pPrChildren.push(xmlNode('a:buChar', { char }));
    } else {
        pPrChildren.push(xmlNode('a:buNone'));
    }

    const pPr = xmlNode('a:pPr', pPrAttrs, ...pPrChildren);

    // 运行列表：显式 runs 优先，否则用 text + 元素级默认样式
    let runs;
    if (Array.isArray(p.runs) && p.runs.length > 0) {
        runs = p.runs.flatMap((r: TextRunSpec & { break?: boolean }) => {
            // 软换行（a:br）：本 run 之前强制换行
            if ((r as any).break) return [xmlNode('a:br', null) as unknown as BuilderNode];
            // 兼容两种格式：{ text, options: {...} }（规范）与 { text, color, ... }（扁平简写）
            const { text, options, ...flat } = r;
            return [buildTextRun(ctx, text, { ...defaults, ...(options || {}), ...flat })];
        });
    } else {
        runs = [buildTextRun(ctx, p.text !== undefined ? p.text : '', defaults)];
    }

    return xmlNode('a:p', null, pPr, ...runs);
}

/**
 * 规范化段落列表
 * @param {Object} el - 文本元素
 * @returns {Array<Object>} 段落列表
 */
function normalizeParagraphs(el: SerializerElement): ParagraphSpec[] {
    let paras: ParagraphSpec[];
    if (Array.isArray(el.paragraphs) && el.paragraphs.length > 0) {
        paras = el.paragraphs;
    } else if (Array.isArray(el.runs) && el.runs.length > 0) {
        paras = [{ runs: el.runs }];
    } else if (el.text !== undefined) {
        paras = String(el.text).split('\n').map(t => ({ text: t }));
    } else {
        paras = [{ text: '' }];
    }
    // 元素级段落默认样式（纯 text 模式）：段落自身未显式设置时继承
    const pDefaults: ParagraphSpec = {
        bullet: el.bullet,
        lineSpacing: el.lineSpacing,
        spaceBefore: el.spaceBefore,
        spaceAfter: el.spaceAfter,
        indentLeft: el.indentLeft,
        indentRight: el.indentRight,
        indent: el.indent
    };
    return paras.map(p => ({ ...pDefaults, ...p }));
}

/**
 * 构建文本框元素（p:sp）
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 文本元素 JSON
 * @returns {Object} p:sp 节点
 */
/** a:bodyPr/@vert 的合法取值（ST_TextVerticalType） */
const TEXT_VERTICAL_TYPES = new Set([
    'horz', 'vert', 'vert270', 'wordArtVert', 'eaVert', 'mongolianVert', 'wordArtVertRtl'
]);
/** 历史误用值 → 合法枚举值（写成非枚举值会被 PowerPoint/WPS 静默忽略而回退横排） */
const TEXT_VERTICAL_ALIASES: Record<string, string> = {
    wordArtVertical: 'wordArtVert',
    eaVertical: 'eaVert'
};

/**
 * 归一化文字方向：别名转正、非法值丢弃（返回 undefined 时不下发 vert 属性）。
 * @param {string} [value] - 文字方向原始值
 * @returns {string|undefined} 合法枚举值
 */
function normalizeTextVerticalType(value?: string): string | undefined {
    if (!value) return undefined;
    const v = TEXT_VERTICAL_ALIASES[value] ?? value;
    return TEXT_VERTICAL_TYPES.has(v) ? v : undefined;
}

async function buildTextElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const anchorMap: Record<string, string | null> = { top: null, middle: 'ctr', bottom: 'b' };
    const bodyPrAttrs: Record<string, number | string | null> = { wrap: 'square', rtlCol: el.rtlCol ? 1 : 0 };
    const anchor = anchorMap[el.valign ?? 'top'];
    if (anchor) bodyPrAttrs.anchor = anchor;
    const vert = normalizeTextVerticalType(el.textDirection);
    if (vert) bodyPrAttrs.vert = vert;
    if (el.inset) {
        if (el.inset.l != null) bodyPrAttrs.lIns = pxToEmu(el.inset.l);
        if (el.inset.r != null) bodyPrAttrs.rIns = pxToEmu(el.inset.r);
        if (el.inset.t != null) bodyPrAttrs.tIns = pxToEmu(el.inset.t);
        if (el.inset.b != null) bodyPrAttrs.bIns = pxToEmu(el.inset.b);
    }
    // 分栏（a:bodyPr@numCol / @spcCol）；numCol 需 >1 才有意义，spcCol 单位为 pt
    if (el.numCol && el.numCol > 1) bodyPrAttrs.numCol = el.numCol;
    if (el.spcCol != null) bodyPrAttrs.spcCol = ptToEmu(el.spcCol);

    // a:bodyPr 的子元素顺序（CT_TextBodyProperties）：prstTxWarp → autofit → scene3d → sp3d
    const bodyPrChildren: BuilderNode[] = [];
    if (el.prstTxWarp) {
        bodyPrChildren.push(xmlNode('a:prstTxWarp', { prst: el.prstTxWarp }));
    }
    if (el.autofit) {
        if (el.autofit === 'none') {
            bodyPrChildren.push(xmlNode('a:noAutofit'));
        } else if (el.autofit === 'shape') {
            bodyPrChildren.push(xmlNode('a:spAutoFit'));
        } else {
            bodyPrChildren.push(xmlNode('a:normAutofit', {
                // fontScale/lnSpcReduction 是比例（0~1），OOXML 用 1/1000 百分比表示
                fontScale: el.fontScale != null ? Math.round(el.fontScale * 100000) : null,
                lnSpcReduction: el.lnSpcReduction != null ? Math.round(el.lnSpcReduction * 100000) : null
            }));
        }
    }
    const defaults = {
        align: el.align,
        fontSize: el.fontSize,
        color: el.color,
        bold: el.bold,
        italic: el.italic,
        underline: el.underline,
        fontFace: el.fontFace,
        fontFaceEa: el.fontFaceEa,
        href: el.href,
        lang: el.lang
    };

    // 带形状底的文本（原 p:sp 带 prstGeom/custGeom + fill/line/effects）：
    // 一律写成 rect 文本框会丢失形状几何与外观（椭圆/饼图/弧线等全部变白底方框）。
    // 纯文本框同样可能有填充/边框（fill:'none' 也需显式写 a:noFill，避免继承主题底色）
    const hasShapeBase = !!(el.shapeType || el.custGeom);
    // txBox 显式标记优先：源 PPTX 可能是「txBox=1 且带 custGeom」的纯文本框，
    // 只按 hasShapeBase 判断会漏写该标记，导致回读后行距兜底行为改变
    const isTxBox = el.txBox != null ? !!el.txBox : !hasShapeBase;
    const spPrChildren: BuilderNode[] = [buildXfrm(el)];
    if (el.custGeom) {
        spPrChildren.push(buildCustomGeometry(el.custGeom));
    } else if (el.shapeType) {
        spPrChildren.push(xmlNode('a:prstGeom', { prst: normalizeShapeType(el.shapeType) },
            el.adjust && Object.keys(el.adjust).length
                ? xmlNode('a:avLst', null, ...Object.entries(el.adjust).map(([name, val]) => xmlNode('a:gd', { name, fmla: `val ${val}` })))
                : xmlNode('a:avLst')));
    } else {
        spPrChildren.push(xmlNode('a:prstGeom', { prst: 'rect' }, xmlNode('a:avLst')));
    }
    const { fillNode, lineNode, effectNode } = await buildShapeAppearance(ctx, el);
    if (fillNode) spPrChildren.push(fillNode);
    if (lineNode) spPrChildren.push(lineNode);
    if (effectNode) spPrChildren.push(effectNode);

    return xmlNode('p:sp',
        null,
        xmlNode('p:nvSpPr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `TextBox ${id - 1}`)),
            // 纯文本框标 txBox=1；带形状底的不是文本框（否则 PowerPoint 按文本框处理外观）
            xmlNode('p:cNvSpPr', isTxBox ? { txBox: 1 } : null),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:spPr', null, ...spPrChildren),
        xmlNode('p:txBody',
            null,
            xmlNode('a:bodyPr', bodyPrAttrs, ...bodyPrChildren),
            xmlNode('a:lstStyle'),
            ...normalizeParagraphs(el).map((p: ParagraphSpec) => buildParagraph(ctx, p, defaults))
        )
    );
}

/**
 * 构建形状元素（p:sp）
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 形状元素 JSON
 * @returns {Object} p:sp 节点
 */
/** 构造颜色节点：支持 scheme:<name>（a:schemeClr）与绝对色（a:srgbClr） */
function colorNode(color: string): BuilderNode {
    if (typeof color === 'string' && color.startsWith('scheme:')) {
        return xmlNode('a:schemeClr', { val: color.slice(7) });
    }
    return xmlNode('a:srgbClr', { val: colorToHex(color) });
}

/** 0~1 的比例 → OOXML 千分比整数（a:srcRect / a:tile 的 l/t/r/b/sx/sy/tx/ty 均为此单位） */
function ratioThousandth(v: unknown, def: number): number {
    const n = Number(v);
    if (!isFinite(n)) return Math.round(def * 100000);
    return Math.round(Math.min(1, Math.max(0, n)) * 100000);
}

/**
 * 构造 a:blipFill 中除 a:blip 之外的子节点。
 * 顺序遵循 CT_BlipFillProperties：srcRect 在前，其后 stretch 与 tile 二选一。
 * 未指定 tile 时写 a:stretch/a:fillRect（拉伸铺满），与 PowerPoint 默认一致。
 */
function buildBlipFillRects(srcRect?: PptxImageSrcRect | null, tile?: PptxImageTile | null): BuilderNode[] {
    const rects: BuilderNode[] = [];
    if (srcRect) {
        const l = ratioThousandth(srcRect.l, 0);
        const t = ratioThousandth(srcRect.t, 0);
        const r = ratioThousandth(srcRect.r, 0);
        const b = ratioThousandth(srcRect.b, 0);
        if (l !== 0 || t !== 0 || r !== 0 || b !== 0) {
            rects.push(xmlNode('a:srcRect', { l, t, r, b }));
        }
    }
    rects.push(tile
        ? xmlNode('a:tile', {
            sx: ratioThousandth(tile.sx, 1),
            sy: ratioThousandth(tile.sy, 1),
            tx: ratioThousandth(tile.tx, 0),
            ty: ratioThousandth(tile.ty, 0)
        })
        : xmlNode('a:stretch', null, xmlNode('a:fillRect')));
    return rects;
}

/**
 * a:lin@ang 单位为 1/60000 度。语义模型里的 angle 是权威值（解析端直接从 OOXML 读回），
 * 只有未提供 angle 时才按 direction 推导默认方向，否则非 0/45/90 的渐变会在往返中被量化。
 */
function linearGradientAngle(g: { angle?: number; direction?: string }): number {
    if (g.angle != null && Number.isFinite(g.angle)) return Math.round(g.angle * 60000);
    return (g.direction === 'vertical' ? 90 : g.direction === 'diagonal' ? 45 : 0) * 60000;
}

/** 构造填充节点（solidFill / gradFill / blipFill / pattFill / noFill）；transparency 写入 a:alpha */
async function buildFillNode(ctx: SerializerContext, fill: SerializerElement['fill']): Promise<BuilderNode | null> {
    if (fill === undefined) return null; // 未指定填充则继承主题
    if (fill === 'none' || fill === null) return xmlNode('a:noFill');
    if (typeof fill === 'string') return xmlNode('a:solidFill', colorNode(fill));
    // 跟随父组合填充：子元素写 <a:grpFill/>，由 OOXML 继承父 grpSpPr 的填充
    if ((fill as ShapeFillGroup).type === 'group') return xmlNode('a:grpFill');
    if ((fill as ShapeFillGradient).type === 'gradient') {
        const g = fill as ShapeFillGradient;
        const stops = (g.stops || []).map((s) =>
            xmlNode('a:gs', { pos: Math.round((s.position || 0) * 100000) }, colorNode(s.color))
        );
        // 径向渐变（a:path）：无 a:lin，需写 <a:path path="circle"><a:fillToRect .../></a:path>
        if (g.gradientType === 'radial') {
            const pathPrst = g.gradientPath || 'circle';
            return xmlNode('a:gradFill', { rotWithShape: 1 },
                xmlNode('a:gsLst', null, ...stops),
                xmlNode('a:path', { path: pathPrst }, xmlNode('a:fillToRect', { l: 100000, t: 100000, r: 100000, b: 100000 })));
        }
        const ang = linearGradientAngle(g);
        return xmlNode('a:gradFill', null, xmlNode('a:gsLst', null, ...stops), xmlNode('a:lin', { ang, scaled: 1 }));
    }
    if ((fill as ShapeFillImage).type === 'image') {
        const img = fill as ShapeFillImage;
        const { base64, ext } = await resolveImageData({ type: 'image', data: img.data, src: img.src, extension: img.extension } as SerializerElement);
        ctx.mediaIndex++;
        const mediaName = `image${ctx.mediaIndex}.${ext}`;
        ctx.media.push({ name: mediaName, base64 });
        const embedRelId = addRelationship(ctx, REL_TYPES.image, `../media/${mediaName}`);
        return xmlNode('a:blipFill', null, xmlNode('a:blip', { 'r:embed': embedRelId }), ...buildBlipFillRects(img.srcRect, img.tile));
    }
    if ((fill as ShapeFillPattern).type === 'pattern') {
        const p = fill as ShapeFillPattern;
        const fg = p.fg ? colorNode(p.fg) : xmlNode('a:schemeClr', { val: 'tx1' });
        const bg = p.bg ? colorNode(p.bg) : xmlNode('a:schemeClr', { val: 'bg1' });
        return xmlNode('a:pattFill', { prst: p.prst }, xmlNode('a:fgClr', null, fg), xmlNode('a:bgClr', null, bg));
    }
    // solid（{color} 或 {type:'solid'}）
    const color = (fill as ShapeFillSolid).color;
    if (!color) return null;
    const alpha = (fill as ShapeFillSolid).transparency;
    // 注意：a:alpha 必须嵌套在颜色节点（srgbClr/schemeClr）内部，不能放在 a:solidFill 下，否则不符合 OOXML schema
    const srgb = colorNode(color);
    if (alpha != null) (srgb.children as BuilderNode[]).push(xmlNode('a:alpha', { val: Math.round((100 - alpha) * 1000) }));
    return xmlNode('a:solidFill', srgb);
}

/**
 * 自定义几何的默认坐标空间（a:path@w/@h）。
 * 用户既可直接给该空间内的坐标，也可给 0~1 归一化坐标（自动放大到本空间）。
 */
const CUSTOM_GEOM_SPACE = 100000;

/**
 * 构建自定义几何（a:custGeom）
 *
 * 位置在 CT_ShapeProperties 中与 a:prstGeom 互斥（二选一）。
 * @param {Object} geom - 自定义几何定义
 * @returns {Object} a:custGeom 节点
 */
function buildCustomGeometry(geom: PptxCustomGeometry): BuilderNode {
    const paths = (geom.paths || []).map((p: PptxGeometryPath) => {
        const w = p.w ?? CUSTOM_GEOM_SPACE;
        const h = p.h ?? CUSTOM_GEOM_SPACE;

        // 归一化坐标（0~1）识别与放大：所有坐标绝对值 ≤1 时按归一化处理
        const rawCoords: number[] = [];
        for (const c of p.commands) {
            if ('x' in c) rawCoords.push(c.x);
            if ('y' in c) rawCoords.push(c.y);
            if ('x1' in c) rawCoords.push(c.x1);
            if ('y1' in c) rawCoords.push(c.y1);
            if ('x2' in c) rawCoords.push(c.x2);
            if ('y2' in c) rawCoords.push(c.y2);
        }
        const isNormalized = rawCoords.length > 0 && rawCoords.every(v => Math.abs(v) <= 1.0001);
        const conv = (v: number) => isNormalized ? Math.round(v * CUSTOM_GEOM_SPACE) : Math.round(v);

        const children: BuilderNode[] = [];
        for (const c of p.commands) {
            switch (c.type) {
                case 'moveTo':
                    children.push(xmlNode('a:moveTo', null, xmlNode('a:pt', { x: conv(c.x), y: conv(c.y) })));
                    break;
                case 'lnTo':
                    children.push(xmlNode('a:lnTo', null, xmlNode('a:pt', { x: conv(c.x), y: conv(c.y) })));
                    break;
                case 'cubicBezTo':
                    children.push(xmlNode('a:cubicBezTo', null,
                        xmlNode('a:pt', { x: conv(c.x1), y: conv(c.y1) }),
                        xmlNode('a:pt', { x: conv(c.x2), y: conv(c.y2) }),
                        xmlNode('a:pt', { x: conv(c.x), y: conv(c.y) })));
                    break;
                case 'quadBezTo':
                    children.push(xmlNode('a:quadBezTo', null,
                        xmlNode('a:pt', { x: conv(c.x1), y: conv(c.y1) }),
                        xmlNode('a:pt', { x: conv(c.x), y: conv(c.y) })));
                    break;
                case 'arcTo':
                    children.push(xmlNode('a:arcTo', { wR: conv(c.wR), hR: conv(c.hR), stAng: c.stAng, swAng: c.swAng }));
                    break;
                case 'close':
                    children.push(xmlNode('a:close'));
                    break;
            }
        }
        // fill:'norm' 表示闭合填充；显式 closed:false 时用 'none'（仅描边）
        return xmlNode('a:path', { w, h, fill: p.closed === false ? 'none' : 'norm' }, ...children);
    });

    return xmlNode('a:custGeom', null,
        xmlNode('a:avLst'),
        xmlNode('a:gdLst'),
        xmlNode('a:ahLst'),
        xmlNode('a:cxnLst'),
        xmlNode('a:rect', { l: 'l', t: 't', r: 'r', b: 'b' }),
        xmlNode('a:pathLst', null, ...paths)
    );
}

/**
 * 构建三维效果节点（a:scene3d + a:sp3d）
 *
 * 必须位于 CT_ShapeProperties 的 effectLst 之后、extLst 之前，否则 PowerPoint 会判为非法。
 * @param {Object} threeD - 三维定义
 * @returns {Array} 节点数组（可能为空）
 */
function build3DNodes(threeD?: Pptx3D): BuilderNode[] {
    if (!threeD) return [];
    const nodes: BuilderNode[] = [];

    const scene = threeD.scene;
    if (scene) {
        const cameraChildren: BuilderNode[] = [];
        if (scene.rotX != null || scene.rotY != null || scene.rotZ != null) {
            // a:rot 的角度单位为 1/60000 度
            cameraChildren.push(xmlNode('a:rot', {
                lat: scene.rotX != null ? Math.round(scene.rotX * 60000) : null,
                lon: scene.rotY != null ? Math.round(scene.rotY * 60000) : null,
                rev: scene.rotZ != null ? Math.round(scene.rotZ * 60000) : null
            }));
        }
        nodes.push(xmlNode('a:scene3d', null,
            xmlNode('a:camera', {
                prst: scene.camera || 'orthographicFront',
                fov: scene.fov != null ? Math.round(scene.fov * 60000) : null,
                zoom: scene.zoom != null ? Math.round(scene.zoom * 1000) : null
            }, ...cameraChildren),
            xmlNode('a:lightRig', {
                rig: scene.lightRig || 'balanced',
                dir: scene.lightDir || 't'
            })
        ));
    }

    const shape = threeD.shape;
    if (shape) {
        const children: BuilderNode[] = [];
        if (shape.bevelTop) {
            children.push(xmlNode('a:bevelT', {
                w: shape.bevelTop.width != null ? ptToEmu(shape.bevelTop.width) : null,
                h: shape.bevelTop.height != null ? ptToEmu(shape.bevelTop.height) : null,
                prst: shape.bevelTop.preset || null
            }));
        }
        if (shape.bevelBottom) {
            children.push(xmlNode('a:bevelB', {
                w: shape.bevelBottom.width != null ? ptToEmu(shape.bevelBottom.width) : null,
                h: shape.bevelBottom.height != null ? ptToEmu(shape.bevelBottom.height) : null,
                prst: shape.bevelBottom.preset || null
            }));
        }
        if (shape.extrusionColor) {
            children.push(xmlNode('a:extrusionClr', null, colorNode(shape.extrusionColor)));
        }
        if (shape.contourColor) {
            children.push(xmlNode('a:contourClr', null, colorNode(shape.contourColor)));
        }
        nodes.push(xmlNode('a:sp3d', {
            // 挤出高度与轮廓线宽均为 ST_PositiveCoordinate（EMU）
            extrusionH: shape.extrusionHeight != null ? ptToEmu(shape.extrusionHeight) : null,
            contourW: shape.contourWidth != null ? ptToEmu(shape.contourWidth) : null,
            prstMaterial: shape.material || null
        }, ...children));
    }

    return nodes;
}

/**
 * 将语义层未建模的 spPr 特效原始节点（a:scene3d/a:sp3d/a:duotone/a:fillOverlay 等）转为构建器节点。
 * 这些节点由解析端 readSpPr 原样保留到 el.effectsRaw，生成端在此原样回写以保证 round-trip 保真。
 */
function rawShapeFxNodes(el: SerializerElement): BuilderNode[] {
    const arr = (el as any).effectsRaw as Array<{ tag: string; node: any }> | undefined;
    if (!arr || !arr.length) return [];
    return arr.map((r) => rawNodeToBuilder(r.tag, r.node, {}));
}

/**
 * 构建 a:effectLst 节点（阴影 / 发光 / 反射 / 柔化边缘 / 模糊）。
 * 形状（p:sp）与连接线（p:cxnSp）共享：两者的特效均写在 spPr/a:effectLst，
 * 且必须排在 a:scene3d/a:sp3d 之前以满足 CT_ShapeProperties 的顺序约束。
 *
 * @returns a:effectLst 节点；el.effects 为空时返回 null
 */
function buildEffectLst(el: SerializerElement): BuilderNode | null {
    if (!el.effects) return null;
    const effChildren: BuilderNode[] = [];
    const sh = el.effects.shadow;
    if (sh && sh !== true) {
        const shType = sh.type || 'outer';
        const blur = sh.blur !== undefined ? sh.blur : 4;
        const dist = sh.distance !== undefined ? sh.distance : 3;
        const ang = sh.angle !== undefined ? sh.angle : 90;
        const color = sh.color || '#000000';
        const alpha = sh.transparency != null ? Math.round((100 - sh.transparency) * 1000) : 60000;
        // 注意：OOXML 中阴影的模糊半径属性名是 blurRad（不是 blur），发光的半径属性名是 rad
        effChildren.push(xmlNode(shType === 'inner' ? 'a:innerShdw' : 'a:outerShdw',
            { blurRad: ptToEmu(blur), dist: ptToEmu(dist), dir: Math.round(ang * 60000) },
            xmlNode('a:srgbClr', { val: colorToHex(color) }, xmlNode('a:alpha', { val: alpha }))
        ));
    } else if (sh === true) {
        effChildren.push(xmlNode('a:outerShdw', { blurRad: ptToEmu(4), dist: ptToEmu(3), dir: 5400000 },
            xmlNode('a:srgbClr', { val: '000000' }, xmlNode('a:alpha', { val: 60000 }))
        ));
    }
    const gw = el.effects.glow;
    if (gw && gw !== true) {
        effChildren.push(xmlNode('a:glow', { rad: ptToEmu(gw.blur !== undefined ? gw.blur : 5) },
            xmlNode('a:srgbClr', { val: colorToHex(gw.color || '#FFFF00') })));
    } else if (gw === true) {
        effChildren.push(xmlNode('a:glow', { rad: ptToEmu(5) },
            xmlNode('a:srgbClr', { val: colorToHex('#FFFF00') })));
    }
    // 反射（a:effectLst/a:reflection）：与阴影/发光同处一个 effectLst，避免双 effectLst 违反顺序约束
    const refl = (el.effects as any).reflection;
    if (refl) {
        effChildren.push(xmlNode('a:reflection', {
            blurRad: ptToEmu(refl.blur ?? 0),
            dist: ptToEmu(refl.distance ?? 0),
            dir: Math.round((refl.angle ?? 90) * 60000),
            stA: Math.round((refl.alpha != null ? refl.alpha : 50) * 1000),
            endA: 0,
            sx: Math.round((refl.scale ?? 100) * 1000),
            sy: Math.round((refl.scale ?? 100) * 1000),
            rotWithShape: 0
        }));
    }
    // 柔化边缘（a:effectLst/a:softEdge@rad）
    const soft = (el.effects as any).softEdge;
    if (soft) effChildren.push(xmlNode('a:softEdge', { rad: ptToEmu(soft.radius) }));
    // 模糊（a:effectLst/a:blur@rad）
    const blurN = (el.effects as any).blur;
    if (blurN) effChildren.push(xmlNode('a:blur', { rad: ptToEmu(blurN.radius) }));
    if (effChildren.length) return xmlNode('a:effectLst', null, ...effChildren);
    return null;
}

/**
 * 形状外观（spPr 的 fill / line / effectLst），buildShapeElement 与 buildTextElement 共享：
 * 带文字的形状（type:'text' + shapeType）同样需要填充/边框/特效，否则导出后形状底丢失。
 */
async function buildShapeAppearance(ctx: SerializerContext, el: SerializerElement): Promise<{ fillNode: BuilderNode | null; lineNode: BuilderNode | null; effectNode: BuilderNode | null }> {
    const fillNode = await buildFillNode(ctx, el.fill);

    // 边框
    let lineNode: BuilderNode | null = null;
    if (el.line === 'none' || el.line === null) {
        lineNode = xmlNode('a:ln', null, xmlNode('a:noFill'));
    } else if (el.line) {
        const lnAny = el.line as any;
        const w = el.line.width !== undefined ? el.line.width : 1;
        const lnAttrs: Record<string, number | string | null> = { w: ptToEmu(w) };
        if (lnAny.cap) lnAttrs.cap = lnAny.cap;
        const lnChildren: BuilderNode[] = [];
        // 源 <a:ln> 只带宽度/线型、没带填充子节点时，填充靠继承且不显示边框
        // （编辑器同样要求 line.color 才画边框）。此处必须显式写 a:noFill，
        // 否则兜底成黑色实线会让导出后凭空多出一个黑框
        if (el.line.color != null) {
            const srgb = colorNode(el.line.color);
            if (el.line.transparency != null) (srgb.children as BuilderNode[]).push(xmlNode('a:alpha', { val: Math.round((100 - el.line.transparency) * 1000) }));
            lnChildren.push(xmlNode('a:solidFill', srgb));
        } else {
            lnChildren.push(xmlNode('a:noFill'));
        }
        if (el.line.dashType && el.line.dashType !== 'solid') lnChildren.push(xmlNode('a:prstDash', { val: el.line.dashType }));
        if (lnAny.startArrow) lnChildren.push(xmlNode('a:headEnd', { type: lnAny.startArrow }));
        if (lnAny.endArrow) lnChildren.push(xmlNode('a:tailEnd', { type: lnAny.endArrow }));
        lineNode = xmlNode('a:ln', lnAttrs, ...lnChildren);
    }

    // 特效（a:effectLst：阴影 / 发光 / 反射 / 柔化边缘 / 模糊），形状与连接线共享同一逻辑
    const effectNode = buildEffectLst(el);
    return { fillNode, lineNode, effectNode };
}

async function buildShapeElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const { fillNode, lineNode, effectNode } = await buildShapeAppearance(ctx, el);

    return xmlNode('p:sp',
        null,
        xmlNode('p:nvSpPr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Shape ${id - 1}`)),
            xmlNode('p:cNvSpPr'),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:spPr',
            null,
            buildXfrm(el),
            // 自定义几何与预设几何互斥：有 custGeom 时优先
            el.custGeom
                ? buildCustomGeometry(el.custGeom)
                : xmlNode('a:prstGeom', { prst: normalizeShapeType(el.shapeType) },
                    el.adjust && Object.keys(el.adjust).length
                        ? xmlNode('a:avLst', null, ...Object.entries(el.adjust).map(([name, val]) => xmlNode('a:gd', { name, fmla: `val ${val}` })))
                        : xmlNode('a:avLst')),
            fillNode,
            lineNode,
            ...(effectNode ? [effectNode] : []),
            // scene3d / sp3d 必须排在 effectLst 之后
            ...build3DNodes(el.threeD),
            // 语义层未建模的 spPr 特效原始节点（3D/双色调/填充覆盖）：原样追加在末尾，
            // 保证 round-trip 不丢信息（复用 buildRawElement 的 rawNodeToBuilder）
            ...rawShapeFxNodes(el)
        )
    );
}

/**
 * 图片项目符号（a:buBlip）：把 data URL 落成独立媒体部件 + image 关系。
 * 同步实现（buildParagraph 链全为同步），因此直接解析 dataURL 而不复用
 * async 的 resolveImageData。
 * @returns a:buBlip 节点；data 无法解析时返回 null
 */
function buildBulletPicture(ctx: SerializerContext, bullet: { data?: string; extension?: string }) {
    const str = String(bullet.data || '');
    const m = str.match(/^data:([^;,]*);base64,(.+)$/is);
    const base64 = m ? m[2] : '';
    if (!base64) return null;
    const ext = bullet.extension || (m ? mimeToExt(m[1]) : 'png');
    ctx.mediaIndex++;
    const mediaName = `image${ctx.mediaIndex}.${ext}`;
    ctx.media.push({ name: mediaName, base64 });
    const rid = addRelationship(ctx, REL_TYPES.image, `../media/${mediaName}`);
    return xmlNode('a:buBlip', null, xmlNode('a:blip', { 'r:embed': rid }));
}

/**
 * 构建图片元素（p:pic）
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 图片元素 JSON
 * @returns {Promise<Object>} p:pic 节点
 */
async function buildImageElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const { base64, ext } = await resolveImageData(el);

    ctx.mediaIndex++;
    const mediaName = `image${ctx.mediaIndex}.${ext}`;
    ctx.media.push({ name: mediaName, base64 });

    const embedRelId = addRelationship(ctx, REL_TYPES.image, `../media/${mediaName}`);

    // 图片级超链接挂在 cNvPr 上
    let cNvPrChildren = null;
    if (el.href && !/^#\d+$/.test(String(el.href))) {
        const hlinkRelId = addRelationship(ctx, REL_TYPES.hyperlink, String(el.href), true);
        cNvPrChildren = xmlNode('a:hlinkClick', { 'r:id': hlinkRelId });
    }

    // 图片调整 → a:blip 的子节点（CT_Blip 的 EG_EffectProperties 选择组）
    // a:lum 的亮度/对比度是同一个元素的两个属性（bright / contrast），不存在 a:contrast 元素。
    const blipChildren: BuilderNode[] = [];
    let srcRectNode: BuilderNode | null = null;
    if (el.imageAdjust) {
        const adj = el.imageAdjust;
        const lumAttrs: Record<string, number> = {};
        // bright / contrast 均为 ST_FixedPercentage（千分比，-100000..100000），±100% → ±100000
        if (adj.brightness != null) lumAttrs.bright = Math.round(adj.brightness * 1000);
        if (adj.contrast != null) lumAttrs.contrast = Math.round(adj.contrast * 1000);
        if (Object.keys(lumAttrs).length > 0) blipChildren.push(xmlNode('a:lum', lumAttrs));
        // 透明度 → 不透明度：CT_AlphaModulateFixedEffect 的属性是 amt（非 val）
        if (adj.transparency != null) blipChildren.push(xmlNode('a:alphaModFix', { amt: Math.round((100 - adj.transparency) * 1000) }));
    }
    // 图片双色调（blipFill/a:duotone）：OOXML 里只合法于 a:blip 内（CT_Blip 的 EG_BlipFillEffect），
    // 必须作为 a:blip 的子节点回写，绝不能放进 p:spPr（否则结构非法、PowerPoint/WPS 会忽略整段 blip）。
    for (const r of (el as any).blipFx as Array<{ tag: string; node: any }> | undefined || []) {
        blipChildren.push(rawNodeToBuilder(r.tag, r.node, {}));
    }
    // 裁剪：a:srcRect 是 p:blipFill 的子节点（与 a:blip 同级），不能放进 a:blip 内，
    // 否则 schema 校验失败导致整个 blip 的调整/裁剪被忽略。单位同为千分比。
    if (el.crop) {
        const c = el.crop;
        const srect: Record<string, number> = {};
        if (c.l != null) srect.l = ratioThousandth(c.l, 0);
        if (c.r != null) srect.r = ratioThousandth(c.r, 0);
        if (c.t != null) srect.t = ratioThousandth(c.t, 0);
        if (c.b != null) srect.b = ratioThousandth(c.b, 0);
        if (srect.l || srect.r || srect.t || srect.b) srcRectNode = xmlNode('a:srcRect', srect);
    }

    return xmlNode('p:pic',
        null,
        xmlNode('p:nvPicPr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Image ${id - 1}`), cNvPrChildren),
            xmlNode('p:cNvPicPr', null, xmlNode('a:picLocks', { noChangeAspect: 1 })),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:blipFill',
            null,
            xmlNode('a:blip', { 'r:embed': embedRelId }, ...blipChildren),
            ...(srcRectNode ? [srcRectNode] : []),
            xmlNode('a:stretch', null, xmlNode('a:fillRect'))
        ),
        xmlNode('p:spPr',
            null,
            buildXfrm(el),
            xmlNode('a:prstGeom', { prst: 'rect' }, xmlNode('a:avLst')),
            ...rawShapeFxNodes(el)
        )
    );
}

/**
 * 构建图表元素（p:graphicFrame + 原生 c:chartSpace 部件）
 *
 * 输入 el 格式：
 * { type:'chart', x,y,width,height, name,
 *   chartType: 'barChart'|'lineChart'|'areaChart'|'pieChart'|'pie3DChart'|'scatterChart',
 *   title, legend(true), varyColors(true),
 *   categories: ['A','B','C'],
 *   series: [ { name, values:[..], color? }, ... ]            // 非散点
 *   series: [ { name, x:[..], y:[..] } ]                      // 散点
 * }
 *
 * 组合图：提供 plots（长度 >= 2，每项 { chartType, series, categories?, ... }）时写出多个
 * c:*Chart 节点，共享同一组类目/数值轴；仅支持类目系图表，scatter/bubble/stock/surface
 * 与 secondaryValueAxis 不支持（fail-fast）。
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 图表元素 JSON
 * @returns {Object} p:graphicFrame 节点
 */
function buildChartElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    ctx.chartIndex++;
    const chartNum = ctx.chartIndex;
    const chartName = `chart${chartNum}.xml`;
    const relId = addRelationship(ctx, REL_TYPES.chart, `../charts/${chartName}`);
    const { xml, workbook } = buildChartXml(el);
    ctx.charts.push({ name: chartName, xml, workbook });

    return xmlNode('p:graphicFrame',
        null,
        xmlNode('p:nvGraphicFramePr',
        null,
        xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Chart ${chartNum}`)),
        xmlNode('p:cNvGraphicFramePr'),
        xmlNode('p:nvPr')
        ),
        // p:graphicFrame 下必须是 p:xfrm（a:xfrm 不符合 schema，解析端/PowerPoint 无法读取位置）
        buildXfrm(el, 'p:xfrm'),
        xmlNode('a:graphic',
            null,
            xmlNode('a:graphicData',
                { uri: NS.c },
                xmlNode('c:chart', { 'xmlns:c': NS.c, 'xmlns:r': NS.r, 'r:id': relId })
            )
        )
    );
}

/**
 * 构建仪表盘元素（全环进度盘）。OOXML 无原生 gauge 图表类型，用 blockArc 形状组合模拟：
 * - 背景环：blockArc（backgroundColor，默认浅灰），占满包围盒
 * - 值环：blockArc（color，主题色），扫掠比例 = clamp((value-min)/(max-min), 0, 1)
 * - 中心：文本框（大数值 + 可选标签），水平垂直居中
 * 多个 p:sp 由 buildSlideRoot 展开追加到 spTree（解析端拆为独立 shape/text，符合预期）。
 * @returns 多个 p:sp 节点（背景环 / 值环 / 中心文本）
 */
async function buildGaugeElement(ctx: SerializerContext, el: SerializerElement): Promise<BuilderNode[]> {
    const w = el.width ?? 200;
    const h = el.height ?? 200;
    const min = el.min != null ? Number(el.min) : 0;
    const max = el.max != null ? Number(el.max) : 100;
    const value = el.value != null ? Number(el.value) : 0;
    const ratio = max > min ? Math.min(1, Math.max(0, (value - min) / (max - min))) : 0;
    const bgColor = el.backgroundColor ? colorToHex(el.backgroundColor) : 'D9D9D9';
    const valColor = el.color ? colorToHex(el.color) : '4A90D9';
    const thickness = el.thickness != null ? Math.min(1, Math.max(0.05, Number(el.thickness))) : 0.25;
    const adj3 = Math.round(thickness * 100000);
    // OOXML 角度单位：1/60000 度；约定 0=3 点钟方向、顺时针。359° 近整环（留 1° 避免首尾重叠）。
    const FULL = 359 * 60000;
    const valSweep = Math.round(ratio * FULL);

    const arcNode = (color: string, adj2: number): Promise<BuilderNode> => buildShapeElement(ctx, {
        type: 'shape', shapeType: 'blockArc',
        x: el.x ?? 0, y: el.y ?? 0, width: w, height: h,
        fill: color, line: 'none',
        adjust: { adj1: 0, adj2, adj3 }
    });

    const nodes: BuilderNode[] = [
        await arcNode(bgColor, FULL),
        await arcNode(valColor, valSweep),
    ];

    if (el.showValue !== false) {
        const innerW = w * 0.6;
        const innerH = h * 0.45;
        const innerX = (el.x ?? 0) + (w - innerW) / 2;
        const innerY = (el.y ?? 0) + (h - innerH) / 2;
        const valueText = `${Math.round(value * 100) / 100}${el.unit || ''}`;
        const paragraphs: ParagraphSpec[] = [{
            align: 'center',
            runs: [{ text: valueText, options: { fontSize: el.valueFontSize ?? Math.round(h * 0.18), bold: true, color: el.textColor || '#333333' } }]
        }];
        if (el.label) {
            paragraphs.push({
                align: 'center',
                runs: [{ text: el.label, options: { fontSize: el.labelFontSize ?? Math.round(h * 0.09), color: el.labelColor || '#666666' } }]
            });
        }
        const textNode = await buildTextElement(ctx, {
            type: 'text', x: innerX, y: innerY, width: innerW, height: innerH,
            align: 'center', valign: 'middle', paragraphs
        });
        if (textNode) nodes.push(textNode);
    }
    return nodes;
}

/**
 * 渐变填充 → a:gradFill 片段（图表逐点填充 c:dPt 用）。
 * 径向渐变写 a:path，线性渐变写 a:lin（ang 单位 1/60000 度）。
 * @returns XML 片段；无有效色标时返回空串
 */
function gradientFillXml(g: PptxGradientFill): string {
    const stops = (g.stops || []).filter((s) => s && s.color);
    if (!stops.length) return '';
    const gsLst = `<a:gsLst>${stops
        .map((s) => `<a:gs pos="${Math.round((s.position || 0) * 100000)}"><a:srgbClr val="${colorToHex(s.color)}"/></a:gs>`)
        .join('')}</a:gsLst>`;
    if (g.gradientType === 'radial') {
        const path = g.gradientPath || 'circle';
        return `<a:gradFill rotWithShape="1">${gsLst}<a:path path="${escapeXml(path)}"><a:fillToRect l="100000" t="100000" r="100000" b="100000"/></a:path></a:gradFill>`;
    }
    const ang = linearGradientAngle(g);
    return `<a:gradFill>${gsLst}<a:lin ang="${ang}" scaled="1"/></a:gradFill>`;
}

/** 构造 c:strRef（类别标签缓存） */
function strRefXml(values: unknown[], col: string) {    const n = values.length;
    let pts = '';
    for (let i = 0; i < n; i++) {
        pts += `<c:pt idx="${i}"><c:v>${escapeXml(String(values[i]))}</c:v></c:pt>`;
    }
    const last = n > 0 ? n - 1 : 0;
    return `<c:strRef><c:f>Sheet1!$${col}$2:$${col}$${2 + last}</c:f>` +
        `<c:strCache><c:ptCount val="${n}"/>${pts}</c:strCache></c:strRef>`;
}

/** 构造 c:numRef（数值缓存） */
function numRefXml(values: unknown[], col: string) {
    const n = values.length;
    let pts = '';
    for (let i = 0; i < n; i++) {
        pts += `<c:pt idx="${i}"><c:v>${Number(values[i])}</c:v></c:pt>`;
    }
    const last = n > 0 ? n - 1 : 0;
    return `<c:numRef><c:f>Sheet1!$${col}$2:$${col}$${2 + last}</c:f>` +
        `<c:numCache><c:fmtCode>General</c:fmtCode><c:ptCount val="${n}"/>${pts}</c:numCache></c:numRef>`;
}

/**
 * 构造趋势线（c:trendline）
 * 子元素顺序遵循 CT_Trendline：name → spPr → trendlineType → order → period
 * → forward → backward → intercept → dispRSqr → dispEq → trendlineLbl
 * @param {Object} t - 趋势线定义
 * @returns {string} c:trendline XML
 */
function buildTrendlineXml(t: PptxTrendline): string {
    const parts: string[] = [];
    if (t.name) parts.push(`<c:name>${escapeXml(t.name)}</c:name>`);
    parts.push(`<c:trendlineType val="${escapeXml(t.type || 'linear')}"/>`);
    if (t.order != null) parts.push(`<c:order val="${Math.round(t.order)}"/>`);
    if (t.period != null) parts.push(`<c:period val="${Math.round(t.period)}"/>`);
    if (t.forward != null) parts.push(`<c:forward val="${Math.round(t.forward)}"/>`);
    if (t.backward != null) parts.push(`<c:backward val="${Math.round(t.backward)}"/>`);
    if (t.intercept != null) parts.push(`<c:intercept val="${t.intercept}"/>`);
    if (t.showRSquared) parts.push('<c:dispRSqr val="1"/>');
    if (t.showEquation) parts.push('<c:dispEq val="1"/>');
    return `<c:trendline>${parts.join('')}</c:trendline>`;
}

/**
 * 生成 c:chartSpace 原生图表 XML（自包含，内联数据缓存，无需外部工作簿）
 * @param {Object} el - 图表元素 JSON
 * @returns {string} chart 部件 XML
 */
function buildChartXml(el: SerializerElement): { xml: string; workbook: ChartWorkbookData } {
    const type = el.chartType || 'barChart';

    /**
     * 单图表类型的分支判定（组合图下每个 plot 独立判定）
     * 注意：不能用 /pie/i —— 会把 ofPieChart（子母饼图）误判为普通饼图，导致缺必需的 c:ofPieType
     */
    const flagsOf = (t: string) => {
        const isPie = t === 'pieChart' || t === 'pie3DChart';
        const isDoughnut = t === 'doughnutChart';
        const isOfPie = t === 'ofPieChart';
        const isPieLike = isPie || isDoughnut || isOfPie; // 饼类（无坐标轴）
        const isScatter = t === 'scatterChart';
        const isStock = t === 'stockChart';
        const isRadar = t === 'radarChart';
        const isSurface = t === 'surfaceChart' || t === 'surface3DChart';
        // 注意：bar3DChart / pie3DChart 以 3DChart 结尾，不能用 /3D$/
        const is3D = /3D/i.test(t);
        const isBubble = t === 'bubbleChart';
        const isBarLike = t === 'barChart' || t === 'bar3DChart';
        const isLineArea = t === 'lineChart' || t === 'areaChart' ||
            t === 'line3DChart' || t === 'area3DChart';
        return { isPie, isDoughnut, isOfPie, isPieLike, isScatter, isStock, isRadar, isSurface, is3D, isBubble, isBarLike, isLineArea };
    };

    /** 列号 → 列字母（1→A … 26→Z，27→AA） */
    const colLetter = (n: number): string => {
        let s = '';
        while (n > 0) {
            const r = (n - 1) % 26;
            s = String.fromCharCode(65 + r) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    };

    /** 数据标签 → c:dLbls 内部（numFmt + 四个 show*）；dataLabels 为 falsy 时返回空串 */
    const dLblsXml = (dl: SerializerElement['dataLabels'], numFmt?: string): string => {
        if (!dl) return '';
        const obj = (dl && typeof dl === 'object') ? dl : null;
        const nf = numFmt ? `<c:numFmt formatCode="${escapeXml(numFmt)}" sourceLinked="0"/>` : '';
        return `<c:dLbls>${nf}<c:showVal val="${(dl === true || !!obj?.showValue) ? 1 : 0}"/>` +
            `<c:showPercent val="${obj?.showPercent ? 1 : 0}"/><c:showSer val="${obj?.showSeries ? 1 : 0}"/>` +
            `<c:showCatName val="${obj?.showCategory ? 1 : 0}"/></c:dLbls>`;
    };

    // ---------- plot 规格归一化（组合图 / 单图表统一表示） ----------
    interface PlotSpec {
        type: string;
        series: ChartSeriesSpec[];
        cats: string[];
        varyColors: 0 | 1;
        grouping: string;
        barDir: string;
        holeSize: number;
        ofPieType: string;
        bubble3D: boolean;
        bubbleScale?: number;
        showNegBubbles: boolean;
        wireframe: boolean;
        smooth: boolean;
        marker: boolean;
        numberFormat?: string;
        dataLabels: SerializerElement['dataLabels'];
        /** 系列数值列的起始列号（A 列为共享类目；单图表恒为 2 即 B 列，保持旧行为） */
        colBase: number;
    }

    const mkSpec = (
        t: string, series: ChartSeriesSpec[], cats: string[], o: Partial<SerializerElement>, colBase: number
    ): PlotSpec => {
        const f = flagsOf(t);
        return {
            type: t,
            series,
            cats,
            varyColors: o.varyColors !== undefined
                ? (o.varyColors ? 1 : 0)
                : (f.isPie || f.isDoughnut || f.isOfPie ? 1 : 0),
            // 分组/堆叠：bar 系默认 clustered，line/area 系默认 standard（其余类型无此元素）
            grouping: o.grouping
                ? String(o.grouping)
                : (f.isBarLike ? 'clustered' : f.isLineArea ? 'standard' : ''),
            barDir: String(o.barDir || 'col'),
            holeSize: o.holeSize !== undefined ? o.holeSize : 50,
            ofPieType: o.ofPieType === 'bar' ? 'bar' : 'pie',
            bubble3D: !!o.bubble3D,
            bubbleScale: o.bubbleScale,
            showNegBubbles: !!o.showNegBubbles,
            wireframe: !!o.wireframe,
            smooth: !!o.smooth,
            marker: !!o.marker,
            numberFormat: o.numberFormat,
            dataLabels: o.dataLabels,
            colBase
        };
    };

    const cats = el.categories || [];
    const series = el.series || [];

    // 组合图：plots 长度 >= 2 时逐 plot 写出多个 c:*Chart 节点（共享类目/数值轴）；
    // 否则用顶层字段构造单 plot 规格（向后兼容，输出与旧实现一致）。
    // 约束 fail-fast（避免静默错版）：
    // - 仅支持类目系图表（bar/line/area 及 3D、pie/doughnut/ofPie、radar）：
    //   scatter/bubble/stock/surface 需独立坐标系（X 值轴 / serAx / 3D 视角），不与类目系共享轴；
    // - 不支持 secondaryValueAxis（次轴组合图请用顶层 chartType + secondaryValueAxis）。
    const usePlots = Array.isArray(el.plots) && el.plots!.length >= 2;
    if (usePlots) {
        const unsupported = el.plots!.find((p) => {
            const f = flagsOf(p.chartType);
            return f.isScatter || f.isBubble || f.isStock || f.isSurface;
        });
        if (unsupported) {
            throw new Error(`[pptx-parser] 组合图不支持混入 ${unsupported.chartType}：scatter/bubble/stock/surface 需独立坐标系，请拆分为独立图表，或用顶层 chartType + secondaryValueAxis`);
        }
        if (el.secondaryValueAxis) {
            throw new Error('[pptx-parser] 组合图（plots）不支持 secondaryValueAxis 次坐标轴：请改用顶层 chartType + secondaryValueAxis');
        }
    }

    const specs: PlotSpec[] = usePlots
        ? el.plots!.map((p) => mkSpec(
            p.chartType,
            (p.series || []) as ChartSeriesSpec[],
            p.categories || el.categories || [],
            p,
            0 // 占位，下面统一分配
        ))
        : [mkSpec(type, series, cats, el, 2)];

    // 列分配：组合图 A 列为共享类目，各 plot 系列依次占列（与嵌入工作簿一致）；
    // 单图表恒为 B 列起（与原实现一致）
    if (usePlots) {
        let base = 2;
        for (const s of specs) {
            s.colBase = base;
            base += s.series.length;
        }
    }

    /**
     * 构造 c:ser 列表（按 plot 规格输出；idx/order 由 offset 保证跨 plot 全局连续）
     * @param {Array} serList - 该 plot 的系列子集
     * @param {number} offset - idx/order 起始偏移（保证跨节点唯一）
     * @param {Object} spec - 所属 plot 规格（类型 / 类目 / 列基 / marker / smooth）
     * @returns {string} c:ser XML
     */
    const buildSerXml = (serList: ChartSeriesSpec[], offset: number, spec: PlotSpec): string => {
        const f = flagsOf(spec.type);
        return serList.map((s: ChartSeriesSpec, j: number) => {
            const i = offset + j;
            // c:tx 的 c:f 必须指向该系列在工作簿表头里的单元格。此前恒写 $A$1（类别表头），
            // 有缓存时看不出问题；缓存缺失（或 Excel 重算）后系列名会回读成 "Category"。
            // XY 系（散点/气泡）工作簿表头为每系列 [name,X,Y,(Size)]；类目系为 A=Category、B..=系列；
            // 股票图表头是 Open/High/Low/Close，没有系列名单元格，用 c:v 字面量避免错引用。
            const isXY = f.isScatter || f.isBubble;
            const nameCol = isXY
                ? colLetter(1 + j * (f.isBubble ? 4 : 3))
                : colLetter(spec.colBase + j);
            const seriesName = escapeXml(s.name || `Series${i + 1}`);
            const tx = f.isStock
                ? `<c:tx><c:v>${seriesName}</c:v></c:tx>`
                : `<c:tx><c:strRef><c:f>Sheet1!$${nameCol}$1</c:f>` +
                  `<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${seriesName}</c:v></c:pt></c:strCache></c:strRef></c:tx>`;
            let data;
            if (f.isScatter) {
                data = `<c:xVal>${numRefXml(s.x || [], 'B')}</c:xVal><c:yVal>${numRefXml(s.y || [], 'C')}</c:yVal>`;
            } else if (f.isBubble) {
                data = `<c:xVal>${numRefXml(s.x || [], 'B')}</c:xVal><c:yVal>${numRefXml(s.y || [], 'C')}</c:yVal><c:bubbleSize>${numRefXml(s.values || [], 'D')}</c:bubbleSize>`;
            } else if (f.isStock) {
                data = `<c:openVal>${numRefXml(s.open || [], 'B')}</c:openVal>` +
                    `<c:highVal>${numRefXml(s.high || [], 'C')}</c:highVal>` +
                    `<c:lowVal>${numRefXml(s.low || [], 'D')}</c:lowVal>` +
                    `<c:closeVal>${numRefXml(s.close || s.values || [], 'E')}</c:closeVal>`;
            } else {
                // 类目系：A 列为共享类目，数值列按 plot 列基 + 系列序分配（组合图各 plot 不串列）
                data = `<c:cat>${strRefXml(spec.cats, 'A')}</c:cat><c:val>${numRefXml(s.values || [], colLetter(spec.colBase + j))}</c:val>`;
            }
            const spPr = s.color ? `<c:spPr><a:solidFill><a:srgbClr val="${colorToHex(s.color)}"/></a:solidFill></c:spPr>` : '';
            // 逐点填充（c:dPt）：位于 spPr/marker 之后、trendline/cat 之前（CT_*Ser 顺序）
            // 条目为渐变时写 a:gradFill（3D 饼/环依赖它复现逐点渐变，压成纯色会退回默认调色板）
            const dPtXml = (s.pointColors || [])
                .map((c: string | PptxGradientFill | undefined, pi: number) => {
                    if (!c) return '';
                    const fill = typeof c === 'string'
                        ? `<a:solidFill><a:srgbClr val="${colorToHex(c)}"/></a:solidFill>`
                        : gradientFillXml(c as PptxGradientFill);
                    return fill ? `<c:dPt><c:idx val="${pi}"/><c:spPr>${fill}</c:spPr></c:dPt>` : '';
                })
                .join('');
            // marker 位于数据之前，smooth 位于数据之后（CT_LineSer / CT_ScatterSer 的元素顺序）
            const isSmoothable = f.isScatter || spec.type === 'lineChart' || spec.type === 'line3DChart';
            const markerXml = (spec.marker && isSmoothable) ? '<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>' : '';
            const smoothXml = (spec.smooth && isSmoothable) ? '<c:smooth val="1"/>' : '';
            // 趋势线：CT_*Ser 中位于数据之前（trendline → errBars → cat/val）
            const trendlineXml = (s.trendlines || []).map((t: PptxTrendline) => buildTrendlineXml(t)).join('');
            return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${spPr}${markerXml}${dPtXml}${trendlineXml}${data}${smoothXml}</c:ser>`;
        }).join('');
    };

    // 次坐标轴：同一 plotArea 内需要**两个图表节点**，系列按 axis 归属其一（仅单图表路径；
    // 组合图走 plots，已在上方 fail-fast 排除 secondaryValueAxis）
    const secSeries = el.secondaryValueAxis ? series.filter((s: ChartSeriesSpec) => s.axis === 'secondary') : [];
    const priSeries = el.secondaryValueAxis && secSeries.length
        ? series.filter((s: ChartSeriesSpec) => s.axis !== 'secondary')
        : series;
    // 仅当主/次两组都非空时才拆分（否则退化为单一节点，避免产生空的第二个图表）
    const useSecondary = !usePlots && !!el.secondaryValueAxis && secSeries.length > 0 && priSeries.length > 0;

    // 轴 id：主坐标轴对 111/112（+113 serAx）；次坐标轴对固定 211/212
    const axIds2 = `<c:axId val="111"/><c:axId val="112"/>`;
    const axIds3 = `<c:axId val="111"/><c:axId val="112"/><c:axId val="113"/>`;
    const SECONDARY_AX_IDS = `<c:axId val="211"/><c:axId val="212"/>`;
    // 需要序列轴 serAx 的类型：所有 3D 图表 + 曲面图（CT_SurfaceChart 的 serAx 为必需）——按全部 plot 并集判定
    const any3D = specs.some((s) => { const f = flagsOf(s.type); return f.is3D || f.isSurface; });
    const needsSerAx = any3D;
    const axIds = needsSerAx ? axIds3 : axIds2;

    // 各分支均严格按对应 CT_*Chart 的子元素顺序输出，否则 PowerPoint/WPS 会静默忽略
    const makePlot = (serPart: string, spec: PlotSpec, axIdsPart: string): string => {
        const f = flagsOf(spec.type);
        // 数据标签必须位于各图表类型节点内部（CT_Chart 本身不含 dLbls 元素）
        const dLbls = dLblsXml(spec.dataLabels, spec.numberFormat ?? el.numberFormat);
        if (f.isOfPie) {
            // c:ofPieType 是 CT_OfPieChart 的必需元素，缺失时子母饼图无法识别
            return `<c:${spec.type}><c:ofPieType val="${spec.ofPieType}"/><c:varyColors val="${spec.varyColors}"/>${serPart}${dLbls}` +
                `<c:gapWidth val="100"/><c:splitType val="auto"/><c:splitPos val="0"/>` +
                `<c:secondPieSize val="75"/><c:serLines/></c:${spec.type}>`;
        } else if (f.isDoughnut) {
            return `<c:${spec.type}><c:varyColors val="${spec.varyColors}"/>${serPart}${dLbls}<c:holeSize val="${spec.holeSize}"/></c:${spec.type}>`;
        } else if (f.isPie) {
            return `<c:${spec.type}><c:varyColors val="${spec.varyColors}"/>${serPart}${dLbls}</c:${spec.type}>`;
        } else if (f.isBubble) {
            const bubble3DXml = spec.bubble3D ? '<c:bubble3D val="1"/>' : '';
            const bubbleScaleXml = spec.bubbleScale !== undefined ? `<c:bubbleScale val="${spec.bubbleScale}"/>` : '';
            const showNegXml = spec.showNegBubbles ? '<c:showNegBubbles val="1"/>' : '';
            return `<c:${spec.type}>${serPart}${dLbls}${bubble3DXml}${bubbleScaleXml}${showNegXml}${axIdsPart}</c:${spec.type}>`;
        } else if (f.isRadar) {
            return `<c:${spec.type}><c:radarStyle val="standard"/>${serPart}${dLbls}${axIdsPart}</c:${spec.type}>`;
        } else if (f.isStock) {
            // CT_StockChart 无 c:serLines（该元素属于 ofPieChart），高低点连线用 hiLowLines
            return `<c:${spec.type}>${serPart}${dLbls}<c:hiLowLines/>${axIdsPart}</c:${spec.type}>`;
        } else if (f.isSurface) {
            // CT_SurfaceChart 不含 dLbls
            const wireframeXml = spec.wireframe ? '<c:wireframe val="1"/>' : '';
            return `<c:${spec.type}>${wireframeXml}${serPart}<c:bandFmts/>${axIdsPart}</c:${spec.type}>`;
        } else {
            const dir = f.isBarLike ? `<c:barDir val="${spec.barDir}"/>` : '';
            const grouping = spec.grouping ? `<c:grouping val="${spec.grouping}"/>` : '';
            const markerXml = (spec.marker && f.isLineArea) ? '<c:marker><c:symbol val="circle"/></c:marker>' : '';
            return `<c:${spec.type}>${dir}${grouping}<c:varyColors val="${spec.varyColors}"/>${serPart}${dLbls}${markerXml}${axIdsPart}</c:${spec.type}>`;
        }
    };

    // 图表节点组装：组合图逐 plot 输出（idx/order 跨 plot 全局连续）；
    // 单图表按次坐标轴需要拆成两个节点（系列按 axis 归属，次轴对 211/212）
    const nodes: { serPart: string; spec: PlotSpec; axIdsPart: string }[] = [];
    if (usePlots) {
        let idx = 0;
        for (const spec of specs) {
            nodes.push({ serPart: buildSerXml(spec.series, idx, spec), spec, axIdsPart: axIds });
            idx += spec.series.length;
        }
    } else {
        const spec0 = specs[0];
        nodes.push({ serPart: buildSerXml(useSecondary ? priSeries : series, 0, spec0), spec: spec0, axIdsPart: axIds });
        if (useSecondary) {
            nodes.push({ serPart: buildSerXml(secSeries, priSeries.length, spec0), spec: spec0, axIdsPart: SECONDARY_AX_IDS });
        }
    }

    const plotChart = nodes.map((n) => makePlot(n.serPart, n.spec, n.axIdsPart)).join('');

    // 3D 视图需置于 c:chart 下（ECMA-376：view3D 属于 CT_Chart，位于 plotArea 之前）
    const view3D = any3D ? '<c:view3D><c:rotX val="30"/><c:rotY val="20"/><c:depthPercent val="100"/></c:view3D>' : '';

    // 坐标轴（全部 plot 均为饼类时不生成；3D 图表与曲面图还需第三个序列轴 serAx）
    // 散点图/气泡图：X/Y 轴均为值轴（c:valAx），不能用类别轴（ECMA-376 CT_ScatterChart）
    // 所有轴补全 WPS 必需的 c:crosses/c:tickLblPos/c:numFmt 等元素
    // 轴集合按全部 plot 的类型并集判定：组合图中各类目系 plot 共享同一组 catAx/valAx（111/112）
    const allPieLike = specs.every((s) => flagsOf(s.type).isPieLike);
    const anyXY = specs.some((s) => { const f = flagsOf(s.type); return f.isScatter || f.isBubble; }); // X 轴也是值轴

    // 网格线：默认只画主网格线；显式 gridlines:{ major:false } 可关闭，minor:true 追加次网格线
    const gl = el.gridlines;
    const majorGl = gl && gl.major === false ? '' : '<c:majorGridlines/>';
    const minorGl = gl && gl.minor === true ? '<c:minorGridlines/>' : '';
    // 坐标轴标题（c:axTitle）
    const axisTitleXml = (t?: string) => t
        ? `<c:axTitle><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN"/><a:t>${escapeXml(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:axTitle>`
        : '';

    let axes = '';
    if (!allPieLike) {
        const catOrValAxX = anyXY
            ? `<c:valAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/>${majorGl}${minorGl}${axisTitleXml(el.axisTitles?.category)}<c:tickLblPos val="low"/><c:crossAx val="112"/><c:crosses val="autoZero"/></c:valAx>`
            : `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/>${minorGl}${axisTitleXml(el.axisTitles?.category)}<c:tickLblPos val="low"/><c:crossAx val="${needsSerAx ? 113 : 112}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;
        const valAxY = `<c:valAx><c:axId val="112"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="${escapeXml(el.numberFormat || 'General')}" sourceLinked="0"/>${majorGl}${minorGl}${axisTitleXml(el.axisTitles?.value)}<c:tickLblPos val="low"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
        axes = catOrValAxX + valAxY;
        if (needsSerAx) {
            axes += `<c:serAx><c:axId val="113"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:tickLblPos val="none"/><c:crossAx val="111"/><c:crosses val="autoZero"/></c:serAx>`;
        }
        // 次坐标轴对（211 分类轴 + 212 数值轴）：分类轴隐藏（delete=1），数值轴置右侧
        if (useSecondary) {
            axes += `<c:catAx><c:axId val="211"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="none"/><c:crossAx val="212"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;
            axes += `<c:valAx><c:axId val="212"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="${escapeXml(el.numberFormat || 'General')}" sourceLinked="0"/>${minorGl}${axisTitleXml(el.axisTitles?.secondaryValue)}<c:tickLblPos val="low"/><c:crossAx val="211"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>`;
        }
    }

    const titleXml = el.title
        ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>` +
          `<a:p><a:r><a:rPr lang="zh-CN"/><a:t>${escapeXml(el.title)}</a:t></a:r></a:p>` +
          `</c:rich></c:tx><c:overlay val="0"/></c:title>`
        : '';

    const legendPos = el.legendPosition || (typeof el.legend === 'string' ? el.legend : (el.legend ? 'r' : undefined));
    const legendXml = legendPos
        ? `<c:legend><c:legendPos val="${legendPos}"/><c:overlay val="0"/></c:legend>`
        : '';

    const autoTitleDeleted = `<c:autoTitleDeleted val="${el.title ? 0 : 1}"/>`;

    // 构建嵌入工作簿数据（WPS 要求图表必须关联 xlsx，即使 numCache 已内联数据）
    // 组合图：A 列为共享类目，各 plot 系列按全局列序展开（与 XML 引用列一致）；
    // 单图表：按顶层 type/cats/series 构建（scatter/bubble/stock 保持各自列结构）
    const workbook = usePlots
        ? buildChartWorkbookData('barChart', specs[0].cats, specs.flatMap((s) => s.series))
        : buildChartWorkbookData(type, cats, series);

    // 图表区填充（c:chartSpace/c:spPr）：位于 </c:chart> 之后（CT_ChartSpace 顺序）
    const spaceFillSpPr = el.spaceFill
        ? `<c:spPr>${el.spaceFill === 'none' ? '<a:noFill/>' : `<a:solidFill><a:srgbClr val="${colorToHex(el.spaceFill)}"/></a:solidFill>`}</c:spPr>`
        : '';

    return {
        xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
            `<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">` +
            `<c:date1904 val="0"/><c:roundedCorners val="0"/>` +
            `<c:chart>${titleXml}${autoTitleDeleted}${view3D}` +
            `<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0"/><c:y val="0"/><c:w val="1"/><c:h val="1"/></c:manualLayout></c:layout>${plotChart}${axes}</c:plotArea>` +
            `${legendXml}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${spaceFillSpPr}</c:chartSpace>`,
        workbook
    };
}

/** 根据图表类型构建嵌入工作簿的行列数据 */
function buildChartWorkbookData(type: string, cats: string[], series: ChartSeriesSpec[]): ChartWorkbookData {
    const isScatter = type === 'scatterChart';
    const isBubble = type === 'bubbleChart';
    const isStock = type === 'stockChart';

    if (isScatter || isBubble) {
        // 散点/气泡：每系列占一组列（X, Y, [Size]），系列名放表头
        const headers: string[] = [];
        const colGroups: number[][][] = []; // 每系列的列数据
        for (const s of series) {
            const cols: number[][] = [];
            cols.push(s.x || []);
            cols.push(s.y || []);
            headers.push(s.name || 'Series');
            headers.push('X');
            headers.push('Y');
            if (isBubble) {
                cols.push(s.values || []);
                headers.push('Size');
            }
            colGroups.push(cols);
        }
        const maxLen = Math.max(...colGroups.flat().map(c => c.length), 0);
        const rows: (string | number)[][] = [];
        for (let r = 0; r < maxLen; r++) {
            const row: (string | number)[] = [];
            for (const cols of colGroups) {
                for (const col of cols) {
                    row.push(col[r] !== undefined ? col[r] : '');
                }
            }
            rows.push(row);
        }
        return { headers, rows };
    }

    if (isStock) {
        // 股票图：Open/High/Low/Close
        const headers = ['Open', 'High', 'Low', 'Close'];
        const s = series[0] || {};
        const open = s.open || [];
        const high = s.high || [];
        const low = s.low || [];
        const close = s.close || s.values || [];
        const maxLen = Math.max(open.length, high.length, low.length, close.length, 0);
        const rows: (string | number)[][] = [];
        for (let r = 0; r < maxLen; r++) {
            rows.push([
                open[r] !== undefined ? open[r] : '',
                high[r] !== undefined ? high[r] : '',
                low[r] !== undefined ? low[r] : '',
                close[r] !== undefined ? close[r] : ''
            ]);
        }
        return { headers, rows };
    }

    // 普通图表：类别在 A 列，每系列占一列
    const headers = ['Category', ...series.map(s => s.name || 'Series')];
    const maxLen = Math.max(cats.length, ...series.map(s => (s.values || []).length), 0);
    const rows: (string | number)[][] = [];
    for (let r = 0; r < maxLen; r++) {
        const row: (string | number)[] = [cats[r] !== undefined ? cats[r] : ''];
        for (const s of series) {
            const vals = s.values || [];
            row.push(vals[r] !== undefined ? vals[r] : '');
        }
        rows.push(row);
    }
    return { headers, rows };
}

/** 表格级边框默认（type:'table' 元素的 border/borders 透传） */
type TableBorderSpec = { border?: CellBorder; borders?: TableBorders };

/**
 * 读取边框对象：
 * - 'none' → 返回 'none' 哨兵（显式无边框，生成 <a:lnX><a:noFill/></a:lnX> 以覆盖表格样式）
 * - 空 → undefined（不生成该边，继承表格样式）
 */
function normalizeCellBorder(b: CellBorder | 'none' | undefined): CellBorder | 'none' | undefined {
    if (b === 'none') return 'none';
    if (!b) return undefined;
    return { color: b.color, width: b.width };
}

/** 解析某条边最终采用的边框：单元格分边 > 单元格统一 > 表格分边 > 表格统一 */
function resolveBorderSide(side: 'L' | 'R' | 'T' | 'B', cell: SerializerTableCell, tableBorder?: TableBorderSpec): CellBorder | 'none' | undefined {
    const key = side === 'L' ? 'left' : side === 'R' ? 'right' : side === 'T' ? 'top' : 'bottom';
    const cSides = cell.borders || {};
    const tSides = (tableBorder && tableBorder.borders) || {};
    if (cSides[key] !== undefined) return normalizeCellBorder(cSides[key]);
    if (cell.border) return { color: cell.border.color, width: cell.border.width };
    if (tSides[key] !== undefined) return normalizeCellBorder(tSides[key]);
    if (tableBorder && tableBorder.border) return { color: tableBorder.border.color, width: tableBorder.border.width };
    return undefined;
}

/** 构造一条单元格边框线 a:ln{side}（含 solidFill 颜色） */
function edgeLineXml(side: 'L' | 'R' | 'T' | 'B', b: CellBorder): BuilderNode {
    const w = b.width !== undefined ? b.width : 1;
    const color = b.color || '#000000';
    return xmlNode(`a:ln${side}`, { w: ptToEmu(w) },
        xmlNode('a:solidFill', xmlNode('a:srgbClr', { val: colorToHex(color) })));
}

/**
 * 构建表格单元格（a:tc）
 * @param {Object} ctx - 构建上下文
 * @param {Object} cell - 单元格 { text | paragraphs, colSpan, rowSpan, fill, border, borders, align, valign, ...样式 }
 * @param {Object} [tableBorder] - 表格级边框默认（type:'table' 的 border/borders）
 * @returns {Object} a:tc 节点
 */
function buildTableCell(ctx: SerializerContext, cell: SerializerTableCell, tableBorder?: TableBorderSpec): BuilderNode {
    const attrs: Record<string, unknown> = {};
    if (cell.colSpan && cell.colSpan > 1) attrs.gridSpan = cell.colSpan;
    if (cell.rowSpan && cell.rowSpan > 1) attrs.rowSpan = cell.rowSpan;
    // 被合并吞并的单元格：仍需输出节点，仅标记 hMerge/vMerge
    if (cell.hMerge) attrs.hMerge = '1';
    if (cell.vMerge) attrs.vMerge = '1';

    const defaults: RunStyle = {
        align: cell.align,
        fontSize: cell.fontSize,
        color: cell.color,
        bold: cell.bold,
        italic: cell.italic,
        underline: cell.underline,
        fontFace: cell.fontFace
    };
    const paragraphs = Array.isArray(cell.paragraphs) && cell.paragraphs.length
        ? cell.paragraphs
        : [{ text: cell.text !== undefined ? cell.text : '', rtl: cell.rtl }];

    const tcPrChildren: BuilderNode[] = [];
    // 边框（OOXML 顺序位在填充之前）；显式 'none' 输出 noFill，避免被表格样式网格补上
    for (const side of ['L', 'R', 'T', 'B'] as const) {
        const b = resolveBorderSide(side, cell, tableBorder);
        if (b === 'none') tcPrChildren.push(xmlNode(`a:ln${side}`, null, xmlNode('a:noFill')));
        else if (b) tcPrChildren.push(edgeLineXml(side, b));
    }
    // 对角线边框（a:lnTlToBr / a:lnBlToTr 本身就是 CT_LineProperties：
    // w/cap/cmpd/algn 与 a:solidFill 直接挂在它上面，不能再嵌一层 a:ln，否则 PowerPoint/WPS 会忽略）
    // CT_TableCellProperties 的 sequence 是 lnL/lnR/lnT/lnB/lnTlToBr/lnBlToTr/cell3D/fill，
    // 对角线必须在 fill 之前，否则 schema 非法且填充会遮住对角线。
    const diag = cell.borders && cell.borders.diagonal;
    if (diag) {
        const dc = (cell.border && cell.border.color) || '#000000';
        const dw = (cell.border && cell.border.width != null) ? cell.border.width : 1;
        const diagLine = (tag: string) => xmlNode(tag, { w: ptToEmu(dw), cap: 'flat', cmpd: 'sng', algn: 'ctr' },
            xmlNode('a:solidFill', xmlNode('a:srgbClr', { val: colorToHex(dc) })));
        if (diag === 'tlBr' || diag === 'both') tcPrChildren.push(diagLine('a:lnTlToBr'));
        if (diag === 'blTr' || diag === 'both') tcPrChildren.push(diagLine('a:lnBlToTr'));
    }
    if (cell.fill) {
        tcPrChildren.push(xmlNode('a:solidFill', xmlNode('a:srgbClr', { val: colorToHex(cell.fill) })));
    }

    // 单元格内边距：OOXML 中是 a:tcPr 的属性（marL/marR/marT/marB），
    // 之前写成自定义元素 <a:tableCellInsets> 属于非法 OOXML，PowerPoint/WPS 会整体忽略
    const anchorMap: Record<string, string> = { top: 't', middle: 'ctr', bottom: 'b' };
    // OOXML 规范：a:tcPr@anchor 省略时默认按 ECMA-376 取 t（顶端），与渲染端 getTableCellParams
    // 的默认（vertical-align:top）一致。因此始终写出 anchor（缺省 't'）既符合规范，
    // 又不覆盖居中——垂直居中在 OOXML 只能由单元格自身 anchor="ctr" 表达（无表格样式继承机制），
    // 而居中单元格会被解析端读回 valign 并保留为 anchor="ctr"。
    const anchor = cell.valign ? (anchorMap[cell.valign] ?? 't') : 't';
    const tcPrAttrs: Record<string, unknown> = { anchor };
    if (cell.inset) {
        const ins = cell.inset;
        if (ins.l != null) tcPrAttrs.marL = pxToEmu(ins.l);
        if (ins.r != null) tcPrAttrs.marR = pxToEmu(ins.r);
        if (ins.t != null) tcPrAttrs.marT = pxToEmu(ins.t);
        if (ins.b != null) tcPrAttrs.marB = pxToEmu(ins.b);
    }

    return xmlNode('a:tc', attrs,
        xmlNode('a:txBody', null,
            xmlNode('a:bodyPr', { wrap: 'square', rtlCol: 0 }),
            xmlNode('a:lstStyle'),
            ...paragraphs.map((p) => buildParagraph(ctx, p, defaults))
        ),
        xmlNode('a:tcPr', tcPrAttrs, ...tcPrChildren)
    );
}

/**
 * 构建表格元素（p:graphicFrame + a:graphic/a:graphicData/a:tbl）
 *
 * 输入 el 格式：
 * { type:'table', x,y,width,height, colWidths?: number[], rowHeights?: number[],
 *   rows: [ { height?, cells: [ { text | paragraphs, colSpan, rowSpan, fill, align, valign, ... } ] } ] }
 * 缺省 colWidths/rowHeights 时按整体尺寸均分。
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 表格元素 JSON
 * @returns {Object} p:graphicFrame 节点
 */
function buildTableElement(ctx: SerializerContext, el: SerializerElement): BuilderNode {
    const id = assignId(ctx, el);
    const rows = el.rows || [];
    const width = el.width || 0;
    const height = el.height || 0;

    // 列宽：显式优先，否则均分
    const colCount = el.colWidths && el.colWidths.length
        ? el.colWidths.length
        : Math.max(0, ...rows.map((r) => (r.cells || []).length));
    const colWidths = el.colWidths && el.colWidths.length
        ? el.colWidths
        : new Array(colCount).fill(colCount ? width / colCount : 0);

    // 行高：行级 height > rowHeights > 均分
    const rowHeights = rows.map((r, i) =>
        r.height !== undefined
            ? r.height
            : (el.rowHeights && el.rowHeights[i] !== undefined
                ? el.rowHeights[i]
                : (rows.length ? height / rows.length : 0)));

    const gridCols = colWidths.map((w) => xmlNode('a:gridCol', { w: pxToEmu(w) }));
    // 记录引用到的样式 ID：写 tableStyles.xml 时为其补上等价定义
    const tableStyleId = el.tableStyleId || DEFAULT_TABLE_STYLE_ID;
    if (ctx.tableStyleIds) {
        ctx.tableStyleIds.add(tableStyleId);
    }
    const trNodes = rows.map((row, ri) =>
        xmlNode('a:tr', { h: pxToEmu(rowHeights[ri]) },
            ...(row.cells || []).map((cell) => {
                const merged: SerializerTableCell = { ...cell };
                if (merged.inset == null && el.tableInset != null) merged.inset = el.tableInset;
                const cdiag = merged.borders && merged.borders.diagonal;
                if (el.tableDiagonal && !cdiag) merged.borders = { ...(merged.borders || {}), diagonal: el.tableDiagonal } as TableBorders;
                return buildTableCell(ctx, merged, { border: el.border, borders: el.borders });
            })
        )
    );

    return xmlNode('p:graphicFrame', null,
        xmlNode('p:nvGraphicFramePr', null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Table ${id - 1}`)),
            xmlNode('p:cNvGraphicFramePr', null, xmlNode('a:graphicFrameLocks', { noGrp: 1 })),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:xfrm', null,
            xmlNode('a:off', { x: pxToEmu(el.x || 0), y: pxToEmu(el.y || 0) }),
            xmlNode('a:ext', { cx: pxToEmu(width), cy: pxToEmu(height) })
        ),
        xmlNode('a:graphic', null,
            xmlNode('a:graphicData', { uri: NS.table },
                xmlNode('a:tbl', null,
                    xmlNode('a:tblPr', { firstRow: 1, bandRow: 1 },
                        // tableStyleId 必须是 a:tblPr 的子元素（写成属性为非法 OOXML，PowerPoint/解析器都无法识别）
                        xmlNode('a:tableStyleId', null, tableStyleId)),
                    xmlNode('a:tblGrid', null, ...gridCols),
                    ...trNodes
                )
            )
        )
    );
}

/** 规整为数组（tXml 单节点为对象、多节点为数组） */
function toArray(v: unknown): unknown[] {
    if (v === undefined || v === null) return [];
    return Array.isArray(v) ? v : [v];
}

/**
 * 将 tXml simplify 形态的原始节点还原为构建器节点（含 rId 重映射）
 * @param {string} tag - 标签名
 * @param {Object|string} node - 原始节点内容
 * @param {Object} remap - 旧 rId → 新 rId 映射
 * @returns {Object} BuilderNode
 */
function rawNodeToBuilder(tag: string, node: unknown, remap: Record<string, string>): BuilderNode {
    if (node === null || node === undefined) return xmlNode(tag, null);
    if (typeof node !== 'object') return xmlNode(tag, null, String(node));

    const src = node as Record<string, unknown>;
    const attrs: Record<string, unknown> = {};
    const srcAttrs = (src.attrs || {}) as Record<string, unknown>;
    for (const k of Object.keys(srcAttrs)) {
        // `order` 是解析器为保留子节点顺序加的内部标记（OOXML 无此属性），
        // 原样回写会产出非法 XML，PowerPoint 打开时可能提示「需要修复」。
        if (k === 'order') continue;
        const raw = String(srcAttrs[k]);
        attrs[k] = remap[raw] || raw;
    }

    const children: (BuilderNode | string)[] = [];
    for (const k of Object.keys(src)) {
        if (k === 'attrs') continue;
        for (const child of toArray(src[k])) {
            if (child === null || child === undefined) continue;
            if (typeof child === 'object') children.push(rawNodeToBuilder(k, child, remap));
            else children.push(xmlNode(k, null, String(child)));
        }
    }
    return xmlNode(tag, attrs, ...children);
}

/**
 * 用 __raw 原样回写元素（语义层未覆盖时的无损兜底）
 *
 * 载荷形如 { tag, node, rels, parts }（解析端产出）：
 * - rels 中的旧 rId 会在当前 ctx 中重新登记，节点内的 r:* 属性同步重写为新 rId；
 * - parts 登记到 ctx.parts，由上层（jsonToPptx / addSlide）写入 zip 并声明 Content-Types。
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 元素 JSON（需含 __raw）
 * @returns {Object|null} 构建器节点；__raw 缺失或格式不符时返回 null
 */
export function buildRawElement(ctx: SerializerContext, el: SerializerElement): BuilderNode | null {
    const payload = el.__raw as SerializerRawPayload | undefined;
    if (!payload || typeof payload !== 'object' || !payload.tag) return null;

    // 关系重映射：旧 rId → 新 rId
    // 载荷中的 target 为 zip 内绝对路径（ppt/...），写入 slide rels 需转换为 ../ 相对路径
    const remap: Record<string, string> = {};
    for (const [oldRid, rel] of Object.entries(payload.rels || {})) {
        if (!rel || !rel.target) continue;
        const target = rel.target.startsWith('ppt/') ? `../${rel.target.slice(4)}` : rel.target;
        remap[oldRid] = addRelationship(ctx, rel.type, target, rel.external);
    }

    // 附属部件登记
    for (const part of payload.parts || []) {
        if (part && part.path) ctx.parts.push(part);
    }

    // __raw 原样回写时 cNvPr@id 保持源文件值，不经过 assignId。登记映射，
    // 否则动画（p:spTgt@spid）无法精确指向这类元素。
    const rawId = rawShapeId(payload.node);
    const elId = (el as any).id;
    if (elId != null && rawId != null) ctx.idMap[String(elId)] = Number(rawId);

    return rawNodeToBuilder(payload.tag, payload.node, remap);
}

/** 从原始形状节点里取 p:cNvPr@id（即 OOXML spid） */
function rawShapeId(node: any): string | undefined {
    if (!node || typeof node !== 'object') return undefined;
    for (const k of ['p:nvSpPr', 'p:nvPicPr', 'p:nvCxnSpPr', 'p:nvGraphicFramePr', 'p:nvGrpSpPr']) {
        const nv = node[k];
        if (!nv) continue;
        const cNvPr = Array.isArray(nv['p:cNvPr']) ? nv['p:cNvPr'][0] : nv['p:cNvPr'];
        if (cNvPr && cNvPr.attrs && cNvPr.attrs.id != null) return String(cNvPr.attrs.id);
    }
    return undefined;
}

/**
 * 构建单个幻灯片元素节点
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 元素 JSON
 * @returns {Promise<Object|null>} 元素节点；语义层不支持且无 __raw 时返回 null
 */
/** 构建分组元素（p:grpSp），递归构建子元素 */
async function buildGroupElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const children = el.children || [];
    const childNodes: BuilderNode[] = [];
    // 'page' 模式：子元素坐标是页绝对坐标，构建时减 group 偏移转为组内局部坐标（OOXML 标准）
    const pageCoords = el.childrenCoordinates === 'page';
    const gx = el.x || 0;
    const gy = el.y || 0;
    for (const c of children) {
        const cc = pageCoords ? { ...c, x: (c.x || 0) - gx, y: (c.y || 0) - gy } : c;
        const n = await buildElement(ctx, cc);
        if (!n) continue;
        // gauge 等元素返回多个节点（形状组合），展开加入 group 子节点
        if (Array.isArray(n)) childNodes.push(...(n as BuilderNode[]));
        else childNodes.push(n);
    }
    const w = pxToEmu(el.width || 0);
    const h = pxToEmu(el.height || 0);
    // 组合级填充（grpSpPr 的 fill）：子形状 a:grpFill 继承它；OOXML 顺序在 a:xfrm 之后
    const grpFillNode = await buildFillNode(ctx, el.fill as SerializerElement['fill']);
    return xmlNode('p:grpSp',
        null,
        xmlNode('p:nvGrpSpPr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Group ${id - 1}`)),
            xmlNode('p:cNvGrpSpPr'),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:grpSpPr',
            null,
            xmlNode('a:xfrm',
                {
                    // OOXML 旋转单位为 1/60000 度（60000 = 1°）
                    rot: el.rotation ? Math.round(el.rotation * 60000) : undefined,
                    flipH: el.flipH ? 1 : undefined,
                    flipV: el.flipV ? 1 : undefined
                },
                xmlNode('a:off', { x: pxToEmu(el.x || 0), y: pxToEmu(el.y || 0) }),
                xmlNode('a:ext', { cx: w, cy: h }),
                xmlNode('a:chOff', { x: 0, y: 0 }),
                xmlNode('a:chExt', { cx: w, cy: h })
            ),
            grpFillNode
        ),
        // OOXML（CT_GroupShape）：grpSp 的子形状是其直接子节点，不包 p:spTree
        ...childNodes
    );
}

/** 1×1 透明 PNG（base64）：媒体元素缺省海报时的占位，避免 a:blip 指向非图片关系 */
const TRANSPARENT_PNG_BASE64 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

/** 构建视频/音频媒体元素（p:pic + 媒体关系） */
async function buildMediaElement(ctx: SerializerContext, el: SerializerElement, kind: 'video' | 'audio') {
    const id = assignId(ctx, el);
    ctx.mediaIndex++;
    const ext = el.extension || (kind === 'video' ? 'mp4' : 'm4a');
    const mediaName = `${kind}${ctx.mediaIndex}.${ext}`;
    const { base64 } = await resolveImageData({ type: 'image', data: el.data, src: el.src, extension: ext } as SerializerElement);
    ctx.media.push({ name: mediaName, base64 });
    const embedRelId = addRelationship(ctx, kind === 'video' ? REL_TYPES.video : REL_TYPES.audio, `../media/${mediaName}`);
    // a:blip 必须指向图片关系。缺省海报时给一张 1×1 透明 PNG，
    // 不能沿用媒体关系（否则 PowerPoint 拿到 mp4/mp3 当图片解码，形状无法显示）
    let posterRelId = '';
    if (el.poster && (el.poster.data || el.poster.src)) {
        ctx.mediaIndex++;
        const pExt = el.poster.extension || 'png';
        const pName = `image${ctx.mediaIndex}.${pExt}`;
        const pData = await resolveImageData({ type: 'image', data: el.poster.data, src: el.poster.src, extension: pExt } as SerializerElement);
        ctx.media.push({ name: pName, base64: pData.base64 });
        posterRelId = addRelationship(ctx, REL_TYPES.image, `../media/${pName}`);
    } else {
        ctx.mediaIndex++;
        const pName = `image${ctx.mediaIndex}.png`;
        ctx.media.push({ name: pName, base64: TRANSPARENT_PNG_BASE64 });
        posterRelId = addRelationship(ctx, REL_TYPES.image, `../media/${pName}`);
    }
    const mediaFileNode = kind === 'video'
        ? xmlNode('a:videoFile', { 'r:link': embedRelId })
        : xmlNode('a:audioFile', { 'r:link': embedRelId });
    return xmlNode('p:pic',
        null,
        xmlNode('p:nvPicPr',
            null,
            xmlNode('p:cNvPr', {
                ...cNvPrAttrs(el, id, el.name || `${kind} ${id}`),
                jdocLoop: (el as any).loop ? '1' : null,
                jdocAutoplay: (el as any).autoplay ? '1' : null,
                jdocCrossSlide: (el as any).crossSlide ? '1' : null,
                jdocMuted: (el as any).muted ? '1' : null,
                jdocVolume: (el as any).volume != null ? String((el as any).volume) : null,
                jdocTrimStart: (el as any).trimStart != null ? String((el as any).trimStart) : null,
                jdocTrimEnd: (el as any).trimEnd != null ? String((el as any).trimEnd) : null,
                jdocFadeIn: (el as any).fadeIn != null ? String((el as any).fadeIn) : null,
                jdocFadeOut: (el as any).fadeOut != null ? String((el as any).fadeOut) : null
            }),
            xmlNode('p:cNvPicPr'),
            xmlNode('p:nvPr', null, mediaFileNode)
        ),
        xmlNode('p:blipFill', null, xmlNode('a:blip', { 'r:embed': posterRelId }), xmlNode('a:stretch', null, xmlNode('a:fillRect'))),
        xmlNode('p:spPr',
            null,
            // 媒体 pic 必须带位置尺寸，否则解析端与 PowerPoint 都无法定位
            buildXfrm(el),
            xmlNode('a:prstGeom', { prst: 'rect' }, xmlNode('a:avLst')))
    );
}

/** SmartArt 图示命名空间 */
const DGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';

/** 生成确定性的 uniqueId（GUID 形态，便于被 PowerPoint 接受） */
function diagramUniqueId(seed: number): string {
    const hex = (seed & 0xfffffff).toString(16).padStart(8, '0');
    return `{A1B2C3D4-0000-0000-0000-${('00000000' + hex).slice(-12)}}`;
}

/** diagramType → dgm:cat type 缩写 */
function diagramCat(type: string): string {
    const map: Record<string, string> = {
        list: 'list', hierarchy: 'hier', orgChart: 'hier',
        process: 'process', cycle: 'cycle', pyramid: 'pyra', matrix: 'matrix'
    };
    return map[type] || 'list';
}

/** 构建图示数据模型（dataN.xml）：point + connector 树 */
function buildDiagramDataModel(nodes: DiagramNode[]): string {
    let modelId = 0;
    const points = [`<dsdgm:pt modelId="0" type="doc"><dsdgm:extLst/></dsdgm:pt>`];
    const connectors: string[] = [];
    // 同时生成可渲染的 p:drawing/p:spTree（结构级：按层级缩进堆叠，供解析端直接渲染文字）
    const sps: string[] = [];
    let row = 0;
    const EMU = 914400;
    const walk = (ns: DiagramNode[], parentId: number, depth: number) => {
        for (const node of ns) {
            modelId++;
            const mid = modelId;
            const text = escapeXml(node.text || '');
            points.push(
                `<dsdgm:pt modelId="${mid}" type="node">` +
                `<dsdgm:prSet loColr="none" hiColr="none"/>` +
                `<dsdgm:spPr/>` +
                `<dsdgm:t><dsdgm:str val="${text}"/></dsdgm:t>` +
                `<dsdgm:extLst/></dsdgm:pt>`
            );
            const cxnId = 1000 + mid;
            connectors.push(`<dsdgm:cxn modelId="${cxnId}" type="parOf" srcId="${parentId}" destId="${mid}"/>`);
            const x = Math.round(depth * EMU * 1.4);
            const y = Math.round(row * EMU * 0.7);
            row++;
            const fill = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'][depth % 6];
            sps.push(
                `<p:sp><p:nvSpPr><p:cNvPr id="${mid}" name="Node${mid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
                `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="2286000" cy="370840"/></a:xfrm>` +
                `<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>` +
                `<a:solidFill><a:schemeClr val="${fill}"/></a:solidFill>` +
                `<a:ln><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln>` +
                `</p:spPr>` +
                `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400" b="1"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
            );
            if (node.children && node.children.length) walk(node.children, mid, depth + 1);
        }
    };
    walk(nodes, 0, 0);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dsdgm:dataModel xmlns:dsdgm="${DGML_NS}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
        `<dsdgm:ptLst>${points.join('')}</dsdgm:ptLst>` +
        `<dsdgm:cxnLst>${connectors.join('')}</dsdgm:cxnLst>` +
        `<p:drawing><p:spTree>` +
        `<p:nvGrpSpPr><p:cNvPr id="1" name="Diagram"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
        sps.join('') +
        `</p:spTree></p:drawing>` +
        `</dsdgm:dataModel>`;
}

/**
 * 构建图示布局（layoutN.xml）。
 *
 * 根元素结构与微软原生 layoutDef 一致：title → desc → catLst → sampData → styleData →
 * clrData → layoutNode。nodeLst/connLst/ruleLst/algLst 并不属于 CT_DiagramDefinition，
 * 此前挂在根节点会让 PowerPoint 判定部件损坏。算法与方向信息放在 layoutNode/dgm:alg 里，
 * dgm:param 只用微软原生部件中实际出现过的参数值域。
 */
function buildDiagramLayout(type: string, seed: number): string {
    const cat = diagramCat(type);
    const uid = diagramUniqueId(seed * 4 + 1);
    const profiles: Record<string, { alg: string; dir: string }> = {
        hier: { alg: 'hierChild', dir: 'b' },
        process: { alg: 'snake', dir: 'r' },
        cycle: { alg: 'cycle', dir: 'r' },
        pyra: { alg: 'pyra', dir: 't' },
        matrix: { alg: 'matrix', dir: 'b' },
        list: { alg: 'lin', dir: 'b' }
    };
    const profile = profiles[cat] || profiles.list;
    // 仅使用 examples/Sample_12.pptx 的原生 layoutDef 中出现的参数（值域确定）。
    const algParams: Record<string, string> = {
        cycle: '<dgm:param type="stAng" val="0"/><dgm:param type="spanAng" val="360"/>',
        conn: '<dgm:param type="connRout" val="curve"/><dgm:param type="endSty" val="noArr"/>'
    };
    const algXml = (a: string) => `<dgm:alg type="${a}">${algParams[a] || ''}</dgm:alg>`;
    // sampData/styleData/clrData 各自持有一个最小 dataModel（ptLst → cxnLst → bg → whole）
    const dataModel = (count: number) => {
        const pts = Array.from({ length: count }, (_, i) =>
            `<dgm:pt modelId="${i}"${i === 0 ? ' type="doc"' : ''}/>`).join('');
        return `<dgm:dataModel><dgm:ptLst>${pts}</dgm:ptLst>` +
            (count > 1 ? `<dgm:cxnLst><dgm:cxn modelId="${count}" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst>` : '<dgm:cxnLst/>') +
            `<dgm:bg/><dgm:whole/></dgm:dataModel>`;
    };

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dgm:layoutDef xmlns:dgm="${DGML_NS}" uniqueId="${uid}" minVer="2.0.0.0" ` +
        `defStyle="urn:microsoft.com/office/officeart/2005/8/diagramStyle">` +
        `<dgm:title val="${escapeXml(type)}"/><dgm:desc val="pptx-parser generated diagram"/>` +
        `<dgm:catLst><dgm:cat type="${cat}" pri="1000"/></dgm:catLst>` +
        `<dgm:sampData>${dataModel(4)}</dgm:sampData>` +
        `<dgm:styleData>${dataModel(1)}</dgm:styleData><dgm:clrData>${dataModel(1)}</dgm:clrData>` +
        `<dgm:layoutNode name="ROOT">${algXml(profile.alg)}` +
        `<dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>` +
        `<dgm:forEach name="nodes" axis="ch" ptType="node">` +
        `<dgm:layoutNode name="NODE" styleLbl="node">` +
        `<dgm:alg type="tx"/><dgm:shp type="rect" txBox="1"/></dgm:layoutNode>` +
        `</dgm:forEach></dgm:layoutNode>` +
        `<dgm:extLst/></dgm:layoutDef>`;
}

/** 样式标签名：layoutDef 的 layoutNode@styleLbl 与 colors/quickStyle 中的 styleLbl 对应 */
const DIAGRAM_STYLE_LABELS = ['node', 'asst', 'doc', 'conn'];
const DIAGRAM_ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];

/** 构建图示配色（colorsN.xml）：styleLbl 是 colorsDef 的直接子节点，不是 styleLblLst */
function buildDiagramColors(type: string, seed: number): string {
    const uid = diagramUniqueId(seed * 4 + 2);
    const styleLbls = DIAGRAM_STYLE_LABELS.map((lbl, i) => {
        const accent = DIAGRAM_ACCENTS[i % DIAGRAM_ACCENTS.length];
        return `<dgm:styleLbl name="${lbl}">` +
            `<dgm:fillClrLst meth="repeat"><a:schemeClr val="${accent}"/></dgm:fillClrLst>` +
            `<dgm:linClrLst meth="repeat"><a:schemeClr val="${accent}"><a:lumMod val="75000"/></a:schemeClr></dgm:linClrLst>` +
            `<dgm:effectClrLst/><dgm:txLinClrLst/>` +
            `<dgm:txFillClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:txFillClrLst>` +
            `<dgm:txEffectClrLst/></dgm:styleLbl>`;
    }).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dgm:colorsDef xmlns:dgm="${DGML_NS}" xmlns:a="${A_NS}" uniqueId="${uid}">` +
        `<dgm:title val=""/><dgm:desc val=""/>` +
        `<dgm:catLst><dgm:cat type="accent1" pri="1000"/></dgm:catLst>` +
        `${styleLbls}</dgm:colorsDef>`;
}

/** 构建图示快速样式（quickStyleN.xml）：根为 dgm:styleDef，styleLbl 内按 a:*Ref 顺序 */
function buildDiagramQuickStyle(type: string, seed: number): string {
    const uid = diagramUniqueId(seed * 4 + 3);
    const scene3d = `<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>`;
    const styleLbls = DIAGRAM_STYLE_LABELS.map((lbl) => {
        const idx = 1;
        return `<dgm:styleLbl name="${lbl}">${scene3d}<dgm:txPr/><dgm:style>` +
            `<a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef>` +
            `<a:fillRef idx="${idx}"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef>` +
            `<a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>` +
            `<a:fontRef idx="minor"/></dgm:style></dgm:styleLbl>`;
    }).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dgm:styleDef xmlns:dgm="${DGML_NS}" xmlns:a="${A_NS}" uniqueId="${uid}">` +
        `<dgm:title val=""/><dgm:desc val=""/>` +
        `<dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>` +
        `${scene3d}${styleLbls}</dgm:styleDef>`;
}

/** dsp:drawing (缓存绘图) 命名空间 —— 注意是 microsoft 扩展命名空间，解析端会整体 dsp:→p: 替换 */
const DSP_NS = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** 单个 SmartArt 节点布局结果（EMU 坐标系，相对 drawing 画布原点） */
interface DiagShape {
    x: number; y: number; w: number; h: number;
    text: string;
    /** 填充主题色（accent1..accent6） */
    fill: string;
    /** 'line' 为连线（细长矩形、无文字无边框），缺省为普通节点 */
    kind?: 'node' | 'line';
}

function countNodes(ns: DiagramNode[]): number {
    let c = 0;
    for (const n of ns) { c++; if (n.children) c += countNodes(n.children); }
    return c;
}
function maxDepth(ns: DiagramNode[], d = 0): number {
    let m = d;
    for (const n of ns) if (n.children) m = Math.max(m, maxDepth(n.children, d + 1));
    return m;
}

/**
 * 按 diagramType 计算各节点的绝对位置/尺寸（EMU）。
 * 这是与 PowerPoint 布局引擎"意图对齐"的简化布局（非像素级），保证：
 * 形状带主题色填充与白色文字、层级/循环/金字塔等结构清晰可见。
 */
function layoutDiagram(type: string, nodes: DiagramNode[], W: number, H: number): DiagShape[] {
    const out: DiagShape[] = [];
    const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
    /** 连线粗细（EMU），用细长矩形充当连接线，避免依赖连接器渲染 */
    const lw = Math.max(1, Math.round(pxToEmu(2)));
    /** 追加一段轴对齐连线（kind='line'）：标准 cxnSp 直线连接器，包围盒退化（一维为 0 表示纯水平/纯垂直） */
    const line = (x: number, y: number, w: number, h: number) => {
        // 允许退化（一维为 0 表示纯水平/垂直直线连接器），两维皆为 0 则跳过
        if (w < 0 || h < 0 || (w === 0 && h === 0)) return;
        out.push({ x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h), text: '', fill: accents[0], kind: 'line' });
    };
    const push = (s: Omit<DiagShape, 'fill'>, depth: number, idx: number) =>
        out.push({ ...s, fill: accents[(type === 'list' || type === 'process') ? idx % 6 : depth % 6] });

    if (type === 'list' || type === 'process') {
        const n = Math.max(1, countNodes(nodes));
        const gap = Math.round(H * 0.04);
        const cellH = Math.round((H - gap * (n - 1)) / n);
        let i = 0;
        const walk = (ns: DiagramNode[]) => {
            for (const node of ns) {
                push({ x: Math.round(W * 0.04), y: i * (cellH + gap), w: Math.round(W * 0.92), h: cellH, text: node.text }, 0, i);
                i++;
                if (node.children) walk(node.children);
            }
        };
        walk(nodes);
        // 相邻节点间的垂直连接线（流程感）
        for (let k = 0; k < n - 1; k++) {
            line(W * 0.5, k * (cellH + gap) + cellH, 0, gap);
        }
    } else if (type === 'hierarchy' || type === 'orgChart') {
        const depthMax = Math.max(1, maxDepth(nodes) + 1);
        const levelH = Math.round(H / depthMax);
        const boxH = Math.round(levelH * 0.72);
        const boxW = Math.round(Math.min(W * 0.26, W / Math.max(2, countNodes(nodes) / depthMax)));
        const links: Array<{ px: number; pyB: number; cx: number; cyT: number }> = [];
        const place = (ns: DiagramNode[], x0: number, x1: number, depth: number) => {
            const span = (x1 - x0) / ns.length;
            ns.forEach((node, idx) => {
                const cx0 = x0 + span * idx, cx1 = x0 + span * (idx + 1);
                const centre = (cx0 + cx1) / 2;
                const x = Math.round(centre - boxW / 2);
                const y = Math.round(depth * levelH + (levelH - boxH) / 2);
                push({ x, y, w: boxW, h: boxH, text: node.text }, depth, 0);
                if (node.children && node.children.length) {
                    const cspan = (cx1 - cx0) / node.children.length;
                    const cyT = Math.round((depth + 1) * levelH + (levelH - boxH) / 2);
                    node.children.forEach((_, ci) => {
                        links.push({ px: centre, pyB: y + boxH, cx: cx0 + cspan * ci + cspan / 2, cyT });
                    });
                    place(node.children, cx0, cx1, depth + 1);
                }
            });
        };
        place(nodes, 0, W, 0);
        // 肘形连线：父底中心 →（竖）层间中线 →（横）子中心 →（竖）子顶中心（对齐 PowerPoint 组织结构图）
        for (const lk of links) {
            const midY = (lk.pyB + lk.cyT) / 2;
            line(lk.px, lk.pyB, 0, midY - lk.pyB);
            if (Math.abs(lk.cx - lk.px) > lw) {
                const x1 = Math.min(lk.px, lk.cx), x2 = Math.max(lk.px, lk.cx);
                line(x1, midY, x2 - x1, 0);
            }
            line(lk.cx, midY, 0, lk.cyT - midY);
        }
    } else if (type === 'cycle') {
        const n = Math.max(1, countNodes(nodes));
        const boxW = Math.round(Math.min(W * 0.22, H * 0.22));
        const boxH = boxW;
        const cx = W / 2, cy = H / 2;
        const rx = W / 2 - boxW / 2 - Math.round(W * 0.05);
        const ry = H / 2 - boxH / 2 - Math.round(H * 0.05);
        let i = 0;
        const walk = (ns: DiagramNode[]) => {
            for (const node of ns) {
                const ang = (2 * Math.PI * i) / n - Math.PI / 2;
                push({ x: Math.round(cx + rx * Math.cos(ang) - boxW / 2), y: Math.round(cy + ry * Math.sin(ang) - boxH / 2), w: boxW, h: boxH, text: node.text }, 0, i);
                i++;
                if (node.children) walk(node.children);
            }
        };
        walk(nodes);
    } else if (type === 'pyramid') {
        const n = Math.max(1, countNodes(nodes));
        const cellH = Math.round(H / n);
        let i = 0;
        const walk = (ns: DiagramNode[]) => {
            for (const node of ns) {
                const t = (i + 0.5) / n;
                const w = Math.round(W * (0.34 + 0.62 * t));
                push({ x: Math.round((W - w) / 2), y: Math.round(i * cellH), w, h: cellH - Math.round(H * 0.02), text: node.text }, 0, i);
                i++;
                if (node.children) walk(node.children);
            }
        };
        walk(nodes);
    } else {
        return layoutDiagram('list', nodes, W, H);
    }
    return out;
}

/**
 * 构建缓存绘图部件 drawingN.xml（dsp:drawing 根）。
 * 写入按 layoutDiagram 算好的每个节点 dsp:sp（a:xfrm 绝对坐标 + a:solidFill 主题色 + 白色文字）。
 * 这是与 PowerPoint 对齐的关键：PowerPoint 打开即呈现完整图示，解析端走 diagramDrawing 回退路径渲染同款。
 * @param type diagramType
 * @param seed 部件编号（= diagramIndex）
 * @param nodes 节点树
 * @param W drawing 画布宽（EMU，= graphicFrame 宽）
 * @param H drawing 画布高（EMU，= graphicFrame 高）
 */
function buildDiagramDrawing(type: string, seed: number, nodes: DiagramNode[], W: number, H: number): string {
    const shapes = layoutDiagram(type, nodes, W, H);
    let spid = 2;
    const sps = shapes.map((s, idx) => {
        const id = spid++;
        const modelId = diagramUniqueId(seed * 100 + idx + 1);
        const xfrm = `<a:xfrm><a:off x="${s.x}" y="${s.y}"/><a:ext cx="${s.w}" cy="${s.h}"/></a:xfrm>`;
        if (s.kind === 'line') {
            // 连线：标准 dsp:cxnSp（解析端重写为 p:cxnSp）直线连接器，a:prstGeom=straightConnector1，
            // 包围盒退化（一维为 0 表示纯水平/垂直），线宽与颜色由 a:ln 表达（无填充、无文字）。
            const lwEmu = Math.max(9525, Math.round(pxToEmu(2)));
            return `<dsp:cxnSp modelId="${escapeXml(modelId)}"><dsp:nvCxnSpPr><dsp:cNvPr id="${id}" name="Connector ${id}"/><dsp:cNvCxnSpPr><a:stCxn id="0" idx="0"/><a:endCxn id="0" idx="0"/></dsp:cNvCxnSpPr><dsp:nvPr/></dsp:nvCxnSpPr>` +
                `<dsp:spPr bwMode="auto">${xfrm}` +
                `<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>` +
                `<a:ln w="${lwEmu}"><a:solidFill><a:schemeClr val="${s.fill}"/></a:solidFill></a:ln>` +
                `</dsp:spPr>` +
                `</dsp:cxnSp>`;
        }
        const sz = Math.max(900, Math.min(2200, Math.round((s.h / 914400) * 1200))); // 字号随框高自适应（EMU→pt*100）
        return `<dsp:sp modelId="${escapeXml(modelId)}"><dsp:nvSpPr><dsp:cNvPr id="${id}" name="Node ${id}"/><dsp:cNvSpPr/></dsp:nvSpPr>` +
            `<dsp:spPr bwMode="auto">${xfrm}` +
            `<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>` +
            `<a:solidFill><a:schemeClr val="${s.fill}"/></a:solidFill>` +
            `<a:ln><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln>` +
            `</dsp:spPr>` +
            `<dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>` +
            `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:rPr>` +
            `<a:t>${escapeXml(s.text)}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`;
    }).join('');

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dsp:drawing xmlns:dsp="${DSP_NS}" xmlns:a="${A_NS}" xmlns:r="${NS.r}">` +
        `<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="1" name="Diagram"/><dsp:cNvGrpSpPr/><dsp:nvPr/></dsp:nvGrpSpPr>` +
        `<dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${W}" cy="${H}"/><a:chOff x="0" y="0"/><a:chExt cx="${W}" cy="${H}"/></a:xfrm></dsp:grpSpPr>` +
        sps +
        `</dsp:spTree></dsp:drawing>`;
}

/**
 * 从解析端缓存的绘图形状（el.shapes，见 json-from-pptx extractDiagramShapes）重建 dsp:drawing。
 * 没有它，解析→导出后 diagrams/drawingN.xml 会由 nodes（解析端为空）生成空绘图，
 * SmartArt 的全部图形在解析器与预览端里消失，只剩文字。
 */
function buildDiagramDrawingFromShapes(shapes: DiagramShapeCache[], W: number, H: number): string {
    const hex = (c?: string) => (c ? colorToHex(c) : '');
    let spid = 2;
    const sps = shapes.map((s, idx) => {
        const id = spid++;
        const modelId = diagramUniqueId(idx + 1);
        const flips = `${s.flipH ? ' flipH="1"' : ''}${s.flipV ? ' flipV="1"' : ''}`;
        const xfrm = `<a:xfrm${flips}><a:off x="${pxToEmu(s.x)}" y="${pxToEmu(s.y)}"/><a:ext cx="${pxToEmu(s.width)}" cy="${pxToEmu(s.height)}"/></a:xfrm>`;
        const adjust = s.adjust && Object.keys(s.adjust).length
            ? Object.entries(s.adjust).map(([name, val]) => `<a:gd name="${name}" fmla="val ${val}"/>`).join('')
            : '';
        const geom = `<a:prstGeom prst="${escapeXml(s.prst || 'rect')}"><a:avLst>${adjust}</a:avLst></a:prstGeom>`;
        const fillXml = (s.fill === 'none' || !s.fill)
            ? (s.fill === 'none' ? '<a:noFill/>' : '')
            : `<a:solidFill><a:srgbClr val="${hex(s.fill)}"/></a:solidFill>`;
        const lw = Math.max(9525, pxToEmu(s.lineWidth || 0.75));
        // 箭头（a:headEnd/a:tailEnd）：解析端已提取进 PptxDiagramShape，
        // 缺此发射则 round-trip 与 relayout 的流程箭头全部丢失
        const headEnd = s.startArrow ? `<a:headEnd type="${escapeXml(s.startArrow)}" w="med" len="med"/>` : '';
        const tailEnd = s.endArrow ? `<a:tailEnd type="${escapeXml(s.endArrow)}" w="med" len="med"/>` : '';
        const lineXml = s.lineColor || headEnd || tailEnd
            ? `<a:ln w="${lw}">${s.lineColor ? `<a:solidFill><a:srgbClr val="${hex(s.lineColor)}"/></a:solidFill>` : ''}${headEnd}${tailEnd}</a:ln>`
            : '';
        const anchor = s.anchor === 't' ? 't' : s.anchor === 'b' ? 'b' : 'ctr';
        const algn = s.align === 'l' ? 'l' : s.align === 'r' ? 'r' : 'ctr';
        const sz = Math.max(900, Math.min(4000, Math.round((s.fontSize || 12) * 100)));
        const lines = String(s.text || '').split('\n').map((line) =>
            `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="${sz}"${s.bold ? ' b="1"' : ''}>` +
            (s.color ? `<a:solidFill><a:srgbClr val="${hex(s.color)}"/></a:solidFill>` : '') +
            `</a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
        ).join('');
        const txBody = s.text
            ? `<dsp:txBody><a:bodyPr anchor="${anchor}"/><a:lstStyle/>${lines}</dsp:txBody>`
            : `<dsp:txBody><a:bodyPr anchor="${anchor}"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dsp:txBody>`;
        if (s.connector) {
            return `<dsp:cxnSp modelId="${escapeXml(modelId)}"><dsp:nvCxnSpPr><dsp:cNvPr id="${id}" name="Connector ${id}"/><dsp:cNvCxnSpPr/><dsp:nvPr/></dsp:nvCxnSpPr>` +
                `<dsp:spPr bwMode="auto">${xfrm}${geom}<a:noFill/>${lineXml}</dsp:spPr></dsp:cxnSp>`;
        }
        return `<dsp:sp modelId="${escapeXml(modelId)}"><dsp:nvSpPr><dsp:cNvPr id="${id}" name="Node ${id}"/><dsp:cNvSpPr/></dsp:nvSpPr>` +
            `<dsp:spPr bwMode="auto">${xfrm}${geom}${fillXml}${lineXml}</dsp:spPr>${txBody}</dsp:sp>`;
    }).join('');

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
        `<dsp:drawing xmlns:dsp="${DSP_NS}" xmlns:a="${A_NS}" xmlns:r="${NS.r}">` +
        `<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="1" name="Diagram"/><dsp:cNvGrpSpPr/><dsp:nvPr/></dsp:nvGrpSpPr>` +
        `<dsp:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${W}" cy="${H}"/><a:chOff x="0" y="0"/><a:chExt cx="${W}" cy="${H}"/></a:xfrm></dsp:grpSpPr>` +
        sps +
        `</dsp:spTree></dsp:drawing>`;
}

/**
 * 构建 SmartArt 图示元素（p:graphicFrame + 原生 diagrams/* 部件）
 * 生成 data/layout/colors/quickStyle 四件套，并登记幻灯片 → dataN.xml 关系；
 * 四部件由上层（jsonToPptx / editPptx.addSlide）写入 ppt/diagrams/ 并补 dataN.xml.rels。
 *
 * 解析端数据（texts + shapes）：texts 重建 data 部件文本，shapes 重建缓存绘图；
 * 创作端数据（nodes）：走 layoutDiagram 布局。
 *
 * 布局部件：layoutDef 带分类算法参数/节点形状定义，colorsDef 与 quickStyleDef 为每个样式标签
 * 提供完整主题色与样式引用；视觉由 dsp:drawing 缓存保证。已有原件的编辑往返直接复用 __raw 部件。
 * 剩余边界：新建图示在 PowerPoint 内的「重新布局」是否按预期工作，依赖目标 Office 版本的严格校验，
 * 需真机验证；本库无法替代微软原版 SmartArt 模板。
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 图示元素 JSON { type:'diagram', diagramType, nodes? | texts?+shapes? }
 * @returns {Promise<Object>} p:graphicFrame 节点
 */
/**
 * 重布局场景下复用 __raw.parts 中的原始 diagram 部件内容（layout/colors/quickStyle），
 * 保留原 SmartArt 身份与样式（PowerPoint 端再编辑时按原 layoutDef 重排）。
 * 仅在 el.relayout 标记存在时生效；未命中返回 null（调用方回退骨架生成）。
 */
function findRawDiagramPart(el: SerializerElement, kind: 'layout' | 'colors' | 'quickStyle'): string | null {
    if (!el.relayout || !el.__raw) return null;
    const parts = (el.__raw as { parts?: Array<{ path?: string; content?: unknown }> }).parts;
    if (!Array.isArray(parts)) return null;
    const re = new RegExp(`(?:^|/)diagrams/${kind}\\d*\\.xml$`, 'i');
    for (const p of parts) {
        const path = String(p.path || '');
        if (typeof p.content === 'string' && p.content && re.test(path)) return p.content;
    }
    return null;
}

async function buildDiagramElement(ctx: SerializerContext, el: SerializerElement) {
    ctx.diagramIndex++;
    const n = ctx.diagramIndex;
    const dgmType = el.diagramType || 'list';
    // 解析端数据（texts + shapes）：用缓存形状重建绘图、用 texts 重建数据部件；
    // 创作端数据（nodes）：走 layoutDiagram 布局
    const cachedShapes: DiagramShapeCache[] = Array.isArray(el.shapes) ? el.shapes : [];
    const nodes: DiagramNode[] = el.nodes && el.nodes.length
        ? el.nodes
        : (Array.isArray(el.texts) ? el.texts.map((t: string) => ({ text: String(t) })) : []);
    const dataXml = buildDiagramDataModel(nodes);
    // 重布局（relayout 标记）：data/drawing 按重布局结果重建；
    // layout/colors/quickStyle 复用 __raw 原件，保留原 layoutDef/colorsDef/styleDef
    const layoutXml = findRawDiagramPart(el, 'layout') || buildDiagramLayout(dgmType, n);
    const colorsXml = findRawDiagramPart(el, 'colors') || buildDiagramColors(dgmType, n);
    const quickStyleXml = findRawDiagramPart(el, 'quickStyle') || buildDiagramQuickStyle(dgmType, n);
    // 缓存绘图部件（Microsoft 标准 dsp:drawing）：按布局算好的形状/填充/文字，解析端与 PowerPoint 对齐
    const drawW = pxToEmu(el.width || 400);
    const drawH = pxToEmu(el.height || 300);
    const drawingXml = cachedShapes.length
        ? buildDiagramDrawingFromShapes(cachedShapes, drawW, drawH)
        : buildDiagramDrawing(dgmType, n, nodes, drawW, drawH);
    // 标准 SmartArt：slide 通过 dgm:relIds 引用 data/layout/colors/quickStyle；另挂 diagramDrawing 关系
    const dataRelId = addRelationship(ctx, REL_TYPES.diagramData, `../diagrams/data${n}.xml`);
    const colorsRelId = addRelationship(ctx, REL_TYPES.diagramColors, `../diagrams/colors${n}.xml`);
    const layoutRelId = addRelationship(ctx, REL_TYPES.diagramLayout, `../diagrams/layout${n}.xml`);
    const quickStyleRelId = addRelationship(ctx, REL_TYPES.diagramQuickStyle, `../diagrams/quickStyle${n}.xml`);
    const drawingRelId = addRelationship(ctx, REL_TYPES.diagramDrawing, `../diagrams/drawing${n}.xml`);
    ctx.diagrams.push({ index: n, dataXml, layoutXml, colorsXml, quickStyleXml, drawingXml });

    const id = assignId(ctx, el);
    return xmlNode('p:graphicFrame',
        null,
        xmlNode('p:nvGraphicFramePr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Diagram ${id}`)),
            xmlNode('p:cNvGraphicFramePr'),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:xfrm',
            null,
            xmlNode('a:off', { x: pxToEmu(el.x || 0), y: pxToEmu(el.y || 0) }),
            xmlNode('a:ext', { cx: pxToEmu(el.width || 400), cy: pxToEmu(el.height || 300) })
        ),
        xmlNode('a:graphic',
            null,
            xmlNode('a:graphicData', { uri: DGML_NS },
                xmlNode('dgm:relIds', {
                    'xmlns:dgm': DGML_NS,
                    'xmlns:r': NS.r,
                    'r:cs': colorsRelId,
                    'r:dm': dataRelId,
                    'r:lo': layoutRelId,
                    'r:qs': quickStyleRelId
                }))
        )
    );
}

/**
 * 形状连接点 site 名 → OOXML 连接点序号（a:stCxn@idx / a:endCxn@idx）
 * 矩形等预设几何的连接点顺序：0=上 1=左 2=下 3=右
 */
const SITE_IDX: Record<string, number> = { top: 0, left: 1, bottom: 2, right: 3 };

/** 连接线端点与形状的胶着关系（编辑模型里的 begin/end） */
function connectorCxnNode(tag: 'a:stCxn' | 'a:endCxn', glue: any): BuilderNode | null {
    if (!glue || !glue.shapeId) return null;
    // 目标形状的数字 id 在整页构建完成后才能确定，先写占位符，构建完再回填
    return xmlNode(tag, { id: `@@el:${glue.shapeId}`, idx: String(SITE_IDX[glue.site] ?? 0) });
}

/**
 * 构建连接线元素（p:cxnSp）
 *
 * 与 p:sp 的区别：外层是 p:nvCxnSpPr / p:cNvCxnSpPr，且 a:xfrm 语义为起止两点
 * （若提供 start/end 则由 buildXfrm 推导包围盒 + flipH/flipV 表达方向）。
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 连接线元素 JSON
 * @returns {Object} p:cxnSp 节点
 */
function buildConnectorElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const line = (el.line && el.line !== 'none') ? el.line as { color?: string; width?: number; dashType?: string; startArrow?: string; endArrow?: string } : null;

    const lnChildren: BuilderNode[] = [];
    if (line && line.color) lnChildren.push(xmlNode('a:solidFill', colorNode(line.color)));
    if (line && line.dashType) lnChildren.push(xmlNode('a:prstDash', { val: line.dashType }));
    if (line && line.startArrow) lnChildren.push(xmlNode('a:headEnd', { type: line.startArrow }));
    if (line && line.endArrow) lnChildren.push(xmlNode('a:tailEnd', { type: line.endArrow }));

    const lnNode = el.line === 'none'
        ? xmlNode('a:ln', null, xmlNode('a:noFill'))
        : xmlNode('a:ln', {
            w: line && line.width != null ? ptToEmu(line.width) : null,
            cap: 'flat'
        }, ...lnChildren);

    const effectNode = buildEffectLst(el);

    // 连接关系（a:stCxn/a:endCxn）：目标形状的数字 id 待整页构建完成后回填
    const cxnChildren: BuilderNode[] = [];
    const stCxn = connectorCxnNode('a:stCxn', el.glueBegin);
    const endCxn = connectorCxnNode('a:endCxn', el.glueEnd);
    if (stCxn) cxnChildren.push(stCxn);
    if (endCxn) cxnChildren.push(endCxn);

    return xmlNode('p:cxnSp',
        null,
        xmlNode('p:nvCxnSpPr',
            null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Connector ${id - 1}`)),
            xmlNode('p:cNvCxnSpPr', null, ...cxnChildren),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:spPr',
            null,
            buildXfrm(el),
            xmlNode('a:prstGeom', { prst: normalizeShapeType(el.shapeType || 'straightConnector1') },
                el.adjust && Object.keys(el.adjust).length
                    ? xmlNode('a:avLst', null, ...Object.entries(el.adjust).map(([name, val]) => xmlNode('a:gd', { name, fmla: `val ${val}` })))
                    : xmlNode('a:avLst')),
            lnNode,
            ...(effectNode ? [effectNode] : []),
            // scene3d / sp3d 必须排在 effectLst 之后
            ...build3DNodes(el.threeD),
            // 语义层未建模的 spPr 特效原始节点：原样追加在末尾，保证 round-trip 不丢信息
            ...rawShapeFxNodes(el)
        )
    );
}

/**
 * 构建 OLE 嵌入对象元素（p:graphicFrame + a:graphicData[uri=presentationml/ole] + p:oleObj）
 *
 * 结构要点：p:oleObj 必须内嵌一个 p:pic 作为**显示代理图**，否则 PowerPoint 打开时
 * 对象区域会显示为空白（对象本体只在双击激活时由 progId 对应的程序渲染）。
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - OLE 元素 JSON
 * @returns {Object} p:graphicFrame 节点
 */
async function buildOleElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const ext = (el.extension || 'bin').replace(/^\./, '');

    // 嵌入部件落到 ppt/embeddings/（与媒体 ppt/media 区分）
    let oleRelId: string | null = null;
    if (el.data) {
        ctx.parts.push({
            path: `ppt/embeddings/oleObject${ctx.parts.length + 1}.${ext}`,
            base64: el.data,
            contentType: 'application/vnd.openxmlformats-officedocument.oleObject',
            media: true
        });
        oleRelId = addRelationship(ctx, REL_TYPES.oleObject, `../embeddings/oleObject${ctx.parts.length}.${ext}`);
    } else if (el.oleTarget) {
        oleRelId = addRelationship(ctx, REL_TYPES.oleObject, el.oleTarget);
    }

    // 显示代理图（poster）
    let posterRelId: string | null = null;
    if (el.poster) {
        const { base64, ext: pExt } = await resolveImageData({ type: 'image', data: el.poster.data, src: el.poster.src, extension: el.poster.extension } as SerializerElement);
        ctx.mediaIndex++;
        const pName = `image${ctx.mediaIndex}.${pExt}`;
        ctx.media.push({ name: pName, base64 });
        posterRelId = addRelationship(ctx, REL_TYPES.image, `../media/${pName}`);
    }

    const cx = pxToEmu(el.width || 200);
    const cy = pxToEmu(el.height || 150);

    const picChildren: BuilderNode[] = [
        xmlNode('p:nvPicPr', null,
            xmlNode('p:cNvPr', { id: ctx.nextElementId++, name: `${el.name || 'Object'} Display` }),
            xmlNode('p:cNvPicPr', null, xmlNode('a:picLocks', { noGrp: 1, noChangeAspect: 1 })),
            xmlNode('p:nvPr')
        )
    ];
    if (posterRelId) {
        picChildren.push(xmlNode('p:blipFill', null,
            xmlNode('a:blip', { 'r:embed': posterRelId }),
            xmlNode('a:stretch', null, xmlNode('a:fillRect'))
        ));
    }
    picChildren.push(xmlNode('p:spPr', null,
        xmlNode('a:xfrm', null,
            xmlNode('a:off', { x: 0, y: 0 }),
            xmlNode('a:ext', { cx, cy })
        ),
        xmlNode('a:prstGeom', { prst: 'rect' }, xmlNode('a:avLst'))
    ));

    return xmlNode('p:graphicFrame',
        null,
        xmlNode('p:nvGraphicFramePr', null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Object ${id - 1}`)),
            xmlNode('p:cNvGraphicFramePr', null, xmlNode('a:graphicFrameLocks', { noGrp: 1 })),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:xfrm', null,
            xmlNode('a:off', { x: pxToEmu(el.x || 0), y: pxToEmu(el.y || 0) }),
            xmlNode('a:ext', { cx, cy })
        ),
        xmlNode('a:graphic', null,
            xmlNode('a:graphicData', { uri: 'http://schemas.openxmlformats.org/presentationml/2006/ole' },
                xmlNode('p:oleObj', {
                    progId: el.progId || 'Package',
                    'r:id': oleRelId,
                    showAsIcon: el.showAsIcon ? 1 : 0
                },
                ...picChildren
                )
            )
        )
    );
}

/**
 * 构建公式元素（OMML）
 *
 * PresentationML 中 OMML 通过 mc:AlternateContent 挂载：
 * - mc:Choice Requires="a14" 内放 a14:m（OMML 本体，需 m: 命名空间）
 * - mc:Fallback 放纯文本，保证不支持 OMML 的查看器仍能显示
 *
 * @param {Object} ctx - 构建上下文
 * @param {Object} el - 公式元素 JSON
 * @returns {Object} p:sp 节点
 */
function buildMathElement(ctx: SerializerContext, el: SerializerElement) {
    const id = assignId(ctx, el);
    const text = el.text ?? '';

    const altContent = xmlNode('mc:AlternateContent',
        {
            'xmlns:mc': NS.mc,
            'xmlns:a14': NS.a14,
            'xmlns:m': NS.m
        },
        xmlNode('mc:Choice', { Requires: 'a14' },
            xmlNode('a14:m', null, el.omml ? rawXml(el.omml) : null)
        ),
        xmlNode('mc:Fallback', null,
            xmlNode('a:t', null, text)
        )
    );

    return xmlNode('p:sp',
        null,
        xmlNode('p:nvSpPr', null,
            xmlNode('p:cNvPr', cNvPrAttrs(el, id, el.name || `Math ${id - 1}`)),
            xmlNode('p:cNvSpPr', { txBox: 1 }),
            xmlNode('p:nvPr')
        ),
        xmlNode('p:spPr', null,
            buildXfrm(el),
            xmlNode('a:prstGeom', { prst: 'rect' }, xmlNode('a:avLst'))
        ),
        xmlNode('p:txBody', null,
            xmlNode('a:bodyPr', { wrap: 'square', rtlCol: 0 }),
            xmlNode('a:lstStyle'),
            xmlNode('a:p', null,
                el.omml ? altContent : xmlNode('a:r', null,
                    xmlNode('a:rPr', { lang: 'zh-CN', dirty: 0 }),
                    xmlNode('a:t', null, text)
                )
            )
        )
    );
}

export async function buildElement(ctx: SerializerContext, el: SerializerElement): Promise<BuilderNode | BuilderNode[] | null> {
    if (!el || typeof el !== 'object') return null;
    // 版式/母版装饰形状：解析端为还原视觉导入，实际归属 layout/master 的 spTree。
    // 跳过即可保持导出与源文件一致（母版/版式本身已由 doc.masters/themeXmls 无损回写）。
    if (el.inherited) return null;
    // 显式回退：已支持的语义类型也可用 __raw 原样回写（语义层可能丢失主题色/动画等细节）
    if (el.rawFallback && el.__raw) return buildRawElement(ctx, el);
    // 形状元素：type 为具体几何名（如 'rect'/'ellipse'）时统一转入 buildShapeElement；
    // 同时保留 type:'shape'（几何写在 shapeType 字段）的旧用法。
    if (el.type && PRESET_GEOMETRIES.has(el.type)) {
        return buildShapeElement(ctx, { ...el, shapeType: el.type });
    }
    switch (el.type) {
        case 'text':
            return buildTextElement(ctx, el);
        case 'shape':
            return buildShapeElement(ctx, el);
        case 'image':
            return buildImageElement(ctx, el);
        case 'video':
        case 'audio':
            return buildMediaElement(ctx, el, el.type as 'video' | 'audio');
        case 'chart':
            return buildChartElement(ctx, el);
        case 'gauge':
            return buildGaugeElement(ctx, el);
        case 'table':
            return buildTableElement(ctx, el);
        case 'group':
            return buildGroupElement(ctx, el);
        case 'connector':
            return buildConnectorElement(ctx, el);
        case 'ole':
            return buildOleElement(ctx, el);
        case 'math':
            return buildMathElement(ctx, el);
        case 'diagram':
            // 有 __raw 载荷（解析端回读）时回落无损回退；relayout 标记（重布局引擎产出）
            // 时改走语义生成以反映节点/布局变更；否则按语义层生成原生 diagrams 部件
            return el.__raw && !el.relayout ? buildRawElement(ctx, el) : buildDiagramElement(ctx, el);
        default:
            // 语义层未覆盖 → 回退 __raw
            return buildRawElement(ctx, el);
    }
}

/**
 * 构建背景节点（p:bg）
 * @param {Object} bg - 背景描述（字符串 / {type:'solid'} / {type:'gradient'} / {type:'image'}）
 * @param {Object} ctx - 构建上下文（图片型背景需登记媒体与关系）
 * @returns {Promise<Object|null>} p:bg 节点，无背景返回 null
 */
export async function buildBackground(bg: string | PptxBackground | null | undefined, ctx: SerializerContext): Promise<BuilderNode | null> {
    if (!bg || bg === 'none') return null;

    let bgPrChildren: (BuilderNode | string)[];
    if (typeof bg === 'string') {
        bgPrChildren = [
            xmlNode('a:solidFill', colorNode(bg)),
            xmlNode('a:effectLst')
        ];
    } else if (bg.type === 'solid') {
        bgPrChildren = [
            xmlNode('a:solidFill', colorNode(bg.color)),
            xmlNode('a:effectLst')
        ];
    } else if (bg.type === 'gradient') {
        const stops = (bg.stops || []).map(s =>
            xmlNode('a:gs', { pos: Math.round((s.position || 0) * 100000) },
                xmlNode('a:srgbClr', { val: colorToHex(s.color) }))
        );
        // a:lin@ang 单位为 1/60000 度；angle 优先于 direction（见 linearGradientAngle）
        const ang = linearGradientAngle(bg);
        bgPrChildren = [
            xmlNode('a:gradFill', null,
                xmlNode('a:gsLst', null, ...stops),
                xmlNode('a:lin', { ang, scaled: 1 })
            )
        ];
    } else {
        // 图片型背景：内联媒体并登记关系
        const imgEl: SerializerElement = { type: 'image', data: bg.data, src: bg.src, extension: bg.extension };
        const { base64, ext } = await resolveImageData(imgEl);
        ctx.mediaIndex++;
        const mediaName = `image${ctx.mediaIndex}.${ext}`;
        ctx.media.push({ name: mediaName, base64 });
        const embedRelId = addRelationship(ctx, REL_TYPES.image, `../media/${mediaName}`);
        bgPrChildren = [
            xmlNode('a:blipFill', null,
                xmlNode('a:blip', { 'r:embed': embedRelId }),
                ...buildBlipFillRects(bg.srcRect, bg.tile)
            )
        ];
    }

    return xmlNode('p:bg', null, xmlNode('p:bgPr', null, ...bgPrChildren));
}

/** 过渡类型 → OOXML p:* 子元素 */
const TRANSITION_TAG: Record<string, string> = {
    fade: 'p:fade', wipe: 'p:wipe', push: 'p:push', cover: 'p:cover',
    blinds: 'p:blinds', checker: 'p:checker', circle: 'p:circle', comb: 'p:comb',
    dissolve: 'p:dissolve', random: 'p:random', split: 'p:split', strips: 'p:strips'
};

/**
 * 构建过渡节点（p:transition）
 * @param {Object} t - 过渡描述 { type, duration(ms) }
 * @returns {Object|null} p:transition 节点
 */
/**
 * 常见进入动画的 presetId（p:cTn@presetId）。
 * PowerPoint 按 preset 名 + presetId 定位具体效果，编号错误会导致动画退化为默认淡入。
 * 未在表中的 preset 回退 1（PowerPoint 会按 preset 名自行修正）。
 */
const ANIMATION_PRESET_IDS: Record<string, number> = {
    appear: 1, flyIn: 2, fly: 2, blinds: 3, blind: 3, box: 4, checkerboard: 5, checker: 5,
    circle: 6, crawl: 7, diamond: 8, dissolve: 9, fade: 10, peek: 11, plus: 12,
    randomBars: 13, random: 13, split: 14, spokes: 15, strips: 16, swivel: 17,
    wedge: 18, wheel: 19, wipe: 20, zoom: 21, bounce: 22, grow: 23, spin: 24,
    ascend: 25,
    // Emphasis (presetClass="emph") preset ids live in a separate, higher range than the
    // entrance/exit effects above. These are the OOXML preset ids PowerPoint expects for the
    // emphasis effects. (grow/shrink reuses id 23 from above.)
    pulse: 54, shake: 55, flash: 53, boldFlash: 53
};

/**
 * Editor/UI animation type names → OOXML `animEffect` preset token. The editor model uses
 * friendly names (`bounceIn`, `fadeIn`, `wipeIn`, `riseUp`, `flyOut`, …) that don't match the
 * tokens PowerPoint expects (`bounce`, `fade`, `wipe`, `ascend`, `fly`, …). Without this mapping,
 * `buildTimingNode` writes the raw name as `preset` and looks up an unknown id (falling back to 1 =
 * "Appear"), so the exported animation silently degrades to "just show" in PowerPoint — e.g. a
 * "bounce" becomes no animation at all.
 */
const ANIM_PRESET_TOKEN: Record<string, string> = {
    flyIn: 'fly', fadeIn: 'fade', wipeIn: 'wipe', zoomIn: 'zoom', riseUp: 'ascend', bounceIn: 'bounce',
    flyOut: 'fly', fadeOut: 'fade', wipeOut: 'wipe', zoomOut: 'zoom'
};

export function buildTransition(t: PptxTransition | undefined, ctx?: SerializerContext): BuilderNode | null {
    if (!t) return null;
    const tag = TRANSITION_TAG[t.type] || 'p:fade';
    const spd = t.duration <= 750 ? '1' : t.duration >= 1500 ? '3' : '2';

    const attrs: Record<string, unknown> = { spd };
    // 自动切换停留时长（毫秒）；与 p:timing 的 afterTime 等价，但 PowerPoint 原生优先读 @advTm
    if (t.advanceAfterTime != null) attrs.advTm = Math.round(t.advanceAfterTime);
    // 禁止点击切换（默认允许，故仅在显式 false 时输出）。
    // OOXML CT_SlideTransition 的规范属性名是 advClick（不是 advanceOnClick），PowerPoint 只认 advClick。
    if (t.advanceOnClick === false) attrs.advClick = 0;

    const children: BuilderNode[] = [];
    children.push(xmlNode(tag, { dir: t.direction || null }));

    // 切换音效（p:sndAc/p:snd），需内嵌音频媒体并登记 hyperlink 之外的 media 关系
    if (t.sound && ctx) {
        const sndAttrs: Record<string, unknown> = {};
        if (t.sound.name) sndAttrs.name = t.sound.name;
        if (t.sound.data) {
            const ext = (t.sound.extension || 'wav').replace(/^\./, '');
            ctx.mediaIndex++;
            const mediaName = `sound${ctx.mediaIndex}.${ext}`;
            ctx.media.push({ name: mediaName, base64: t.sound.data });
            sndAttrs['r:embed'] = addRelationship(ctx, REL_TYPES.audio, `../media/${mediaName}`);
        }
        children.push(xmlNode('p:sndAc', null, xmlNode('p:snd', sndAttrs)));
    }

    return xmlNode('p:transition', attrs, ...children);
}

/**
 * 构建备注幻灯片节点（p:notesSlide）
 * @param {string} notes - 备注文本
 * @returns {Object} p:notesSlide 根节点
 */
export function buildNotesSlide(notes: string): BuilderNode {
    return xmlNode('p:notesSlide',
        { 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
          'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'xmlns:p': 'http://schemas.openxmlformats.org/presentationml/2006/main' },
        xmlNode('p:cSld', null,
            xmlNode('p:spTree', null,
                xmlNode('p:nvGrpSpPr', null,
                    xmlNode('p:cNvPr', { id: 1, name: '' }),
                    xmlNode('p:cNvGrpSpPr'),
                    xmlNode('p:nvPr')
                ),
                xmlNode('p:grpSpPr', null,
                    xmlNode('a:xfrm', null,
                        xmlNode('a:off', { x: 0, y: 0 }),
                        xmlNode('a:ext', { cx: 0, cy: 0 }),
                        xmlNode('a:chOff', { x: 0, y: 0 }),
                        xmlNode('a:chExt', { cx: 0, cy: 0 })
                    )
                ),
                xmlNode('p:sp', null,
                    xmlNode('p:nvSpPr', null,
                        xmlNode('p:cNvPr', { id: 2, name: 'Notes Placeholder 1' }),
                        xmlNode('p:cNvSpPr'),
                        // p:ph 必须是 p:nvPr 的子元素（CT_ApplicationNonVisualDrawingProps），
                        // 放进 p:cNvSpPr 会让 PowerPoint 不把它识别为备注正文占位符
                        xmlNode('p:nvPr', null, xmlNode('p:ph', { type: 'body', idx: 1 }))
                    ),
                    xmlNode('p:spPr'),
                    xmlNode('p:txBody', null,
                        xmlNode('a:bodyPr', { rtlCol: 0 }),
                        xmlNode('a:lstStyle'),
                        xmlNode('a:p', null,
                            xmlNode('a:r', null,
                                xmlNode('a:rPr', { lang: 'zh-CN' }),
                                xmlNode('a:t', null, notes)
                            )
                        )
                    )
                )
            )
        ),
        xmlNode('p:clrMapOvr', null, xmlNode('a:masterClrMapping'))
    );
}

/**
 * 构建完整幻灯片 XML 根节点（p:sld）
 * @param {Object} ctx - 构建上下文
 * @param {Object} slide - 幻灯片 JSON { background, notes, transition, elements }
 * @returns {Promise<Object>} p:sld 根节点
 */
/** 归一化动画触发方式（编辑器用字符串，标准 JSON 用对象） */
function animTriggerType(t: any): 'onClick' | 'withPrev' | 'afterPrev' {
    const v = typeof t === 'string' ? t : t && t.type;
    return v === 'onClick' || v === 'withPrev' ? v : 'afterPrev';
}

/** 编辑器类型名 → p:animEffect@filter（PowerPoint 实际播放的行为节点） */
const ANIM_EFFECT_FILTER: Record<string, string> = {
    dissolve: 'dissolve', circle: 'circle', wheel: 'wheel(1)',
    zoom: 'zoom', zoomIn: 'zoom', zoomOut: 'zoom'
};

/**
 * 把动画 target 解析成 OOXML p:spTgt@spid。
 *
 * 编辑器模型用元素 id（'e_xxx'），ctx.idMap 记录了「元素 id → 本次分配的数字 id」；
 * 从 PPTX 解析回来的标准 JSON 则直接携带 spid 字符串。绝不能按「可见元素下标 + 2」
 * 推算：版式装饰形状会被跳过、group 子元素还会额外占号，下标与真实 spid 并不对应。
 * 解析不了时返回 null，调用方跳过该动画——退回第一个元素会让动画挂到别的形状上。
 */
function resolveAnimSpid(a: any, ctx: SerializerContext, slide: SerializerSlide): string | null {
    const t = a && a.target;
    if (t == null) return null;
    const mapped = ctx.idMap[String(t)];
    if (mapped != null) return String(mapped);
    if (typeof t === 'string' && /^\d+$/.test(t.trim())) return t.trim();
    if (typeof t === 'number' && Number.isFinite(t)) {
        const el: any = (slide.elements || [])[t];
        if (el && el.id != null && ctx.idMap[String(el.id)] != null) return String(ctx.idMap[String(el.id)]);
        return String(t + 2);
    }
    if (typeof t === 'string') {
        const idx = (slide.elements || []).findIndex((e: any) => e && e.id != null && String(e.id) === t);
        if (idx >= 0) return String(idx + 2);
    }
    return null;
}

/** 构建单个动画效果节点（mainSeq effect，含真正播放的 p:set / p:animEffect） */
function buildAnimEffectNode(a: any, spid: string, trig: string, nextId: () => number): BuilderNode {
    const preset = a.type || 'fade';
    const presetClass = a.presetClass || 'entr';
    const presetToken = ANIM_PRESET_TOKEN[preset] ?? preset;
    // PowerPoint 主要按 presetID 定位效果。改过类型的动画会带着旧 presetID（例如 type 已是
    // zoomIn 但 presetID 仍是 flyIn 的 2），若沿用旧值，preset 与 presetID 不一致，PowerPoint
    // 会忽略这条动画或仍播旧效果。因此已知 preset 一律按当前类型反查，模型里的 presetId
    // 只作为自定义/未知效果的回退。
    const presetId = ANIMATION_PRESET_IDS[presetToken] ?? (a.presetId != null ? a.presetId : 1);
    // 标准 JSON 的 duration/delay 单位是秒，OOXML 的 dur/delay 单位是毫秒
    const durMs = a.duration != null ? Math.max(1, Math.round(a.duration * 1000)) : 1000;
    const delayMs = a.delay != null ? Math.max(0, Math.round(a.delay * 1000)) : 0;
    const DIR_SUBTYPE: Record<string, string> = { l: 'left', r: 'right', t: 'top', b: 'bottom' };
    // 同理，方向改过之后旧的 presetSubtype 必须让位给当前 direction
    const subtype = (a.direction && DIR_SUBTYPE[a.direction]) ?? a.presetSubtype;
    const nodeType = trig === 'onClick' ? 'clickEffect' : trig === 'withPrev' ? 'withEffect' : 'afterEffect';
    const attrs: Record<string, unknown> = {
        id: nextId(), dur: durMs,
        presetID: presetId,
        presetId,            // 兼容旧解析端
        presetClass,
        presetSubtype: subtype ?? 0,
        preset: presetToken, // 兼容旧解析端
        nodeType, grpId: 0, fill: 'hold'
    };
    if (a.delay != null) attrs.delay = delayMs;
    if (a.repeat != null) attrs.repeatCount = a.repeat === 'indefinite' ? 'indefinite' : Math.round(a.repeat * 1000);

    const isExit = presetClass === 'exit';
    const filter = ANIM_EFFECT_FILTER[presetToken] ?? 'fade';
    const behaviors: BuilderNode[] = [
        xmlNode('p:set', null,
            xmlNode('p:cBhvr', null,
                xmlNode('p:cTn', { id: nextId(), dur: 1, fill: 'hold' },
                    xmlNode('p:stCondLst', null, xmlNode('p:cond', { delay: 0 }))),
                xmlNode('p:tgtEl', null, xmlNode('p:spTgt', { spid })),
                xmlNode('p:attrNameLst', null, xmlNode('p:attrName', null, 'style.visibility'))),
            xmlNode('p:to', null, xmlNode('p:strVal', { val: isExit ? 'hidden' : 'visible' }))),
        xmlNode('p:animEffect', { transition: isExit ? 'out' : 'in', filter },
            xmlNode('p:cBhvr', null,
                xmlNode('p:cTn', { id: nextId(), dur: durMs }),
                xmlNode('p:tgtEl', null, xmlNode('p:spTgt', { spid }))))
    ];
    return xmlNode('p:par', null,
        xmlNode('p:cTn', attrs,
            xmlNode('p:stCondLst', null, xmlNode('p:cond', { delay: delayMs })),
            xmlNode('p:childTnLst', null, ...behaviors)));
}

/** 构建幻灯片计时（自动播放 + 元素动画），生成 PowerPoint 可识别的 p:timing */
function buildTimingNode(ctx: SerializerContext, slide: SerializerSlide): BuilderNode | null {
    if (!slide) return null;
    const adv = slide.advanceTime ?? slide.transition?.advanceAfterTime;
    const anims = (slide.animations || [])
        .map(a => ({ a, spid: resolveAnimSpid(a, ctx, slide) }))
        .filter((x): x is { a: any; spid: string } => x.spid != null);
    if (adv == null && anims.length === 0) return null;

    let nid = 3;
    const nextId = () => nid++;
    const rootChildren: BuilderNode[] = [];

    // 自动换片与动画主序列平级，避免占用一次点击
    if (adv != null) {
        rootChildren.push(xmlNode('p:par', null,
            xmlNode('p:cTn', { id: nextId(), fill: 'hold' },
                xmlNode('p:stCondLst', null, xmlNode('p:cond', { type: 'afterTime', val: Math.round(adv) })),
                xmlNode('p:childTnLst', null,
                    xmlNode('p:cTn', { id: nextId(), fill: 'hold' },
                        xmlNode('p:stCondLst', null, xmlNode('p:cond', { delay: 0 })),
                        xmlNode('p:childTnLst', null,
                            xmlNode('p:cTn', { id: nextId(), dur: 1, fill: 'hold' })))))));
    }

    // 按「点击步」分组：onClick 起新组，withPrev/afterPrev 并入当前组（PowerPoint mainSeq 语义）
    const groups: BuilderNode[][] = [];
    let current: BuilderNode[] | null = null;
    for (const { a, spid } of anims) {
        const trig = animTriggerType(a.trigger);
        if (trig === 'onClick' || !current) { current = []; groups.push(current); }
        current.push(buildAnimEffectNode(a, spid, trig, nextId));
    }
    if (groups.length) {
        const seqPars = groups.map(effects =>
            xmlNode('p:par', null,
                xmlNode('p:cTn', { id: nextId(), fill: 'hold' },
                    xmlNode('p:stCondLst', null, xmlNode('p:cond', { delay: 'indefinite' })),
                    xmlNode('p:childTnLst', null,
                        xmlNode('p:par', null,
                            xmlNode('p:cTn', { id: nextId(), fill: 'hold' },
                                xmlNode('p:stCondLst', null, xmlNode('p:cond', { delay: 0 })),
                                xmlNode('p:childTnLst', null, ...effects)))))));
        rootChildren.push(xmlNode('p:seq', { concurrent: 1, nextAc: 'seek' },
            xmlNode('p:cTn', { id: 2, dur: 'indefinite', nodeType: 'mainSeq' },
                xmlNode('p:childTnLst', null, ...seqPars)),
            xmlNode('p:prevCondLst', null,
                xmlNode('p:cond', { evt: 'onPrev', delay: 0 },
                    xmlNode('p:tgtEl', null, xmlNode('p:sldTgt')))),
            xmlNode('p:nextCondLst', null,
                xmlNode('p:cond', { evt: 'onNext', delay: 0 },
                    xmlNode('p:tgtEl', null, xmlNode('p:sldTgt'))))));
    }

    // 声明每个形状按整块构建，PowerPoint 才会把进入动画应用到形状整体
    const spidSeen = new Set<string>();
    const bldNodes: BuilderNode[] = [];
    for (const { spid } of anims) {
        if (spidSeen.has(spid)) continue;
        spidSeen.add(spid);
        bldNodes.push(xmlNode('p:bldP', { spid, grpId: 0 }));
    }

    return xmlNode('p:timing', null,
        xmlNode('p:tnLst', null,
            xmlNode('p:par', null,
                xmlNode('p:cTn', { id: 1, dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' },
                    xmlNode('p:childTnLst', null, ...rootChildren)))),
        bldNodes.length ? xmlNode('p:bldLst', null, ...bldNodes) : null);
}

/**
 * 回填连接线的胶着目标 id（a:stCxn / a:endCxn 的 id 属性）。
 *
 * 构建连接线时目标形状的数字 id 还不知道（可能尚未构建），故先写 `@@el:<元素id>` 占位符；
 * 整页构建完成后按 idMap 换成真实数字 id。目标形状已被删除时移除该节点
 * （指向不存在形状的连接关系会让 PowerPoint 报「需要修复」）。
 * @param ctx 构建上下文
 * @param nodes 页面元素节点树
 */
function resolveConnectorCxn(ctx: SerializerContext, nodes: BuilderNode[]) {
    const walk = (node: any): void => {
        if (!node || typeof node !== 'object') return;
        if (Array.isArray(node)) {
            for (let i = node.length - 1; i >= 0; i--) {
                const child = node[i];
                if (!child || typeof child !== 'object' || Array.isArray(child)) continue;
                if (child.tagName === 'a:stCxn' || child.tagName === 'a:endCxn') {
                    const raw = child.attrs && child.attrs.id;
                    if (typeof raw === 'string' && raw.startsWith('@@el:')) {
                        const target = ctx.idMap[raw.slice(5)];
                        if (target == null) { node.splice(i, 1); continue; }  // 目标已删除
                        child.attrs = { ...child.attrs, id: String(target) };
                    }
                } else {
                    walk(child);
                }
            }
            return;
        }
        if (Array.isArray(node.children)) walk(node.children);
    };
    for (const n of nodes) walk(n);
}

export async function buildSlideRoot(ctx: SerializerContext, slide: SerializerSlide) {
    const elementNodes = [];
    for (const el of (slide && slide.elements) || []) {
        const node = await buildElement(ctx, el);
        if (!node) continue;
        // gauge 等元素返回多个 p:sp 节点（形状组合），需展开追加到 spTree
        if (Array.isArray(node)) elementNodes.push(...(node as BuilderNode[]));
        else elementNodes.push(node);
    }
    // 连接线的 a:stCxn/a:endCxn 目标 id 占位符在此回填（此时全页 id 已分配完毕）
    resolveConnectorCxn(ctx, elementNodes);

    // 背景（纯色 / 渐变 / 图片）
    const bgNode = await buildBackground(slide && slide.background, ctx);

    // 过渡效果（传入 ctx 以支持切换音效的媒体关系登记）
    const transitionNode = buildTransition(slide && slide.transition, ctx);
    const timingNode = buildTimingNode(ctx, slide);

    return xmlNode('p:sld',
        { 'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
          'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'xmlns:p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
          show: (slide && slide.hidden) ? 0 : null },
        xmlNode('p:cSld',
            null,
            bgNode,
            xmlNode('p:spTree',
                null,
                xmlNode('p:nvGrpSpPr',
                    null,
                    xmlNode('p:cNvPr', { id: 1, name: '' }),
                    xmlNode('p:cNvGrpSpPr'),
                    xmlNode('p:nvPr')
                ),
                xmlNode('p:grpSpPr',
                    null,
                    xmlNode('a:xfrm',
                        null,
                        xmlNode('a:off', { x: 0, y: 0 }),
                        xmlNode('a:ext', { cx: 0, cy: 0 }),
                        xmlNode('a:chOff', { x: 0, y: 0 }),
                        xmlNode('a:chExt', { cx: 0, cy: 0 })
                    )
                ),
                ...elementNodes
            )
        ),
        // CT_Slide 是有序 sequence：cSld → clrMapOvr → transition → timing → extLst。
        // clrMapOvr 必须紧跟 cSld，放到 transition/timing 之后会让严格渲染器丢掉切换/动画。
        xmlNode('p:clrMapOvr', null, xmlNode('a:masterClrMapping')),
        transitionNode,
        timingNode
    );
}
