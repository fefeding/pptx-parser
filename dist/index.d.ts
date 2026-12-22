import JSZip from 'jszip';

type PptxDocumentVersion = '1.0';
interface PptxMetadata$1 {
    title?: string;
    subject?: string;
    author?: string;
    keywords?: string;
    description?: string;
    lastModifiedBy?: string;
    created?: string;
    modified?: string;
    category?: string;
    status?: string;
    contentType?: string;
    language?: string;
    version?: string;
    [key: string]: string | undefined;
}
type TextAlign = 'left' | 'center' | 'right' | 'justify';
type VAlign = 'top' | 'middle' | 'bottom';
interface PptxTextRun {
    text: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    fontFaceEa?: string;
    href?: string;
    hrefTooltip?: string;
    field?: string;
    break?: boolean;
    outline?: {
        color?: string;
        width?: number;
    } | 'none';
    shadow?: {
        color?: string;
        blur?: number;
        x?: number;
        y?: number;
        alpha?: number;
    };
    baseline?: number;
    spacing?: number;
    strike?: boolean;
    highlight?: string;
    emphasisMark?: string;
    smallCaps?: boolean;
}
interface PptxBullet {
    type: 'number' | 'bullet' | 'picture';
    char?: string;
    font?: string;
    sizePct?: number;
    color?: string;
    fmt?: string;
    start?: number;
    data?: string;
    rid?: string;
}
interface PptxParagraph {
    text?: string;
    runs?: PptxTextRun[];
    align?: TextAlign;
    bullet?: boolean | 'number' | PptxBullet;
    lineSpacing?: number | {
        type: 'pt' | 'percent';
        value: number;
    };
    spaceBefore?: number;
    spaceAfter?: number;
    indentLeft?: number;
    indentRight?: number;
    indent?: number;
    level?: number;
    rtl?: boolean;
}
interface PptxGradientStop {
    color: string;
    position: number;
    transparency?: number;
}
interface PptxFillSolid {
    type?: 'solid';
    color?: string;
    transparency?: number;
}
interface PptxFillGradient {
    type: 'gradient';
    direction?: 'horizontal' | 'vertical' | 'diagonal';
    angle?: number;
    stops: PptxGradientStop[];
    gradientType?: 'linear' | 'radial';
    gradientPath?: string;
}
type PptxFill = string | PptxFillSolid | PptxFillGradient | PptxFillPattern | PptxFillImage | PptxFillGroup | 'none' | null;
interface PptxImageSrcRect {
    l?: number;
    t?: number;
    r?: number;
    b?: number;
}
interface PptxImageTile {
    sx?: number;
    sy?: number;
    tx?: number;
    ty?: number;
}
interface PptxFillPattern {
    type: 'pattern';
    prst: string;
    fg?: string;
    bg?: string;
}
interface PptxFillGroup {
    type: 'group';
}
interface PptxFillImage {
    type: 'image';
    data?: string;
    src?: string;
    extension?: string;
    srcRect?: PptxImageSrcRect;
    tile?: PptxImageTile;
    transparency?: number;
}
interface PptxLineStyle {
    color?: string;
    width?: number;
    transparency?: number;
    dashType?: string;
}
type PptxLine = PptxLineStyle | 'none' | null;
interface PptxShadow {
    type?: 'outer' | 'inner';
    color?: string;
    blur?: number;
    distance?: number;
    angle?: number;
    transparency?: number;
}
interface PptxGlow {
    color?: string;
    blur?: number;
}
interface PptxShapeEffects {
    shadow?: PptxShadow | boolean;
    glow?: PptxGlow | boolean;
    reflection?: {
        blur?: number;
        distance?: number;
        angle?: number;
        alpha?: number;
        scale?: number;
    };
    softEdge?: {
        radius: number;
    };
    blur?: {
        radius: number;
    };
}
interface PptxShape3D {
    extrusionHeight?: number;
    contourWidth?: number;
    extrusionColor?: string;
    contourColor?: string;
    bevelTop?: {
        width?: number;
        height?: number;
        preset?: string;
    };
    bevelBottom?: {
        width?: number;
        height?: number;
        preset?: string;
    };
    material?: string;
}
interface PptxScene3D {
    camera?: string;
    fov?: number;
    zoom?: number;
    rotX?: number;
    rotY?: number;
    rotZ?: number;
    lightRig?: string;
    lightDir?: string;
}
interface Pptx3D {
    shape?: PptxShape3D;
    scene?: PptxScene3D;
}
interface PptxCustomGeometry {
    paths: PptxGeometryPath[];
}
interface PptxGeometryPath {
    w?: number;
    h?: number;
    closed?: boolean;
    commands: PptxGeometryCommand[];
}
type PptxGeometryCommand = {
    type: 'moveTo';
    x: number;
    y: number;
} | {
    type: 'lnTo';
    x: number;
    y: number;
} | {
    type: 'cubicBezTo';
    x1: number;
    y1: number;
    x2: number;
    y2: number;
    x: number;
    y: number;
} | {
    type: 'quadBezTo';
    x1: number;
    y1: number;
    x: number;
    y: number;
} | {
    type: 'arcTo';
    wR: number;
    hR: number;
    stAng: number;
    swAng: number;
} | {
    type: 'close';
};
type PptxAutofit = 'none' | 'normal' | 'shape';
type PptxBackground = string | {
    type: 'solid';
    color: string;
} | {
    type: 'gradient';
    direction?: 'horizontal' | 'vertical' | 'diagonal';
    angle?: number;
    stops: {
        color: string;
        position: number;
        transparency?: number;
    }[];
    gradientType?: 'linear' | 'radial';
    gradientPath?: string;
} | {
    type: 'image';
    data?: string;
    src?: string;
    extension?: string;
    srcRect?: PptxImageSrcRect;
    tile?: PptxImageTile;
};
interface PptxTransition {
    type: string;
    duration: number;
    advanceOnClick?: boolean;
    advanceAfterTime?: number;
    direction?: string;
    sound?: {
        name?: string;
        data?: string;
        extension?: string;
    };
}
type PptxAnimationClass = 'entr' | 'exit' | 'emph' | 'path' | 'mediacall';
type PptxAnimationTrigger = {
    type: 'afterPrev';
    delay?: number;
} | {
    type: 'withPrev';
    delay?: number;
} | {
    type: 'onClick';
    target?: number;
    delay?: number;
};
interface PptxAnimation {
    target: number | string;
    type: string;
    duration: number;
    presetClass?: PptxAnimationClass;
    presetId?: number;
    presetSubtype?: number;
    trigger?: PptxAnimationTrigger;
    delay?: number;
    repeat?: number | 'indefinite';
    direction?: string;
    path?: string;
}
interface PptxChartSeries {
    name?: string;
    values?: number[];
    x?: number[];
    y?: number[];
    open?: number[];
    high?: number[];
    low?: number[];
    close?: number[];
    color?: string;
    pointColors?: (string | PptxGradientFill | undefined)[];
    axis?: 'primary' | 'secondary';
    dataLabels?: boolean;
    trendlines?: PptxTrendline[];
}
interface PptxChartPlot {
    chartType: PptxChartType;
    series: PptxChartSeries[];
    categories?: string[];
    grouping?: ChartGrouping;
    barDir?: 'bar' | 'col';
    varyColors?: boolean;
    holeSize?: number;
    ofPieType?: 'pie' | 'bar';
    smooth?: boolean;
    marker?: boolean;
    bubble3D?: boolean;
    showNegBubbles?: boolean;
    bubbleScale?: number;
    wireframe?: boolean;
    view3D?: {
        rotX?: number;
        rotY?: number;
        depthPercent?: number;
        rAngAx?: boolean;
    };
    numberFormat?: string;
    dataLabels?: boolean | {
        showValue?: boolean;
        showPercent?: boolean;
        showSeries?: boolean;
        showCategory?: boolean;
    };
}
type PptxTrendlineType = 'linear' | 'exp' | 'log' | 'poly' | 'movingAvg' | 'power';
interface PptxTrendline {
    type?: PptxTrendlineType;
    name?: string;
    order?: number;
    period?: number;
    forward?: number;
    backward?: number;
    showEquation?: boolean;
    showRSquared?: boolean;
    intercept?: number;
}
type ChartGrouping = 'clustered' | 'stacked' | 'percentStacked' | 'standard';
type PptxChartType = 'barChart' | 'bar3DChart' | 'lineChart' | 'line3DChart' | 'areaChart' | 'area3DChart' | 'pieChart' | 'pie3DChart' | 'doughnutChart' | 'ofPieChart' | 'scatterChart' | 'bubbleChart' | 'radarChart' | 'stockChart' | 'surfaceChart' | 'surface3DChart' | string;
interface PptxRawPayload {
    tag: string;
    node: unknown;
    rels?: Record<string, {
        type: string;
        target: string;
        external?: boolean;
    }>;
    parts?: {
        path: string;
        content?: string;
        base64?: string;
        contentType: string;
        media?: boolean;
    }[];
}
interface PptxElementBase {
    __raw?: PptxRawPayload;
    rawFallback?: boolean;
    name?: string;
    id?: string;
    descr?: string;
    decorative?: boolean;
    inherited?: boolean;
}
interface PptxTextElement extends PptxElementBase {
    type: 'text';
    x: number;
    y: number;
    width: number;
    height: number;
    rotation?: number;
    flipH?: boolean;
    flipV?: boolean;
    shapeType?: string;
    txBox?: boolean;
    custGeom?: PptxCustomGeometry;
    fill?: PptxFill;
    line?: PptxLine;
    adjust?: Record<string, number>;
    align?: TextAlign;
    valign?: VAlign;
    bullet?: boolean | 'number' | PptxBullet;
    lineSpacing?: number | {
        type: 'pt' | 'percent';
        value: number;
    };
    spaceBefore?: number;
    spaceAfter?: number;
    indentLeft?: number;
    indentRight?: number;
    indent?: number;
    paragraphs?: PptxParagraph[];
    runs?: PptxTextRun[];
    text?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    fontFaceEa?: string;
    href?: string;
    inset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    textDirection?: string;
    numCol?: number;
    rtlCol?: boolean;
    spcCol?: number;
    autofit?: PptxAutofit;
    fontScale?: number;
    lnSpcReduction?: number;
    prstTxWarp?: string;
    noWrap?: boolean;
    effects?: PptxShapeEffects;
}
interface PptxShapeElement extends PptxElementBase {
    type: 'shape';
    shapeType: string;
    x: number;
    y: number;
    width: number;
    height: number;
    rotation?: number;
    flipH?: boolean;
    flipV?: boolean;
    fill?: PptxFill;
    line?: PptxLine;
    effects?: PptxShapeEffects;
    adjust?: Record<string, number>;
    custGeom?: PptxCustomGeometry;
    threeD?: Pptx3D;
    effectsRaw?: Array<{
        tag: string;
        node: any;
    }>;
}
interface PptxImageElement extends PptxElementBase {
    type: 'image';
    x: number;
    y: number;
    width: number;
    height: number;
    rotation?: number;
    data?: string;
    src?: string;
    extension?: string;
    href?: string;
    crop?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    imageAdjust?: {
        brightness?: number;
        contrast?: number;
        transparency?: number;
    };
    effectsRaw?: Array<{
        tag: string;
        node: any;
    }>;
    blipFx?: Array<{
        tag: string;
        node: any;
    }>;
}
interface PptxChartElement extends PptxElementBase {
    type: 'chart';
    chartType: PptxChartType;
    x: number;
    y: number;
    width: number;
    height: number;
    title?: string;
    legend?: boolean;
    legendPosition?: string;
    spaceFill?: string;
    varyColors?: boolean;
    barDir?: 'bar' | 'col';
    categories?: string[];
    series?: PptxChartSeries[];
    grouping?: ChartGrouping;
    holeSize?: number;
    smooth?: boolean;
    marker?: boolean;
    ofPieType?: 'pie' | 'bar';
    numberFormat?: string;
    bubble3D?: boolean;
    showNegBubbles?: boolean;
    bubbleScale?: number;
    wireframe?: boolean;
    view3D?: {
        rotX?: number;
        rotY?: number;
        depthPercent?: number;
        rAngAx?: boolean;
    };
    axisTitles?: {
        category?: string;
        value?: string;
        secondaryValue?: string;
    };
    secondaryValueAxis?: boolean;
    dataLabels?: boolean;
    gridlines?: {
        major?: boolean;
        minor?: boolean;
    };
    plots?: PptxChartPlot[];
}
interface PptxGaugeElement extends PptxElementBase {
    type: 'gauge';
    x: number;
    y: number;
    width: number;
    height: number;
    value: number;
    min?: number;
    max?: number;
    unit?: string;
    label?: string;
    backgroundColor?: string;
    thickness?: number;
    showValue?: boolean;
    textColor?: string;
    labelColor?: string;
    valueFontSize?: number;
    labelFontSize?: number;
}
interface PptxGradientFill {
    type: 'gradient';
    direction?: 'horizontal' | 'vertical' | 'diagonal';
    angle?: number;
    stops: {
        color: string;
        position: number;
        transparency?: number;
    }[];
    gradientType?: 'linear' | 'radial';
    gradientPath?: string;
}
interface PptxTableCell {
    text?: string;
    paragraphs?: PptxParagraph[];
    colSpan?: number;
    rowSpan?: number;
    hMerge?: boolean;
    vMerge?: boolean;
    fill?: string;
    border?: {
        color?: string;
        width?: number;
    };
    borders?: {
        left?: {
            color?: string;
            width?: number;
        } | 'none';
        right?: {
            color?: string;
            width?: number;
        } | 'none';
        top?: {
            color?: string;
            width?: number;
        } | 'none';
        bottom?: {
            color?: string;
            width?: number;
        } | 'none';
    };
    align?: TextAlign;
    rtl?: boolean;
    valign?: VAlign;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    inset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
}
interface PptxTableRow {
    height?: number;
    cells: PptxTableCell[];
}
interface PptxTableElement extends PptxElementBase {
    type: 'table';
    x: number;
    y: number;
    width: number;
    height: number;
    colWidths?: number[];
    rowHeights?: number[];
    border?: {
        color?: string;
        width?: number;
    };
    borders?: {
        left?: {
            color?: string;
            width?: number;
        } | 'none';
        right?: {
            color?: string;
            width?: number;
        } | 'none';
        top?: {
            color?: string;
            width?: number;
        } | 'none';
        bottom?: {
            color?: string;
            width?: number;
        } | 'none';
        diagonal?: 'tlBr' | 'blTr' | 'both';
    };
    inset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    tableStyleId?: string;
    rows: PptxTableRow[];
}
type DiagramLayoutType = 'list' | 'process' | 'hierarchy' | 'cycle' | 'pyramid' | 'matrix' | 'venn';
interface PptxDiagramNode {
    text: string;
    children?: PptxDiagramNode[];
}
interface PptxDiagramShape {
    x: number;
    y: number;
    width: number;
    height: number;
    prst?: string;
    adjust?: Record<string, number>;
    connector?: boolean;
    fill?: string;
    lineColor?: string;
    lineWidth?: number;
    startArrow?: string;
    endArrow?: string;
    text?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    align?: string;
    anchor?: string;
    flipH?: boolean;
    flipV?: boolean;
}
interface PptxDiagramElement extends PptxElementBase {
    type: 'diagram';
    x: number;
    y: number;
    width: number;
    height: number;
    diagramType?: string;
    nodes?: PptxDiagramNode[];
    texts?: string[];
    shapes?: PptxDiagramShape[];
    relayout?: boolean;
    layoutType?: DiagramLayoutType;
    dataPath?: string;
}
interface PptxRawElement extends PptxElementBase {
    type: 'raw';
    x: number;
    y: number;
    width: number;
    height: number;
}
interface PptxGroupElement extends PptxElementBase {
    type: 'group';
    x: number;
    y: number;
    width: number;
    height: number;
    childrenCoordinates?: 'local' | 'page' | 'relative';
    children: PptxElement[];
    rotation?: number;
    flipH?: boolean;
    flipV?: boolean;
    fill?: PptxFill;
}
interface PptxVideoElement extends PptxElementBase {
    type: 'video';
    x: number;
    y: number;
    width: number;
    height: number;
    data?: string;
    src?: string;
    extension?: string;
    poster?: {
        data?: string;
        src?: string;
        extension?: string;
    };
    loop?: boolean;
    autoplay?: boolean;
    crossSlide?: boolean;
    muted?: boolean;
    volume?: number;
    trimStart?: number;
    trimEnd?: number;
    fadeIn?: number;
    fadeOut?: number;
}
interface PptxAudioElement extends PptxElementBase {
    type: 'audio';
    x: number;
    y: number;
    width: number;
    height: number;
    data?: string;
    src?: string;
    extension?: string;
    poster?: {
        data?: string;
        src?: string;
        extension?: string;
    };
    loop?: boolean;
    autoplay?: boolean;
    crossSlide?: boolean;
    muted?: boolean;
    volume?: number;
    trimStart?: number;
    trimEnd?: number;
    fadeIn?: number;
    fadeOut?: number;
}
interface PptxConnectorElement extends PptxElementBase {
    type: 'connector';
    x: number;
    y: number;
    width: number;
    height: number;
    shapeType?: string;
    start?: {
        x: number;
        y: number;
    };
    end?: {
        x: number;
        y: number;
    };
    rotation?: number;
    flipH?: boolean;
    flipV?: boolean;
    line?: PptxLine;
    adjust?: Record<string, number>;
    effects?: PptxShapeEffects;
    threeD?: Pptx3D;
}
interface PptxOleElement extends PptxElementBase {
    type: 'ole';
    x: number;
    y: number;
    width: number;
    height: number;
    progId?: string;
    target?: string;
    data?: string;
    extension?: string;
    showAsIcon?: boolean;
    poster?: {
        data?: string;
        src?: string;
        extension?: string;
    };
}
interface PptxMathElement extends PptxElementBase {
    type: 'math';
    x: number;
    y: number;
    width: number;
    height: number;
    omml?: string;
    text?: string;
}
type PptxElement = PptxTextElement | PptxShapeElement | PptxImageElement | PptxChartElement | PptxGaugeElement | PptxTableElement | PptxDiagramElement | PptxGroupElement | PptxVideoElement | PptxAudioElement | PptxConnectorElement | PptxOleElement | PptxMathElement | PptxRawElement;
interface PptxMediaResource {
    base64: string;
    mime: string;
}
type PptxPlaceholderType = 'title' | 'ctrTitle' | 'subTitle' | 'body' | 'obj' | 'ftr' | 'sldNum' | 'dt' | 'pic' | 'tbl' | 'chart' | 'media' | 'clipArt' | 'dgm';
interface PptxPlaceholder {
    type: PptxPlaceholderType;
    x: number;
    y: number;
    width: number;
    height: number;
    idx?: number;
    prompt?: string;
    name?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    fontFace?: string;
    align?: TextAlign;
    valign?: VAlign;
    bullet?: boolean | 'number' | PptxBullet;
}
interface PptxSlideLayout {
    name?: string;
    background?: PptxBackground;
    elements?: PptxElement[];
    placeholders?: PptxPlaceholder[];
    showMasterSp?: boolean;
}
interface PptxSlideMaster {
    name?: string;
    background?: PptxBackground;
    elements?: PptxElement[];
    placeholders?: PptxPlaceholder[];
    layouts?: PptxSlideLayout[];
    themeXml?: string;
}
interface PptxSlide {
    layout?: number;
    background?: PptxBackground;
    transition?: PptxTransition;
    notes?: string;
    comments?: PptxComment[];
    hidden?: boolean;
    advanceTime?: number;
    animations?: PptxAnimation[];
    elements: PptxElement[];
}
interface PptxComment {
    id?: string;
    author?: string;
    text: string;
    dt?: string;
    pos?: {
        x?: number;
        y?: number;
    };
    resolved?: boolean;
    replies?: {
        author?: string;
        text: string;
        dt?: string;
    }[];
}
interface PptxThemeColorScheme {
    name?: string;
    dk1?: string;
    lt1?: string;
    dk2?: string;
    lt2?: string;
    accent1?: string;
    accent2?: string;
    accent3?: string;
    accent4?: string;
    accent5?: string;
    accent6?: string;
    hlink?: string;
    folHlink?: string;
}
interface PptxThemeFonts {
    latin?: string;
    ea?: string;
    cs?: string;
}
interface PptxThemeFontScheme {
    name?: string;
    major?: PptxThemeFonts;
    minor?: PptxThemeFonts;
}
interface PptxTheme {
    name?: string;
    colors?: PptxThemeColorScheme;
    fonts?: PptxThemeFontScheme;
    [key: string]: unknown;
}
interface PptxSection {
    name?: string;
    slides: number[];
}
interface PptxFontResource {
    name: string;
    data: string;
    panose?: string;
    bold?: boolean;
    italic?: boolean;
    embedType?: 'full' | 'subset';
}
interface PptxDocument {
    version: PptxDocumentVersion;
    slideSize: SlideSize;
    metadata?: PptxMetadata$1;
    customProps?: Record<string, string>;
    slides: PptxSlide[];
    media?: Record<string, PptxMediaResource>;
    theme?: PptxTheme | string;
    themeXml?: string;
    tableStylesXml?: string;
    themeXmls?: string[];
    masters?: PptxSlideMaster[];
    sections?: PptxSection[];
    fonts?: PptxFontResource[];
}

interface DiagramNode {
    text: string;
    children?: DiagramNode[];
}
interface RunStyle {
    align?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    fontFaceEa?: string;
    href?: string;
    lang?: string;
    field?: string;
    outline?: 'none' | {
        color?: string;
        width?: number;
    };
    shadow?: {
        color?: string;
        blur?: number;
        x?: number;
        y?: number;
        alpha?: number;
    };
    baseline?: number;
    spacing?: number;
    strike?: boolean;
    highlight?: string;
    emphasisMark?: string;
    smallCaps?: boolean;
}
interface TextRunSpec extends RunStyle {
    text?: string;
    options?: RunStyle;
}
interface ParagraphSpec {
    text?: string;
    runs?: TextRunSpec[];
    align?: string;
    bullet?: boolean | string | {
        char?: string;
        type?: 'number' | 'bullet' | 'picture';
        fmt?: string;
        start?: number;
        font?: string;
        sizePct?: number;
        color?: string;
        data?: string;
        extension?: string;
    };
    lineSpacing?: number | {
        type: 'pt' | 'percent';
        value: number;
    };
    spaceBefore?: number;
    spaceAfter?: number;
    indentLeft?: number;
    indentRight?: number;
    indent?: number;
    rtl?: boolean;
    level?: number;
}
interface CellBorder {
    color?: string;
    width?: number;
}
interface TableBorders {
    left?: CellBorder | 'none';
    right?: CellBorder | 'none';
    top?: CellBorder | 'none';
    bottom?: CellBorder | 'none';
    diagonal?: 'tlBr' | 'blTr' | 'both';
}
interface ShapeFillSolid {
    type?: 'solid';
    color?: string;
    transparency?: number;
}
interface ShapeFillGradient {
    type: 'gradient';
    direction?: 'horizontal' | 'vertical' | 'diagonal';
    stops: {
        color: string;
        position: number;
    }[];
    gradientType?: 'linear' | 'radial';
    gradientPath?: string;
}
interface ShapeFillImage {
    type: 'image';
    data?: string;
    src?: string;
    extension?: string;
    srcRect?: PptxImageSrcRect;
    tile?: PptxImageTile;
}
interface ShapeFillPattern {
    type: 'pattern';
    prst: string;
    fg?: string;
    bg?: string;
}
interface ShapeFillGroup {
    type: 'group';
}
interface ShapeLineSpec {
    color?: string;
    width?: number;
    transparency?: number;
    dashType?: string;
    cap?: 'rnd' | 'flat' | 'sq';
}
interface ShapeShadowSpec {
    type?: 'outer' | 'inner';
    color?: string;
    blur?: number;
    distance?: number;
    angle?: number;
    transparency?: number;
}
interface ShapeGlowSpec {
    color?: string;
    blur?: number;
}
interface ShapeEffectsSpec {
    shadow?: ShapeShadowSpec | boolean;
    glow?: ShapeGlowSpec | boolean;
}
interface SerializerTableCell {
    text?: string;
    paragraphs?: ParagraphSpec[];
    colSpan?: number;
    rowSpan?: number;
    hMerge?: boolean;
    vMerge?: boolean;
    fill?: string;
    border?: CellBorder;
    borders?: TableBorders;
    align?: string;
    rtl?: boolean;
    valign?: string;
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    inset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
}
interface SerializerTableRow {
    height?: number;
    cells: SerializerTableCell[];
}
interface ChartSeriesSpec {
    name?: string;
    values?: number[];
    x?: number[];
    y?: number[];
    open?: number[];
    high?: number[];
    low?: number[];
    close?: number[];
    color?: string;
    pointColors?: (string | PptxGradientFill | undefined)[];
    axis?: 'primary' | 'secondary';
    dataLabels?: boolean;
    trendlines?: PptxTrendline[];
}
interface SerializerElement {
    type?: string;
    name?: string;
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    rotation?: number;
    text?: string;
    runs?: TextRunSpec[];
    paragraphs?: ParagraphSpec[];
    align?: string;
    valign?: string;
    bullet?: boolean | string | {
        char?: string;
        type?: 'number' | 'bullet' | 'picture';
        fmt?: string;
        start?: number;
        font?: string;
        sizePct?: number;
        color?: string;
        data?: string;
        extension?: string;
    };
    lineSpacing?: number | {
        type: 'pt' | 'percent';
        value: number;
    };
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
    fill?: string | ShapeFillSolid | ShapeFillGradient | ShapeFillImage | ShapeFillPattern | ShapeFillGroup | null;
    line?: ShapeLineSpec | 'none' | null;
    effects?: ShapeEffectsSpec | null;
    shapeType?: string;
    data?: string;
    src?: string;
    extension?: string;
    poster?: {
        data?: string;
        src?: string;
        extension?: string;
    };
    chartType?: string;
    categories?: string[];
    series?: ChartSeriesSpec[];
    plots?: PptxChartPlot[];
    spaceFill?: string;
    varyColors?: boolean;
    barDir?: string;
    title?: string;
    legend?: boolean;
    legendPosition?: string;
    dataLabels?: boolean | {
        showValue?: boolean;
        showPercent?: boolean;
        showSeries?: boolean;
        showCategory?: boolean;
    };
    grouping?: string;
    holeSize?: number;
    smooth?: boolean;
    marker?: boolean;
    ofPieType?: string;
    numberFormat?: string;
    bubble3D?: boolean;
    showNegBubbles?: boolean;
    bubbleScale?: number;
    wireframe?: boolean;
    childrenCoordinates?: 'local' | 'page' | 'relative';
    rows?: SerializerTableRow[];
    colWidths?: number[];
    rowHeights?: number[];
    border?: CellBorder;
    borders?: TableBorders;
    children?: SerializerElement[];
    flipH?: boolean;
    flipV?: boolean;
    txBox?: boolean;
    adjust?: Record<string, number>;
    fontFaceEa?: string;
    inset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    textDirection?: string;
    crop?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    imageAdjust?: {
        brightness?: number;
        contrast?: number;
        transparency?: number;
    };
    tableInset?: {
        l?: number;
        r?: number;
        t?: number;
        b?: number;
    };
    tableDiagonal?: 'tlBr' | 'blTr' | 'both';
    tableStyleId?: string;
    diagramType?: string;
    nodes?: DiagramNode[];
    texts?: string[];
    shapes?: PptxDiagramShape[];
    relayout?: boolean;
    __raw?: unknown;
    rawFallback?: boolean;
    inherited?: boolean;
    descr?: string;
    glueBegin?: {
        shapeId?: string;
        site?: string;
    };
    glueEnd?: {
        shapeId?: string;
        site?: string;
    };
    numCol?: number;
    rtlCol?: boolean;
    spcCol?: number;
    autofit?: PptxAutofit;
    fontScale?: number;
    lnSpcReduction?: number;
    prstTxWarp?: string;
    custGeom?: PptxCustomGeometry;
    threeD?: Pptx3D;
    start?: {
        x: number;
        y: number;
    };
    end?: {
        x: number;
        y: number;
    };
    progId?: string;
    oleTarget?: string;
    showAsIcon?: boolean;
    omml?: string;
    axisTitles?: {
        category?: string;
        value?: string;
        secondaryValue?: string;
    };
    secondaryValueAxis?: boolean;
    gridlines?: {
        major?: boolean;
        minor?: boolean;
    };
    value?: number;
    min?: number;
    max?: number;
    unit?: string;
    label?: string;
    backgroundColor?: string;
    thickness?: number;
    showValue?: boolean;
    textColor?: string;
    labelColor?: string;
    valueFontSize?: number;
    labelFontSize?: number;
}
interface SerializerSlide {
    layout?: number;
    background?: string | PptxBackground | null;
    notes?: string;
    transition?: PptxTransition;
    advanceTime?: number;
    advanceOnClick?: boolean;
    animations?: Array<{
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
        trigger?: string | {
            type?: 'afterPrev' | 'withPrev' | 'onClick';
            target?: number;
            delay?: number;
        };
    }>;
    hidden?: boolean;
    comments?: SerializerComment[];
    elements?: SerializerElement[];
}
interface SerializerComment {
    id?: string;
    resolved?: boolean;
    replies?: {
        author?: string;
        text: string;
        dt?: string;
    }[];
    author?: string;
    text: string;
    dt?: string;
    pos?: {
        x?: number;
        y?: number;
    };
}

type ZipOutputType = 'base64' | 'string' | 'text' | 'binarystring' | 'array' | 'uint8array' | 'arraybuffer' | 'blob' | 'nodebuffer';
declare function jsonToPptx(presentation: unknown, options?: {
    outputType?: ZipOutputType;
    asTemplate?: boolean;
}): Promise<string | ArrayBuffer | number[] | Uint8Array<ArrayBufferLike> | Blob | Buffer<ArrayBufferLike>>;
declare function editPptx(fileData: ArrayBuffer | Uint8Array | string): Promise<{
    zip: JSZip;
    save: (options?: {
        outputType?: ZipOutputType;
    }) => Promise<string | ArrayBuffer | number[] | Uint8Array<ArrayBufferLike> | Blob | Buffer<ArrayBufferLike>>;
    getSlideCount(): Promise<number>;
    getSlide(slideNum: number): Promise<any>;
    deleteSlide(slideNum: number): Promise<void>;
    moveSlide(from: number, to: number): Promise<void>;
    setMetadata(metadata: Record<string, unknown>): Promise<void>;
    addSlide(slideJson: SerializerSlide): Promise<void>;
}>;

type FluentBuilder = {
    [key: string]: (value?: unknown) => FluentBuilder;
};
type ElementConfig = ((builder: FluentBuilder) => void) | Record<string, unknown>;
type ChartConfig = ((el: SerializerElement) => void) | Record<string, unknown>;
interface ComposerPresentation {
    metadata: Record<string, unknown>;
    slideSize: {
        width: number;
        height: number;
    };
    slides: SerializerSlide[];
}
declare class SlideComposer {
    slide: SerializerSlide;
    constructor();
    background(color: string): this;
    addText(config: ElementConfig): this;
    addShape(config: ElementConfig): this;
    addImage(config: ElementConfig): this;
    addChart(config: ChartConfig): this;
    addGroup(config: ElementConfig): this;
    addDiagram(config: any): this;
}
declare class PPTXComposer {
    presentation: ComposerPresentation;
    constructor();
    slideSize(width: number | {
        width: number;
        height: number;
    }, height?: number): this;
    metadata(metadata: Record<string, unknown>): this;
    title(value: string): this;
    author(value: string): this;
    subject(value: string): this;
    keywords(value: string): this;
    description(value: string): this;
    addSlide(config: ((slide: SlideComposer) => void) | SerializerSlide): this;
    toJSON(): any;
    save(options?: {
        outputType?: ZipOutputType;
        asTemplate?: boolean;
    }): Promise<string | ArrayBuffer | number[] | Uint8Array<ArrayBufferLike> | Blob | Buffer<ArrayBufferLike>>;
}

interface StandardExtractOptions {
    rawDeps?: 'auto' | 'all';
    theme?: {
        colors?: Record<string, string>;
    };
}

interface XmlAttrs {
    order?: number;
    [name: string]: any;
}
interface XmlNode {
    attrs?: XmlAttrs;
    [tagName: string]: any;
}
interface ParseCallbacks {
    onFileStart?: () => void;
    onSlide?: (html: string | Record<string, unknown>, info: {
        slideNum: number;
        fileName: string;
    }) => void;
    onThumbnail?: (thumbnail: string) => void;
    onSlideSize?: (slideSize: {
        width: number;
        height: number;
    }) => void;
    onGlobalCSS?: (css: string) => void;
    onComplete?: (info: {
        executionTime: number;
        slideWidth: number;
        slideHeight: number;
        styleTable?: unknown;
        settings?: unknown;
    }) => void;
    onError?: (err: {
        type: string;
        message: string;
    }) => void;
}
interface ParseSettings {
    themeProcess?: boolean | string;
    mediaProcess?: boolean;
    mediaMuted?: boolean;
    incSlide?: {
        width: number;
        height: number;
    };
    styleTable?: Record<string, unknown>;
    showCustomProps?: boolean;
    fontAliases?: Record<string, string>;
    callbacks?: ParseCallbacks;
}
interface WarpObject {
    slideMasterTextStyles?: any;
    slideLayoutTextStyles?: any;
    slideMasterContent?: any;
    slideLayoutContent?: any;
    [key: string]: any;
}

interface DiagramRelayoutOptions {
    type?: DiagramLayoutType;
    nodes?: PptxDiagramNode[];
    padding?: number;
}
declare function extractDiagramNodes(el: PptxDiagramElement): PptxDiagramNode[] | null;
declare function inferDiagramType(el: PptxDiagramElement): DiagramLayoutType;
declare function relayoutDiagram(el: PptxDiagramElement, options?: DiagramRelayoutOptions): PptxDiagramElement;

interface Point {
    x: number;
    y: number;
}
declare function polarToCartesian(cx: number, cy: number, w: number, h: number, angleInDegrees: number): Point;
declare function shapeArc(cx: number, cy: number, w: number, h: number, startAngle: number, endAngle: number, clockwise?: boolean): string;
declare function shapeArcAlt(cX: number, cY: number, rX: number, rY: number, stAng: number, endAng: number, isClose: boolean): string;
declare function shapeSnipRoundRect(w: number, h: number, sAdj1_val: number, sAdj2_val: number, shpTyp: string, adjTyp: string): string;
declare function shapeSnipRoundRectAlt(w: number, h: number, adj1: number, adj2: number, shapeType: string, adjType: string): string;
declare function shapePie(H: number, w: number, adj1: number, adj2: number, isClose: boolean): [string, string];
declare function shapeGear(w: number, h: number, points: number): string;

type Adj = Record<string, number | string> | undefined;
interface PresetShapeResult {
    d: string;
    transform?: string;
    fillRule?: 'evenodd' | 'nonzero';
    strokes?: {
        d: string;
        width?: number;
    }[];
    strokeOnly?: boolean;
    noFill?: boolean;
}
declare function presetShapePath(prst: string, w: number, h: number, adj?: Adj, opts?: Record<string, unknown>): PresetShapeResult | null;

interface ShapeUtilsModule {
    shapeArc: typeof shapeArc;
    shapeArcAlt: typeof shapeArcAlt;
    shapePie: typeof shapePie;
    shapeGear: typeof shapeGear;
    shapeSnipRoundRect: typeof shapeSnipRoundRect;
    shapeSnipRoundRectAlt: typeof shapeSnipRoundRectAlt;
    polarToCartesian: typeof polarToCartesian;
    presetShapePath: typeof presetShapePath;
    genShape: (node: XmlNode | undefined, pNode: XmlNode | undefined, slideLayoutSpNode: XmlNode | undefined, slideMasterSpNode: XmlNode | undefined, id: string | number | undefined, name: string | undefined, idx: number | undefined, type: string, order: string | number | undefined, warpObj: WarpObject, isUserDrawnBg: boolean | undefined, sType: string, source: string, settings: ParseSettings) => Promise<string>;
}
declare const PPTXShapeUtils: ShapeUtilsModule;

declare function normalizeColor(input: string | null | undefined): string | null;
declare function rgbToHex(r: number, g: number, b: number): string;
declare function hexToRgb(hex: string): {
    r: number;
    g: number;
    b: number;
};
declare function luminance(hex: string): number;
declare function shade(hex: string, amount?: number): string;
declare function withAlpha(hex: string, alphaPct?: number): string;
declare function mixHex(a: string, b: string, t?: number): string;

interface ElementBox {
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    rotation?: number;
}
interface BBox {
    x: number;
    y: number;
    width: number;
    height: number;
}
declare function bboxOf(el: ElementBox): BBox;
declare function unionBBox(els: ElementBox[]): BBox | null;
declare function rotatePoint(px: number, py: number, cx: number, cy: number, deg: number): {
    x: number;
    y: number;
};

declare const ptToPx: (pt: number) => number;
declare const pxToPt: (px: number) => number;
declare const inToPx: (i: number) => number;

declare function fontFamilyStack(typeface: string, customAlias?: string): string;
declare function textRotationDeg(rotation: number, flipH?: boolean, flipV?: boolean): number;
declare function escapeHtml(s: unknown): string;
declare function stripDataUrl(dataUrl: string): string;
declare function extOfDataUrl(dataUrl: string, fallback?: string): string;

declare const uid: (p?: string) => string;
declare const clamp: (v: number, a: number, b: number) => number;
declare const round: (v: number, d?: number) => number;
declare function clone<T>(o: T): T;

declare function base64ToBytes(base64: string): Uint8Array;
declare function bytesToBase64(bytes: Uint8Array): string;

interface RelationshipObject {
    type: string;
    target: string;
}
interface StyleTableItem {
    name: string;
    text: string;
    suffix?: string;
}
interface Callbacks {
    onFileStart?: () => void;
    onError?: (error: {
        type: string;
        message: string;
    }) => void;
    onSlide?: (data: any, info: {
        slideNum: number;
        fileName: string;
    }) => void;
    onThumbnail?: (thumbnail: string | null) => void;
    onSlideSize?: (slideSize: SlideSize) => void;
    onGlobalCSS?: (css: string) => void;
    onComplete?: (info: {
        executionTime: number;
        slideWidth: number;
        slideHeight: number;
        styleTable: StyleTable;
        settings: PptxParserOptions;
    }) => void;
}
interface PptxParserOptions {
    mediaProcess?: boolean;
    mediaMuted?: boolean;
    themeProcess?: boolean | 'colorsAndImageOnly';
    incSlide?: {
        width: number;
        height: number;
    };
    styleTable?: StyleTable;
    callbacks?: Callbacks;
}
interface SlideHtml {
    html: string;
    data: any;
    slideNum: number;
    fileName: string;
}
interface SlideJson {
    data: any;
    slideNum: number;
    fileName: string;
}
interface PptxHtmlResult {
    slides: SlideHtml[];
    slideSize: SlideSize;
    thumbnail: string | null;
    styles: {
        global: string;
    };
    metadata: {
        title?: string;
        subject?: string;
        author?: string;
        keywords?: string;
        description?: string;
        lastModifiedBy?: string;
        created?: string;
        modified?: string;
        category?: string;
        status?: string;
        contentType?: string;
        language?: string;
        version?: string;
    };
    charts: ChartData[];
}
interface PptxJsonResult {
    slides: SlideJson[];
    slideSize: SlideSize;
    thumbnail: string | null;
    styles: {
        global: string;
    };
    metadata: {
        title?: string;
        subject?: string;
        author?: string;
        keywords?: string;
        description?: string;
        lastModifiedBy?: string;
        created?: string;
        modified?: string;
        category?: string;
        status?: string;
        contentType?: string;
        language?: string;
        version?: string;
    };
    charts: ChartData[];
}
interface FileInfo {
    name: string;
    dir: boolean;
    size: number;
}
interface TextContent {
    type: 'text';
    content: string;
}
interface ImageContent {
    type: 'image';
    format: string;
    base64: string;
    dataUrl: string;
}
interface BinaryContent {
    type: 'binary';
    base64: string;
}
interface ErrorContent {
    type: 'error';
    error: string;
}
type FileContent = TextContent | ImageContent | BinaryContent | ErrorContent;
interface PptxFilesResult {
    files: FileInfo[];
    content: {
        [key: string]: FileContent;
    };
}
interface ChartDataPoint {
    x: string;
    y: number;
}
interface ChartSeries {
    key: string;
    values: ChartDataPoint[];
    xlabels: {
        [key: string]: string;
    };
}
interface ChartData {
    chartId: string;
    type: string;
    data: ChartSeries[];
}
interface ProcessedSlideData {
    slideLayoutContent: any;
    slideLayoutTables: any;
    slideMasterContent: any;
    slideMasterTables: any;
    slideContent: any;
    slideResObj: {
        [key: string]: RelationshipObject;
    };
    slideMasterTextStyles: any;
    layoutResObj: {
        [key: string]: RelationshipObject;
    };
    masterResObj: {
        [key: string]: RelationshipObject;
    };
    themeContent: any;
    themeResObj: {
        [key: string]: RelationshipObject;
    };
    diagramContent: any;
    diagramResObj: {
        [key: string]: RelationshipObject;
    };
    defaultTextStyle: any;
    tableStyles: any;
    styleTable: StyleTable;
    chartId: {
        value: number;
    };
    msgQueue: any[];
    bulletCounter: {
        [key: string]: number;
    };
    slideSize: SlideSize;
    index: number;
}
interface TextRun {
    text: string;
    options?: {
        fontSize?: number;
        color?: string;
        bold?: boolean;
        italic?: boolean;
        underline?: boolean;
        fontFace?: string;
        href?: string;
    };
}
interface TextParagraph {
    text?: string;
    runs?: TextRun[];
    align?: 'left' | 'center' | 'right' | 'justify';
    bullet?: boolean;
}
type SlideElement = {
    type: 'text';
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    text?: string;
    runs?: TextRun[];
    paragraphs?: TextParagraph[];
    align?: 'left' | 'center' | 'right' | 'justify';
    valign?: 'top' | 'middle' | 'bottom';
    fontSize?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    fontFace?: string;
    href?: string;
    name?: string;
} | {
    type: 'shape';
    shapeType?: string;
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    fill?: {
        color: string;
    } | 'none';
    line?: {
        color: string;
        width?: number;
    } | 'none';
    rotation?: number;
    name?: string;
} | {
    type: 'image';
    x?: number;
    y?: number;
    width?: number;
    height?: number;
    data?: string;
    src?: string;
    extension?: string;
    href?: string;
    name?: string;
};
interface ComposerSlide {
    background?: string;
    elements?: SlideElement[];
}
interface PptxSerializeOptions {
    outputType?: 'uint8array' | 'arraybuffer' | 'blob' | 'nodebuffer' | 'base64';
}
interface PptxEditor {
    zip: any;
    getSlideCount(): Promise<number>;
    getSlide(slideNum: number): Promise<any>;
    deleteSlide(slideNum: number): Promise<void>;
    moveSlide(from: number, to: number): Promise<void>;
    setMetadata(metadata: Record<string, string>): Promise<void>;
    addSlide(slideJson: ComposerSlide): Promise<void>;
    save(options?: PptxSerializeOptions): Promise<Uint8Array>;
}
declare namespace pptxParser {
    const pptxToHtml: typeof pptxToHtml;
    const pptxToJson: typeof pptxToJson;
    const pptxToStandard: typeof pptxToStandard;
    const pptxToFiles: typeof pptxToFiles;
    const jsonToPptx: typeof jsonToPptx;
    const editPptx: typeof editPptx;
    const PPTXComposer: typeof PPTXComposer;
}

declare const SLIDE_SIZES: any;
declare const FONT_LIST: string[];
declare const FONT_SIZES: number[];
declare const THEMES: any[];
declare const getTheme: (id: any) => any;
declare function setActiveTheme(t: any): void;
declare const SHAPES: ({
    type: string;
    name: string;
    d: string;
    group: string;
    stroke?: undefined;
    opt?: undefined;
} | {
    type: string;
    name: string;
    d: string;
    group: string;
    stroke: boolean;
    opt?: undefined;
} | {
    type: string;
    name: string;
    d: string;
    group: string;
    stroke: boolean;
    opt: {
        name: string;
        fill: string;
        line: {
            color: string;
            width: number;
            endArrow: string;
            startArrow?: undefined;
        };
    };
} | {
    type: string;
    name: string;
    d: string;
    group: string;
    stroke: boolean;
    opt: {
        name: string;
        fill: string;
        line: {
            color: string;
            width: number;
            startArrow: string;
            endArrow: string;
        };
    };
} | {
    type: string;
    name: string;
    d: string;
    group: string;
    opt: {
        name: string;
        fill?: undefined;
        line?: undefined;
    };
    stroke?: undefined;
})[];
declare function shapeStyle(shapeType: any, w: number, h: number): {
    borderRadius: string;
    clipPath?: undefined;
    border?: undefined;
    outline?: undefined;
} | {
    clipPath: string;
    borderRadius?: undefined;
    border?: undefined;
    outline?: undefined;
} | {
    border: string;
    outline: string;
    borderRadius?: undefined;
    clipPath?: undefined;
} | {
    borderRadius?: undefined;
    clipPath?: undefined;
    border?: undefined;
    outline?: undefined;
};
declare const CHART_TYPES: {
    value: string;
    name: string;
}[];
declare function createParagraph(text?: string, style?: any): any;
declare function createTextElement(opts?: any): any;
declare function createShapeElement(shapeType?: string, opts?: any): any;
declare function createImageElement(data: any, opts?: any): any;
declare function createAudioElement(data: any, opts?: any): any;
declare function createVideoElement(data: any, opts?: any): any;
declare function defaultMediaPoster(kind: any): string;
declare function createTableElement(rows?: number, cols?: number, opts?: any): any;
declare function syncTableStyle(el: any): any;
declare function createChartElement(chartType?: string, opts?: any): any;
declare function createGroupElement(children: any, opts?: any): any;
declare function createSlide(elements?: any, opts?: any): any;
declare const TRANSITIONS: {
    value: string;
    name: string;
}[];
declare const TRANSITION_SPEEDS: {
    value: number;
    name: string;
}[];
declare const ANIM_CLASSES: {
    value: string;
    name: string;
}[];
declare const ANIM_TYPES: any;
declare const ANIM_DIRECTIONS: {
    value: string;
    name: string;
}[];
declare const ANIM_TRIGGERS: {
    value: string;
    name: string;
}[];
declare function createDoc(themeId?: string, sizeKey?: string): any;
declare const LAYOUTS: {
    id: string;
    name: string;
    build: typeof buildTitleLayout;
}[];
declare function buildTitleLayout(theme: any, size: any): any[];
declare function layoutElements(layoutId: any, theme: any, slideSize: any): any[];
declare function buildSlideFromLayout(layoutId: any, themeId: any, slideSize: any, extra?: any): any;
declare function elementToPptx(el: any): any;
declare function slideToPptx(slide: any): any;
declare function buildThemeXml(theme: any): any;
declare function docToPptx(doc: any): any;
declare function normalizeBulletIn(b: any): any;
declare function normalizeBulletOut(b: any): any;
declare function docFromPptx(pptxDoc: any, opts?: {
    fileName?: string;
}): any;
declare function applyTextStyle(el: any, patch: any): any;
declare function createStarterDoc(): any;
declare function animDurationMs(duration: unknown): number;

interface StorageAdapter {
    getItem(key: string): string | null;
    setItem(key: string, value: string): void;
    removeItem(key: string): void;
}
declare function normalizeDoc(doc: any): any;
declare function normalizeElement(el: any): void;
declare class EditorStore {
    doc: any;
    slideIndex: number;
    sel: string[];
    editingId: string | null;
    groupEdit: string | null;
    vertexEdit: string | null;
    vertexSel: any;
    clipboard: any[];
    zoom: number;
    showGrid: boolean;
    snap: boolean;
    showNotes: boolean;
    fitted: boolean;
    undoStack: string[];
    redoStack: string[];
    private _lastCoalesce;
    private _listeners;
    private _loading;
    private storage;
    constructor(opts?: {
        storage?: StorageAdapter;
    });
    on(evt: string, fn: Function): () => boolean;
    emit(evt: string, payload?: any): void;
    init(): void;
    get slide(): any;
    get slideCount(): any;
    elements(): any;
    findElement(id: string): any;
    selected(): any[];
    deepFind(id: string, list?: any): any;
    setSel(ids: any, opts?: any): void;
    clearSel(): void;
    toggleSel(id: string): void;
    setGroupEdit(id: string | null): void;
    setSlide(i: number, opts?: any): void;
    update(mutator: (draft: any, before: any) => any, opts?: any): any;
    snapshot(): void;
    undo(): boolean;
    redo(): boolean;
    canUndo(): boolean;
    canRedo(): boolean;
    setDoc(doc: any, opts?: any): void;
    setZoom(z: number): void;
    setView(patch: any): void;
    saveUI(): void;
    persist: (...args: any[]) => void;
}
declare function createStore(opts?: {
    storage?: StorageAdapter;
}): EditorStore;

declare function elementRect(el: any): {
    x: any;
    y: any;
    width: any;
    height: any;
};
declare function rotatedRect(el: any): {
    x0: any;
    y0: any;
    x1: any;
    y1: any;
};
declare function absoluteElementRect(el: any, elements: any[]): any;
declare function effectMargin(el: any): {
    left: number;
    top: number;
    right: number;
    bottom: number;
};
declare function isLineElement(el: any): any;
declare function lineEndpoints(el: any): {
    a: {
        x: any;
        y: any;
    };
    b: {
        x: any;
        y: any;
    };
};
declare function setLineEndpoints(el: any, a: any, b: any): void;
declare function toVertexEditable(el: any): {
    w: any;
    h: any;
    closed: boolean;
    commands: any[];
};
declare function geomPoints(el: any): any[];
declare function connectionPoints(el: any): {
    site: string;
    x: any;
    y: any;
}[];
declare function connectionPointOf(el: any, site: string): {
    x: any;
    y: any;
};
declare function findGlueTarget(p: any, excludeId: string, els: any[], tol?: number): any;
declare function resyncGlue(doc: any, slideIndex: number, shapeIds: string[]): void;
interface SnapGuide {
    type: 'v' | 'h';
    pos: number;
}
interface SnapBoxRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
interface SnapResult {
    dx: number;
    dy: number;
    guides: SnapGuide[];
}
declare function snapBox(box: SnapBoxRect, others: SnapBoxRect[], size: {
    width: number;
    height: number;
}, zoom: number, tolerancePx?: number): SnapResult;

declare function createActions(store: any): {
    cloneElement: (el: any) => any;
    addElement: (el: any, opts?: any) => any;
    deleteSelected: () => void;
    duplicateSelected: () => void;
    copySelected: (cut?: boolean) => void;
    paste: () => void;
    selectAll: () => void;
    nudge: (dx: number, dy: number) => void;
    zOrder: (op: string) => void;
    alignElements: (op: string) => void;
    distribute: (op: string) => void;
    groupSelection: () => void;
    ungroupSelection: () => void;
    toggleLock: (force?: boolean) => void;
    toggleHidden: (force?: boolean) => void;
    addSlide: (layoutId?: string, opts?: any) => any;
    duplicateSlide: (index?: any) => void;
    deleteSlide: (index?: any) => void;
    moveSlide: (from: number, to: number) => void;
    toggleSlideHidden: (index?: any) => void;
    applyLayout: (layoutId: string) => void;
    setBackground: (bg: any) => void;
    setSlideSize: (size: any) => void;
    applyTheme: (themeId: string, all?: boolean) => void;
    setNotes: (text: string) => void;
    applyTextStyleSel: (patch: any, opts?: any) => void;
    setBackgroundImage: (data: any) => void;
    setElementGeo: (id: string, geo: any) => void;
    resizeTable: (el: any, rows: number, cols: number, opts?: any) => void;
    updateElement: (id: string, patch: any, opts?: any) => void;
    findInDoc: (doc: any, id: string, slideIndex?: number | undefined) => any;
    setTransition: (trans: any) => void;
    addAnimation: (anim: any) => void;
    updateAnimation: (index: number, patch: any) => void;
    removeAnimation: (index: number) => void;
    moveAnimation: (index: number, dir: number) => void;
    enterVertexEdit: (id: string) => void;
    exitVertexEdit: () => void;
    setVertexSel: (cmd: number, kind: string) => void;
    addVertexAt: (id: string, p: any) => void;
    deleteSelectedVertex: () => void;
    geom: {
        elementRect: typeof elementRect;
        rotatedRect: typeof rotatedRect;
        absoluteElementRect: typeof absoluteElementRect;
        effectMargin: typeof effectMargin;
        isLineElement: typeof isLineElement;
        lineEndpoints: typeof lineEndpoints;
        setLineEndpoints: typeof setLineEndpoints;
        toVertexEditable: typeof toVertexEditable;
        geomPoints: typeof geomPoints;
        connectionPoints: typeof connectionPoints;
        connectionPointOf: typeof connectionPointOf;
        findGlueTarget: typeof findGlueTarget;
        resyncGlue: typeof resyncGlue;
    };
};

declare function renderChartSVG(el: any, opts?: any): string;

interface DiagramTextUpdate {
    texts: string[];
    changed: boolean;
}
declare function updateDiagramTexts(el: any, texts: string[]): DiagramTextUpdate;

interface ChartQueueItem {
    type: string;
    data: Record<string, unknown>;
}
interface StyleTableEntry {
    name: string;
    suffix?: string;
    text: string;
}
type StyleTable = Record<string, StyleTableEntry>;
type ResourceMap = Record<string, Record<string, string>>;
interface PptxMetadata {
    title?: string;
    subject?: string;
    author?: string;
    keywords?: string;
    description?: string;
    lastModifiedBy?: string;
    created?: string;
    modified?: string;
    category?: string;
    status?: string;
    contentType?: string;
    language?: string;
}
interface CommentItem {
    id?: string;
    author: string;
    text: string;
    dt?: string;
    x?: number;
    y?: number;
    resolved?: boolean;
    replies?: {
        author?: string;
        text: string;
        dt?: string;
    }[];
}
interface SlideDataRecord {
    index: number;
    comments?: CommentItem[];
    slideContent: XmlNode;
    slideLayoutContent?: XmlNode;
    slideMasterContent?: XmlNode;
    themeContent?: XmlNode;
    diagramContent?: XmlNode | string | null;
    slideLayoutTables?: XmlNode;
    slideMasterTables?: XmlNode;
    slideMasterTextStyles?: unknown;
    tableStyles?: XmlNode;
    slideResObj?: ResourceMap;
    layoutResObj?: ResourceMap;
    masterResObj?: ResourceMap;
    themeResObj?: ResourceMap;
    diagramResObj?: ResourceMap;
    styleTable?: StyleTable;
    chartId?: {
        value: number;
    };
    msgQueue?: ChartQueueItem[];
    bulletCounter?: unknown;
    defaultTextStyle?: XmlNode | null;
    [key: string]: unknown;
}
interface HtmlSlideResult {
    html: string;
    data: SlideDataRecord | undefined;
    slideNum: number | undefined;
    fileName: string | undefined;
    hidden: boolean;
}
interface JsonSlideResult {
    data: SlideDataRecord | undefined;
    slideNum: number | undefined;
    fileName: string | undefined;
}
interface FileIndexEntry {
    name: string;
    dir: boolean;
    size: number;
}
type PptxFileData = ArrayBuffer | Uint8Array | string;
interface SlideSize {
    width: number;
    height: number;
    defaultTextStyle?: XmlNode;
}
declare function pptxToHtml(fileData: PptxFileData, options: Partial<ParseSettings>): Promise<{
    slides: HtmlSlideResult[];
    slideSize: {
        width: number;
        height: number;
        defaultTextStyle: XmlNode;
    };
    thumbnail: string | null;
    styles: {
        global: string;
    };
    metadata: PptxMetadata;
    customProps: Record<string, string>;
    charts: Array<Record<string, unknown>>;
} | null>;
declare function pptxToJson(fileData: PptxFileData, options?: Partial<ParseSettings> & {
    mode?: 'raw' | 'semantic';
} & StandardExtractOptions): Promise<{
    slides: JsonSlideResult[];
    slideSize: {
        width: number;
        height: number;
        defaultTextStyle: XmlNode;
    };
    thumbnail: string | null;
    styles: {
        global: string;
    };
    metadata: PptxMetadata;
    customProps: Record<string, string>;
    charts: Array<Record<string, unknown>>;
} | null>;
declare function pptxToStandard(fileData: PptxFileData, options?: Partial<ParseSettings> & StandardExtractOptions): Promise<PptxDocument>;
declare function pptxToFiles(fileData: PptxFileData): Promise<{
    files: FileIndexEntry[];
    content: Record<string, unknown>;
}>;

export { ANIM_CLASSES, ANIM_DIRECTIONS, ANIM_TRIGGERS, ANIM_TYPES, CHART_TYPES, EditorStore, FONT_LIST, FONT_SIZES, LAYOUTS, PPTXComposer, PPTXShapeUtils, SHAPES, SLIDE_SIZES, THEMES, TRANSITIONS, TRANSITION_SPEEDS, absoluteElementRect, animDurationMs, applyTextStyle, base64ToBytes, bboxOf, buildSlideFromLayout, buildThemeXml, bytesToBase64, clamp, clone, createActions, createAudioElement, createChartElement, createDoc, createGroupElement, createImageElement, createParagraph, createShapeElement, createSlide, createStarterDoc, createStore, createTableElement, createTextElement, createVideoElement, pptxToHtml as default, defaultMediaPoster, docFromPptx, docToPptx, editPptx, effectMargin, elementRect, elementToPptx, escapeHtml, extOfDataUrl, extractDiagramNodes, fontFamilyStack, getTheme, hexToRgb, inToPx, inferDiagramType, jsonToPptx, layoutElements, luminance, mixHex, normalizeBulletIn, normalizeBulletOut, normalizeColor, normalizeDoc, normalizeElement, pptxParser, pptxToFiles, pptxToHtml, pptxToJson, pptxToStandard, presetShapePath, ptToPx, pxToPt, relayoutDiagram, renderChartSVG, rgbToHex, rotatePoint, rotatedRect, round, setActiveTheme, shade, shapeStyle, slideToPptx, snapBox, stripDataUrl, syncTableStyle, textRotationDeg, uid, unionBBox, updateDiagramTexts, withAlpha };
export type { BBox, BinaryContent, Callbacks, ChartData, ChartDataPoint, ChartGrouping, ChartSeries, ComposerSlide, DiagramLayoutType, DiagramRelayoutOptions, DiagramTextUpdate, ElementBox, ErrorContent, FileContent, FileInfo, ImageContent, Pptx3D, PptxAnimation, PptxAnimationClass, PptxAnimationTrigger, PptxAudioElement, PptxAutofit, PptxBackground, PptxBullet, PptxChartElement, PptxChartPlot, PptxChartSeries, PptxChartType, PptxComment, PptxConnectorElement, PptxCustomGeometry, PptxDiagramElement, PptxDiagramNode, PptxDiagramShape, PptxDocument, PptxDocumentVersion, PptxEditor, PptxElement, PptxFilesResult, PptxFill, PptxFillGradient, PptxFillGroup, PptxFillImage, PptxFillPattern, PptxFillSolid, PptxFontResource, PptxGaugeElement, PptxGeometryCommand, PptxGeometryPath, PptxGlow, PptxGradientFill, PptxGradientStop, PptxGroupElement, PptxHtmlResult, PptxImageElement, PptxImageSrcRect, PptxImageTile, PptxJsonResult, PptxLine, PptxLineStyle, PptxMathElement, PptxMediaResource, PptxMetadata$1 as PptxMetadata, PptxOleElement, PptxParagraph, PptxParserOptions, PptxPlaceholder, PptxPlaceholderType, PptxRawElement, PptxRawPayload, PptxScene3D, PptxSection, PptxSerializeOptions, PptxShadow, PptxShape3D, PptxShapeEffects, PptxShapeElement, PptxSlide, PptxSlideLayout, PptxSlideMaster, PptxTableCell, PptxTableElement, PptxTableRow, PptxTextElement, PptxTextRun, PptxTheme, PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFonts, PptxTransition, PptxTrendline, PptxTrendlineType, PptxVideoElement, ProcessedSlideData, RelationshipObject, SlideElement, SlideHtml, SlideJson, SlideSize, SnapBoxRect, SnapGuide, SnapResult, StyleTable, StyleTableItem, TextAlign, TextContent, TextParagraph, TextRun, VAlign };
