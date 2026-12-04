import JSZip from 'jszip';
import { PPTXNodeUtils } from './utils/node';
import { PPTXXmlUtils } from './utils/xml';
import { PPTXStyleUtils } from './utils/style';
import { PPTXTextUtils } from './utils/text';
import { PPTXShapeUtils } from './shape/shape';
import { processMsgQueue, processSingleMsg, extractChartsFromSlide } from './utils/chart';
import { SLIDE_FACTOR, FONT_SIZE_FACTOR } from './core/constants';
import { jsonToPptx, editPptx } from './serializer/json-to-pptx';
import { PPTXComposer } from './serializer/composer';
import { buildStandardDocument, parseTiming, type StandardExtractOptions } from './serializer/json-from-pptx';
import type { PptxDocument } from './types/pptx-document';
import type { XmlNode, ParseSettings, ParseCallbacks } from './core/types';
import baseLayoutCss from './css/pptxjs.css';

/** 图表消息队列条目（由解析阶段产生，交给 processMsgQueue 消费） */
interface ChartQueueItem {
    type: string;
    data: Record<string, unknown>;
}

/** styleTable 条目 */
interface StyleTableEntry {
    name: string;
    suffix?: string;
    text: string;
}
/** 样式表：CSS 文本 -> 条目 */
export type StyleTable = Record<string, StyleTableEntry>;

/** 资源对应关系：rId -> { target, type } */
type ResourceMap = Record<string, Record<string, string>>;

/** 幻灯片元数据（docProps/core.xml） */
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

/** 单页批注（来自 ppt/comments/commentsN.xml） */
interface CommentItem {
    id?: string;
    author: string;
    text: string;
    dt?: string;
    x?: number;
    y?: number;
    resolved?: boolean;
    replies?: { author?: string; text: string; dt?: string }[];
}

/** 解析 ppt/comments/commentsN.xml 为批注数组（authorId 映射为作者名） */
function parseComments(xml: any, authors: Record<string, string>, rawXml = ''): CommentItem[] {
    if (!xml || !xml['p:cmLst']) return [];
    // 扩展元数据（解决状态 / 回复）由生成端写在 p:extLst/a:ext/jdoc:comment@jdoc:meta；
    // 用原文按 cm id 取回，缺失时按旧版扁平批注处理。
    const metaById: Record<string, any> = {};
    const cmRe = /<p:cm\b([^>]*)>([\s\S]*?)<\/p:cm>/g;
    let mm: RegExpExecArray | null;
    while ((mm = cmRe.exec(rawXml)) !== null) {
        const id = (mm[1].match(/\sid="([^"]*)"/) || [])[1];
        const metaMatch = mm[2].match(/jdoc:meta="([^"]*)"/);
        if (!id || !metaMatch) continue;
        try {
            metaById[id] = JSON.parse(metaMatch[1]
                .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
                .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'));
        } catch { /* ignore */ }
    }
    const cms = xml['p:cmLst']['p:cm'];
    const arr = Array.isArray(cms) ? cms : (cms ? [cms] : []);
    return arr.map((cm: any, index: number) => {
        const attrs = cm.attrs || {};
        const pos = cm['p:pos'];
        const text = cm['p:text'];
        const id = attrs.id != null ? String(attrs.id) : String(index);
        const meta = metaById[id] || {};
        return {
            id,
            author: authors[String(attrs.authorId)] || 'Author',
            text: typeof text === 'string' ? text : (text && text['#text']) || '',
            dt: attrs.dt,
            x: pos && pos.attrs && pos.attrs.x != null ? Number(pos.attrs.x) : undefined,
            y: pos && pos.attrs && pos.attrs.y != null ? Number(pos.attrs.y) : undefined,
            resolved: !!meta.resolved,
            replies: Array.isArray(meta.replies) ? meta.replies : []
        };
    });
}

/** 单页解析数据（承载 processNodesInSlide 所需的 warp 上下文字段） */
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
    chartId?: { value: number };
    msgQueue?: ChartQueueItem[];
    bulletCounter?: unknown;
    defaultTextStyle?: XmlNode | null;
    [key: string]: unknown;
}

/** pptxToHtml 单页输出 */
interface HtmlSlideResult {
    html: string;
    data: SlideDataRecord | undefined;
    slideNum: number | undefined;
    fileName: string | undefined;
    /** 隐藏幻灯片（p:sld show="0"） */
    hidden: boolean;
}

/** pptxToJson 单页输出（保留结构化数据，不含 html） */
interface JsonSlideResult {
    data: SlideDataRecord | undefined;
    slideNum: number | undefined;
    fileName: string | undefined;
}

/** zip 文件索引条目 */
interface FileIndexEntry {
    name: string;
    dir: boolean;
    size: number;
}

/** 可被 JSZip.loadAsync / 旧版 load 接受的 PPTX 文件数据 */
type PptxFileData = ArrayBuffer | Uint8Array | string;

/** 幻灯片尺寸（含解析端回传的默认文本样式） */
export interface SlideSize {
    width: number;
    height: number;
    /** getSlideSizeAndSetDefaultTextStyle 一并返回，可能为 undefined */
    defaultTextStyle?: XmlNode;
}

/**
 * Parse PPTX file to structured JSON data (internal function)
 * @param {ArrayBuffer} file - The PPTX file data
 * @param {Object} settings - Conversion settings
 * @param {Object} callbacks - Callback functions
 * @param {Object} chartId - Chart ID tracker
 * @param {Object} styleTable - Style table
 * @param {*} defaultTextStyle - Default text style
 * @returns {Promise<Object>} Parsed result with structured data
 */
async function processToJson(file: PptxFileData, settings: ParseSettings, callbacks: ParseCallbacks, chartId: { value: number }, styleTable: StyleTable, defaultTextStyle: XmlNode | null) {
    if ((typeof file === 'string' ? file.length : file.byteLength) < 10) {
        if (callbacks.onError) {
            callbacks.onError({ type: "file_error", message: "Invalid file: file too small" });
        }
        throw new Error("Invalid file: file too small");
    }

    const msgQueue: ChartQueueItem[] = [];
    const zip: JSZip = JSZip.loadAsync ? await JSZip.loadAsync(file) : (new JSZip() as unknown as { load: (f: PptxFileData) => JSZip }).load(file);

    // Parse PPTX to structured data
    const parsedData = await parsePPTXInternal(zip, msgQueue, settings, chartId, styleTable, defaultTextStyle);

    // Return structured data (styleTable is populated during parsing)
    return {
        parsedData,
        msgQueue,
        zip,
        slideSize: parsedData.slideSize,
        thumbnail: parsedData.thumbnail,
        metadata: parsedData.metadata,
        executionTime: parsedData.executionTime
    };
}

/**
 * Parse PPTX to structured data (internal function)
 * @param {JSZip} zip - The JSZip instance
 * @param {Array} msgQueue - Message queue for charts
 * @param {Object} settings - Conversion settings
 * @param {Object} chartId - Chart ID tracker
 * @param {Object} styleTable - Style table
 * @param {*} defaultTextStyle - Default text style
 * @returns {Promise<Object>} Structured PPTX data
 */
async function parsePPTXInternal(zip: JSZip, msgQueue: ChartQueueItem[], settings: ParseSettings, chartId: { value: number }, styleTable: StyleTable, defaultTextStyle: XmlNode | null) {
    const postArray = [];
    const dateBefore = new Date();

    // Extract thumbnail if exists
    const thumbFile = zip.file("docProps/thumbnail.jpeg");
    let thumbnail = null;
    if (thumbFile !== null) {
        const pptxThumbImg = PPTXXmlUtils.base64ArrayBuffer(await thumbFile.async("arraybuffer"));
        thumbnail = pptxThumbImg;
    }

    // Extract metadata from core.xml
    let metadata: PptxMetadata = {};
    try {
        const coreFile = zip.file("docProps/core.xml");
        if (coreFile !== null) {
            const coreContent = await PPTXXmlUtils.readXmlFile(zip, "docProps/core.xml");
            if (coreContent !== null) {
                const coreProperties = coreContent["cp:coreProperties"];
                if (coreProperties) {
                    // Extract common metadata fields
                    metadata = {
                        title: coreProperties["dc:title"] || undefined,
                        subject: coreProperties["dc:subject"] || undefined,
                        author: coreProperties["dc:creator"] || undefined,
                        keywords: coreProperties["cp:keywords"] || undefined,
                        description: coreProperties["dc:description"] || undefined,
                        lastModifiedBy: coreProperties["cp:lastModifiedBy"] || undefined,
                        created: coreProperties["dcterms:created"] || undefined,
                        modified: coreProperties["dcterms:modified"] || undefined,
                        category: coreProperties["cp:category"] || undefined,
                        status: coreProperties["cp:contentStatus"] || undefined,
                        contentType: coreProperties["dc:type"] || undefined,
                        language: coreProperties["dc:language"] || undefined
                    };
                }
            }
        }
    } catch (error) {
        // If error, return empty metadata object
        metadata = {};
    }

    // 解析文档自定义属性（docProps/custom.xml）
    let customProps: Record<string, string> = {};
    try {
        const customContent = await PPTXXmlUtils.readXmlFile(zip, "docProps/custom.xml");
        if (customContent && customContent["Properties"]) {
            const props = customContent["Properties"]["property"];
            const arr = Array.isArray(props) ? props : (props ? [props] : []);
            for (const p of arr) {
                const name = p && p.attrs && p.attrs.name;
                if (!name) continue;
                const valKey = p ? Object.keys(p).find(k => k !== 'attrs' && k !== 'order') : undefined;
                const raw = valKey ? p[valKey] : undefined;
                customProps[name] = (typeof raw === 'string' ? raw : (raw && raw['#text'])) || '';
            }
        }
    } catch {
        customProps = {};
    }

    // 解析批注作者表（ppt/commentAuthors.xml）：id -> name
    const commentAuthors: Record<string, string> = {};
    try {
        const authorsContent = await PPTXXmlUtils.readXmlFile(zip, "ppt/commentAuthors.xml");
        if (authorsContent && authorsContent["p:commentAuthors"]) {
            const authors = authorsContent["p:commentAuthors"]["p:cmAuthor"];
            const arr = Array.isArray(authors) ? authors : (authors ? [authors] : []);
            for (const a of arr) {
                const id = a && a.attrs && a.attrs.id;
                const name = a && a.attrs && a.attrs.name;
                if (id !== undefined) commentAuthors[String(id)] = name || 'Author';
            }
        }
    } catch {
        // ignore
    }

    const filesInfo = await PPTXXmlUtils.getContentTypes(zip);
    // 幻灯片逻辑顺序以 presentation.xml 的 p:sldIdLst 为准（OOXML 规范），而非文件名序号
    filesInfo.slides = await orderSlidesBySldIdLst(zip, filesInfo.slides);
    const slideSize = await PPTXXmlUtils.getSlideSizeAndSetDefaultTextStyle(zip, settings);

    const slides = [];
    const numOfSlides = filesInfo.slides.length;
    
    for (let i = 0; i < numOfSlides; i++) {
        const filename = filesInfo.slides[i];
        let fileNameNoPath = "";

        if (filename.includes("/")) {
            const pathParts = filename.split("/");
            fileNameNoPath = pathParts.pop();
        } else {
            fileNameNoPath = filename;
        }

        let fileNameNoExt = "";
        if (fileNameNoPath.includes(".")) {
            const nameParts = fileNameNoPath.split(".");
            nameParts.pop();
            fileNameNoExt = nameParts.join(".");
        }

        let slideNumber = 1;
        if (fileNameNoExt !== "" && fileNameNoPath.includes("slide")) {
            slideNumber = Number(fileNameNoExt.substring(5));
        }

        // Process slide and get structured data
        const slideData = await processSingleSlideStructured(zip, filename, i, slideSize, msgQueue, settings, chartId, styleTable, defaultTextStyle);

        // 解析本页批注（通过 slide rels 中的 comments 关系定位 commentsN.xml）
        try {
            const resObj: Record<string, any> = (slideData as any).slideResObj || {};
            const commentEntry = Object.values(resObj).find((e: any) => e && e.type === 'comments');
            if (commentEntry) {
                const cXml = await PPTXXmlUtils.readXmlFile(zip, commentEntry.target);
                const cFile = zip.file(commentEntry.target);
                const cRaw = cFile ? await cFile.async('string') : '';
                (slideData as any).comments = parseComments(cXml, commentAuthors, cRaw);
            }
        } catch {
            // ignore
        }

        slides.push({
            slideNum: slideNumber,
            fileName: fileNameNoExt,
            data: slideData
        });
    }

    // 顺序已由 sldIdLst 决定；此处按文件名序号兜底，保证稳定
    slides.sort((a, b) => a.slideNum - b.slideNum);

    const dateAfter = new Date();

    return {
        slides,
        slideSize,
        thumbnail,
        metadata,
        customProps,
        executionTime: dateAfter.getTime() - dateBefore.getTime()
    };
}

/**
 * Process a single slide and extract structured data
 * @param {JSZip} zip - The JSZip instance
 * @param {string} slideFileName - Slide file name
 * @param {number} index - Slide index
 * @param {Object} slideSize - Slide size info
 * @param {Array} msgQueue - Message queue
 * @param {Object} settings - Conversion settings
 * @param {Object} chartId - Chart ID tracker
 * @param {Object} styleTable - Style table
 * @param {*} defaultTextStyle - Default text style
 * @returns {Promise<Object>} Structured slide data
 */

/**
 * 关系 Target → 包内绝对路径（ppt/...）。
 *
 * OOXML 的相对 Target 是相对于「源部件所在目录」解析的（rels 文件位于 dir/_rels/，
 * 源文件位于 dir/）。旧逻辑 `target.replace("../","ppt/")` 只能处理 "../media/x.png"
 * 这种写法，无法处理部分生成器（如 WPS）把图片放在 ppt/slides/media/、rels Target
 * 写成 "media/image1.png"（无 ../ 前缀）的情况，导致这些图片被定位到不存在的
 * ppt/media/ 而全部丢失。这里基于 rels 文件路径推导源目录，完整处理相对路径上溯。
 */
function resolveRelTargetFromRels(relsPath: string, target: string): string {
    if (!target) return target;
    if (/^https?:/i.test(target)) return target;
    // 绝对路径 Target（以 "/" 开头）已是相对包根的写法（如 /ppt/charts/chart2.xml），
    // 直接去掉前导斜杠即可；此前拼成 "ppt" + target 会多出一层 ppt/，
    // 导致图表等部件定位到 ppt/ppt/... 而不存在（表现为图表只剩空占位、无数据）。
    if (target.startsWith('/')) {
        const abs = target.replace(/^\/+/, '');
        return abs.startsWith('ppt/') ? abs : 'ppt/' + abs;
    }
    if (target.startsWith('ppt/')) return target;
    // ppt/slides/_rels/slide1.xml.rels → ppt/slides/（源部件所在目录）
    const baseDir = relsPath.replace(/_rels\/[^/]*\.rels$/, '').replace(/[^/]+$/, '');
    const stack: string[] = [];
    for (const seg of (baseDir + target).split('/')) {
        if (seg === '' || seg === '.') continue;
        if (seg === '..') stack.pop();
        else stack.push(seg);
    }
    return stack.join('/');
}

/**
 * 按 presentation.xml 的 p:sldIdLst 决定幻灯片逻辑顺序。
 *
 * OOXML 规范：演示文稿的显示顺序由 p:sldIdLst 中的 r:id 序列决定，而非
 * slideN.xml 的文件名序号。本库旧逻辑按文件名派生序号排序，遇到「重命名过 /
 * 非 Office 生成」的文件会错序，且与 editPptx 路径（已用 sldIdLst）行为不一致。
 * 此处读取 sldIdLst + presentation.xml.rels 重排；缺失或解析失败时回退原顺序。
 */
async function orderSlidesBySldIdLst(zip: JSZip, slideFiles: string[]): Promise<string[]> {
    try {
        const presFile = zip.file('ppt/presentation.xml');
        if (!presFile) return slideFiles;
        const presText = await presFile.async('string');
        const lstMatch = presText.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/);
        if (!lstMatch) return slideFiles;
        const relIds: string[] = [];
        const sldIdRe = /<p:sldId\s+([^>]*?)\/>/g;
        let m: RegExpExecArray | null;
        while ((m = sldIdRe.exec(lstMatch[1])) !== null) {
            const idMatch = m[1].match(/r:id="([^"]*)"/);
            if (idMatch) relIds.push(idMatch[1]);
        }
        if (!relIds.length) return slideFiles;
        // rId → target（ppt/presentation.xml.rels 的 Target 相对 ppt/，形如 slides/slideN.xml）
        const relMap: Record<string, string> = {};
        const relsFile = zip.file('ppt/_rels/presentation.xml.rels');
        if (relsFile) {
            const relsText = await relsFile.async('string');
            const relRe = /<Relationship\s+([^>]*?)\/?>/g;
            while ((m = relRe.exec(relsText)) !== null) {
                const id = (m[1].match(/Id="([^"]*)"/) || [])[1];
                const tgt = (m[1].match(/Target="([^"]*)"/) || [])[1];
                if (id && tgt) relMap[id] = tgt.replace(/^(\.\.\/)+/, '').replace(/^ppt\//, '');
            }
        }
        const norm = (f: string) => f.replace(/^ppt\//, '').replace(/^\/+/, '');
        const byTarget = new Map<string, string>();
        for (const f of slideFiles) byTarget.set(norm(f), f);
        const ordered: string[] = [];
        const seen = new Set<string>();
        for (const rid of relIds) {
            const tgt = relMap[rid];
            if (!tgt) continue;
            const f = byTarget.get(norm('ppt/' + tgt));
            if (f && !seen.has(f)) { ordered.push(f); seen.add(f); }
        }
        // 追加 sldIdLst 之外的异常文件，保持原顺序兜底
        for (const f of slideFiles) if (!seen.has(f)) ordered.push(f);
        return ordered.length ? ordered : slideFiles;
    } catch {
        return slideFiles;
    }
}

async function processSingleSlideStructured(zip: JSZip, slideFileName: string, index: number, slideSize: SlideSize, msgQueue: ChartQueueItem[], settings: ParseSettings, chartId: { value: number }, styleTable: StyleTable, defaultTextStyle: XmlNode | null) {
    // Read relationship file of the slide
    const resName = `${slideFileName.replace("slides/slide", "slides/_rels/slide")}.rels`;
    const resContent = await PPTXXmlUtils.readXmlFile(zip, resName);
    const relationshipArray = resContent.Relationships.Relationship;

    let layoutFilename = "";
    let diagramFilename = "";
    let notesFilename = ""; // 添加备注文件名
    const slideResObj: ResourceMap = {};

    if (Array.isArray(relationshipArray)) {
        for (const rel of relationshipArray) {
            const relType = rel.attrs.Type;
            const target = resolveRelTargetFromRels(resName, rel.attrs.Target);

            switch (relType) {
                case "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout":
                    layoutFilename = target;
                    break;
                case "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing":
                    diagramFilename = target;
                    slideResObj[rel.attrs.Id] = {
                        type: relType.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                        target
                    };
                    break;
                case "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide":
                    // 处理备注关系
                    notesFilename = target;
                    break;
                default:
                    slideResObj[rel.attrs.Id] = {
                        type: relType.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                        target
                    };
            }
        }
    } else {
        const relType = relationshipArray.attrs.Type;
        const target = resolveRelTargetFromRels(resName, relationshipArray.attrs.Target);

        if (relType === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout") {
            layoutFilename = target;
        } else if (relType === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide") {
            notesFilename = target;
        } else if (relType === "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing") {
            diagramFilename = target;
            slideResObj[relationshipArray.attrs.Id] = {
                type: relType.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                target: target
            };
        } else {
            // 默认处理为slideLayout
            layoutFilename = target;
        }
    }

    // Open slide layout
    const slideLayoutContent = await PPTXXmlUtils.readXmlFile(zip, layoutFilename);
    const slideLayoutTables = PPTXNodeUtils.indexNodes(slideLayoutContent);
    const layoutColorOverride = PPTXXmlUtils.getTextByPathList(slideLayoutContent, ["p:sldLayout", "p:clrMapOvr", "a:overrideClrMapping"]);

    let slideLayoutClrOvride: Record<string, unknown> = {};
    if (layoutColorOverride !== undefined) {
        slideLayoutClrOvride = layoutColorOverride.attrs;
    }

    // Read slide master
    const slideLayoutResFilename = `${layoutFilename.replace("slideLayouts/slideLayout", "slideLayouts/_rels/slideLayout")}.rels`;
    const slideLayoutResContent = await PPTXXmlUtils.readXmlFile(zip, slideLayoutResFilename);
    const layoutRelArray = slideLayoutResContent.Relationships.Relationship;

    let masterFilename = "";
    const layoutResObj: ResourceMap = {};

    if (Array.isArray(layoutRelArray)) {
        for (const rel of layoutRelArray) {
            const relType = rel.attrs.Type;
            const target = resolveRelTargetFromRels(slideLayoutResFilename, rel.attrs.Target);

            if (relType === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster") {
                masterFilename = target;
            } else {
                layoutResObj[rel.attrs.Id] = {
                    type: relType.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                    target
                };
            }
        }
    } else {
        masterFilename = resolveRelTargetFromRels(slideLayoutResFilename, layoutRelArray.attrs.Target);
    }

    // Open slide master
    const slideMasterContent = await PPTXXmlUtils.readXmlFile(zip, masterFilename);
    const slideMasterTextStyles = PPTXXmlUtils.getTextByPathList(slideMasterContent, ["p:sldMaster", "p:txStyles"]);
    const slideMasterTables = PPTXNodeUtils.indexNodes(slideMasterContent);

    // Read slide master relationships
    const slideMasterResFilename = `${masterFilename.replace("slideMasters/slideMaster", "slideMasters/_rels/slideMaster")}.rels`;
    const slideMasterResContent = await PPTXXmlUtils.readXmlFile(zip, slideMasterResFilename);
    const masterRelArray = slideMasterResContent.Relationships.Relationship;

    let themeFilename = "";
    const masterResObj: ResourceMap = {};

    if (Array.isArray(masterRelArray)) {
        for (const rel of masterRelArray) {
            const relType = rel.attrs.Type;
            const target = resolveRelTargetFromRels(slideMasterResFilename, rel.attrs.Target);

            if (relType === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme") {
                themeFilename = target;
            } else {
                masterResObj[rel.attrs.Id] = {
                    type: relType.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                    target
                };
            }
        }
    } else {
        themeFilename = resolveRelTargetFromRels(slideMasterResFilename, masterRelArray.attrs.Target);
    }

    // Load theme file
    let themeContent;
    const themeResObj: ResourceMap = {};

    if (themeFilename !== undefined) {
        const themeName = themeFilename.split("/").pop();
        const themeResFileName = `${themeFilename.replace(String(themeName), `_rels/${themeName}`)}.rels`;

        themeContent = await PPTXXmlUtils.readXmlFile(zip, themeFilename);
        const themeResContent = await PPTXXmlUtils.readXmlFile(zip, themeResFileName);

        if (themeResContent !== null) {
            const themeRelArray = themeResContent.Relationships.Relationship;
            if (themeRelArray !== undefined) {
                if (Array.isArray(themeRelArray)) {
                    for (const rel of themeRelArray) {
                        themeResObj[rel.attrs.Id] = {
                            type: rel.attrs.Type.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                            target: resolveRelTargetFromRels(themeResFileName, rel.attrs.Target)
                        };
                    }
                } else {
                    themeResObj[themeRelArray.attrs.Id] = {
                        type: themeRelArray.attrs.Type.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                        target: resolveRelTargetFromRels(themeResFileName, themeRelArray.attrs.Target)
                    };
                }
            }
        }
    }

    // Load diagram file
    let diagramContent: XmlNode | string | null = {};
    const diagramResObj: ResourceMap = {};

    if (diagramFilename !== undefined) {
        const diagramName = diagramFilename.split("/").pop();
        const diagramResFileName = `${diagramFilename.replace(String(diagramName), `_rels/${diagramName}`)}.rels`;

        diagramContent = await PPTXXmlUtils.readXmlFile(zip, diagramFilename);
        if (diagramContent !== null && diagramContent !== undefined && diagramContent !== "") {
            const diagramJson = JSON.stringify(diagramContent);
            const cleanedJson = diagramJson.replace(/dsp:/g, "p:");
            diagramContent = JSON.parse(cleanedJson);
        }

        const diagramResContent = await PPTXXmlUtils.readXmlFile(zip, diagramResFileName);
        if (diagramResContent !== null) {
            const diagramRelArray = diagramResContent.Relationships.Relationship;
            if (Array.isArray(diagramRelArray)) {
                for (const rel of diagramRelArray) {
                    diagramResObj[rel.attrs.Id] = {
                        type: rel.attrs.Type.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                        target: resolveRelTargetFromRels(diagramResFileName, rel.attrs.Target)
                    };
                }
            } else {
                diagramResObj[diagramRelArray.attrs.Id] = {
                    type: diagramRelArray.attrs.Type.replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships/", ""),
                    target: resolveRelTargetFromRels(diagramResFileName, diagramRelArray.attrs.Target)
                };
            }
        }
    }

    // Load table styles
    const tableStyles = await PPTXXmlUtils.readXmlFile(zip, "ppt/tableStyles.xml");

    // Read slide content
    const slideContent = await PPTXXmlUtils.readXmlFile(zip, slideFileName, true);
    
    // Read notes content if available
    let notesContent = null;
    if (notesFilename) {
        notesContent = await PPTXXmlUtils.readXmlFile(zip, notesFilename);
    }

    const nodes = slideContent["p:sld"]["p:cSld"]["p:spTree"];

    const processFullTheme = settings.themeProcess;

    // Return structured slide data
    return {
        slideLayoutContent,
        slideLayoutTables,
        slideMasterContent,
        slideMasterTables,
        slideContent,
        slideResObj,
        slideMasterTextStyles,
        layoutResObj,
        masterResObj,
        themeContent,
        themeResObj,
        diagramContent,
        diagramResObj,
        notesContent, // 添加备注内容
        defaultTextStyle: slideSize.defaultTextStyle || defaultTextStyle,
        tableStyles,
        styleTable,
        chartId,
        msgQueue,
        bulletCounter: {},
        slideSize,
        index
    };
}

/**
 * Convert structured slide data to HTML
 * @param {Object} slideData - Structured slide data
 * @param {Object} slideSize - Slide size info
 * @param {Object} settings - Conversion settings
 * @param {JSZip} zip - The JSZip instance
 * @returns {Promise<string>} Slide HTML
 */
async function convertSlideDataToHtml(slideData: SlideDataRecord, slideSize: SlideSize, settings: ParseSettings, zip: JSZip, slideNum: number | undefined, docCustomProps?: Record<string, string>) {
    const warpObj = {
        slideLayoutContent: slideData.slideLayoutContent,
        slideLayoutTables: slideData.slideLayoutTables,
        slideMasterContent: slideData.slideMasterContent,
        slideMasterTables: slideData.slideMasterTables,
        slideContent: slideData.slideContent,
        slideResObj: slideData.slideResObj,
        slideMasterTextStyles: slideData.slideMasterTextStyles,
        layoutResObj: slideData.layoutResObj,
        masterResObj: slideData.masterResObj,
        themeContent: slideData.themeContent,
        themeResObj: slideData.themeResObj,
        diagramContent: slideData.diagramContent,
        diagramResObj: slideData.diagramResObj,
        defaultTextStyle: slideData.defaultTextStyle,
        tableStyles: slideData.tableStyles,
        styleTable: slideData.styleTable,
        chartId: slideData.chartId,
        msgQueue: slideData.msgQueue,
        bulletCounter: slideData.bulletCounter,
        zip: zip
    };

    const processFullTheme: boolean | string | undefined = settings.themeProcess;
    let bgResult = "";
    if (processFullTheme === true) {
        bgResult = await PPTXNodeUtils.getBackground(warpObj, slideSize, slideData.index, settings);
    }

    let bgColor: string | undefined = "";
    if (processFullTheme === "colorsAndImageOnly") {
        bgColor = await PPTXStyleUtils.getSlideBackgroundFill(warpObj, slideData.index);
    }
    
    // 检测幻灯片过渡效果
    let transitionClass = "";
    const transitionData = extractSlideTransition(slideData.slideContent);
    if (transitionData) {
        transitionClass = ` data-transition='${JSON.stringify(transitionData)}'`;
    }

    // 隐藏幻灯片（p:sld show="0"）
    let hiddenClass = "";
    const sldAttrs = (slideData.slideContent as any)["p:sld"] && (slideData.slideContent as any)["p:sld"].attrs;
    if (sldAttrs && String(sldAttrs.show) === "0") {
        hiddenClass = ` data-hidden='true'`;
    }

    // 计时：自动播放 + 元素动画（p:timing）
    let timingClass = "";
    const timingData = extractSlideTiming(slideData.slideContent);
    if (timingData) {
        const payload: Record<string, unknown> = {};
        if (timingData.advanceTime != null) payload.autoplay = timingData.advanceTime;
        if (timingData.animations.length) payload.animations = timingData.animations;
        timingClass = ` data-timing='${JSON.stringify(payload)}'`;
    }

    const slideIdAttr = slideNum ? ` id="slide-${slideNum}"` : "";
    let result = `<section class='slide'${slideIdAttr}${transitionClass}${hiddenClass}${timingClass} style='width:${slideSize.width}px; height:${slideSize.height}px;${bgColor}'>`;
    result += bgResult;

    const nodes = slideData.slideContent["p:sld"]["p:cSld"]["p:spTree"];
    for (const nodeKey in nodes) {
        if (Array.isArray(nodes[nodeKey])) {
            for (const node of nodes[nodeKey]) {
                result += await PPTXNodeUtils.processNodesInSlide(nodeKey, node, nodes, warpObj, "slide", "group", settings);
            }
        } else {
            result += await PPTXNodeUtils.processNodesInSlide(nodeKey, nodes[nodeKey], nodes, warpObj, "slide", "group", settings);
        }
    }

    const esc = (s: string) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

    // ===== 批注可视化（来自 ppt/comments/commentsN.xml）=====
    const comments = (slideData as any).comments as CommentItem[] | undefined;
    if (comments && comments.length) {
        const emuToPx = (e?: number) => (e == null ? 0 : e / 9525);
        const noteHtml = comments.map((c, i) => {
            const left = c.x != null ? emuToPx(c.x) : (slideSize.width - 220);
            const top = c.y != null ? emuToPx(c.y) : (8 + i * 76);
            return `<div class="pptx-comment" style="position:absolute;left:${left}px;top:${top}px;width:200px;box-sizing:border-box;background:#fff7cc;border:1px solid #f1d27a;border-radius:8px;padding:8px 10px;box-shadow:0 2px 6px rgba(0,0,0,.15);font:12px/1.4 sans-serif;color:#3b2f00;z-index:60;">` +
                `<div style="font-weight:700;margin-bottom:2px;">${esc(c.author)}</div>` +
                `<div style="white-space:pre-wrap;">${esc(c.text)}</div>` +
                (c.dt ? `<div style="margin-top:4px;font-size:10px;color:#8a7a3a;">${esc(String(c.dt).slice(0, 10))}</div>` : '') +
                `</div>`;
        }).join('');
        result += `<div class="pptx-comments">${noteHtml}</div>`;
    }

    // ===== 演讲者备注（ppt/notesSlides/notesSlideN.xml）=====
    // 备注属于演讲者信息，不应遮挡幻灯片画面：用一个可被 CSS 隐藏的容器承载，
    // 同时写入 section 的 data-notes 属性，方便宿主按需要提取（导出/讲者视图）。
    const notesText = extractNotesFromContent((slideData as any).notesContent);
    if (notesText) {
        result += `<div class="pptx-notes" data-notes="${esc(notesText)}" style="display:none;white-space:pre-wrap;">${esc(notesText)}</div>`;
    }

    // ===== 文档自定义属性可视化（docProps/custom.xml）=====
    // 自定义属性是文档级数据，仅在首页渲染一次，避免每页重复
    if (docCustomProps && slideNum === 1 && Object.keys(docCustomProps).length) {
        const rows = Object.entries(docCustomProps)
            .map(([k, v]) => `<div class="pptx-custom-prop"><span class="pptx-custom-prop-name">${esc(k)}</span><span class="pptx-custom-prop-value">${esc(v)}</span></div>`)
            .join('');
        result += `<div class="pptx-custom-props" style="position:absolute;left:0;bottom:0;max-width:60%;box-sizing:border-box;background:rgba(255,255,255,.92);border:1px solid #cbd5e1;border-radius:6px;padding:6px 8px;font:11px/1.5 sans-serif;color:#334155;z-index:55;">${rows}</div>`;
    }

    return `${result}</div></section>`;
}

/**
 * Generate global CSS
 * @param {Object} styleTable - Style table
 * @returns {string} CSS text
 */
function genGlobalCSS(styleTable: StyleTable) {
    // 基础布局骨架（.block/.content 等）随 global 一起返回，消费方无需再单独引入 pptxjs.css
    let cssText = baseLayoutCss + "\n";
    for (const key in styleTable) {
        const suffix = styleTable[key].suffix || "";
        cssText += ` .${styleTable[key].name}${suffix}{${styleTable[key].text}}\n`;
    }
    return cssText;
}

/**
 * PPTX to HTML converter
 * @param {ArrayBuffer} fileData - The PPTX file data
 * @param {Object} options - Conversion options
 * @returns {Promise<Object>} Parsed result
 */
async function pptxToHtml(fileData: PptxFileData, options: Partial<ParseSettings>) {
    // Merge default settings with user options
    const settings: ParseSettings = {
        mediaProcess: true,
        mediaMuted: false,
        themeProcess: true,
        incSlide: {
            width: 0,
            height: 0
        },
        styleTable: {},
        ...options
    };

    // Callback functions
    const callbacks = settings.callbacks || {};

    // State variables
    let defaultTextStyle: any = null;
    const chartId = { value: 0 };
    const styleTable = settings.styleTable as StyleTable;
    let isDone = false;

    // Trigger file start callback
    if (callbacks.onFileStart) {
        callbacks.onFileStart();
    }

    /**
     * Convert PPTX file to HTML
     * @param {ArrayBuffer} file - The PPTX file data
     * @returns {Promise<Object>} Parsed result
     */
    async function convertToHtml(file: PptxFileData) {
        // Step 1: Parse PPTX to structured JSON data
        const { parsedData, msgQueue, zip, slideSize, thumbnail, metadata, executionTime } = 
            await processToJson(file, settings, callbacks, chartId, styleTable, defaultTextStyle);

        // Step 2: Convert structured data to HTML result
        const result = {
            slides: [] as HtmlSlideResult[],
            slideSize,
            thumbnail,
            styles: {
                global: ""
            },
            metadata,
            customProps: parsedData.customProps,
            charts: [] as Array<Record<string, unknown>>
        };

        // Step 3: Process slides and convert to HTML
        for (const slideData of parsedData.slides) {
            const slideHtml = await convertSlideDataToHtml(slideData.data, slideSize, settings, zip, slideData.slideNum, parsedData.customProps);
            const sldAttrs = (slideData.data as any).slideContent && (slideData.data as any).slideContent["p:sld"] && (slideData.data as any).slideContent["p:sld"].attrs;
            const hidden = !!(sldAttrs && String(sldAttrs.show) === "0");
            result.slides.push({
                html: slideHtml,
                data: slideData.data,  // Keep structured data for potential reuse
                slideNum: slideData.slideNum,
                fileName: slideData.fileName,
                hidden
            });

            if (callbacks.onSlide) {
                callbacks.onSlide(slideHtml, {
                    slideNum: slideData.slideNum,
                    fileName: slideData.fileName
                });
            }
        }

        // Step 4: Generate global CSS after all slides are processed
        result.styles.global = genGlobalCSS(styleTable);

        // Step 5: Trigger other callbacks
        if (thumbnail && callbacks.onThumbnail) {
            callbacks.onThumbnail(thumbnail);
        }

        if (slideSize && callbacks.onSlideSize) {
            callbacks.onSlideSize(slideSize);
        }

        if (callbacks.onGlobalCSS) {
            callbacks.onGlobalCSS(result.styles.global);
        }

        // Step 6: Process message queue for charts
        processMsgQueue(msgQueue, result);
        isDone = true;

        if (callbacks.onComplete) {
            callbacks.onComplete({
                executionTime,
                slideWidth: slideSize?.width || 0,
                slideHeight: slideSize?.height || 0,
                styleTable,
                settings
            });
        }

        return result;
    }

    // Process the file data
    if (fileData) {
        return convertToHtml(fileData);
    }
    return null;
}

/**
 * PPTX to JSON converter
 * @param {ArrayBuffer} fileData - The PPTX file data
 * @param {Object} options - Conversion options
 * @returns {Promise<Object>} Parsed result
 */
async function pptxToJson(fileData: PptxFileData, options: Partial<ParseSettings> & { mode?: 'raw' | 'semantic' } & StandardExtractOptions = {}) {
    // Merge default settings with user options
    const settings: ParseSettings = {
        mediaProcess: true,
        mediaMuted: false,
        themeProcess: true,
        incSlide: {
            width: 0,
            height: 0
        },
        styleTable: {},
        ...options
    };

    // Callback functions
    const callbacks = settings.callbacks || {};

    // State variables
    let defaultTextStyle: any = null;
    const chartId = { value: 0 };
    const styleTable = settings.styleTable as StyleTable;
    let isDone = false;

    // Trigger file start callback
    if (callbacks.onFileStart) {
        callbacks.onFileStart();
    }

    /**
     * Convert PPTX file to JSON
     * @param {ArrayBuffer} file - The PPTX file data
     * @returns {Promise<Object>} Parsed result
     */
    async function convertToJson(file: PptxFileData) {
        // Step 1: Parse PPTX to structured JSON data
        const { parsedData, msgQueue, zip, slideSize, thumbnail, metadata, executionTime } = 
            await processToJson(file, settings, callbacks, chartId, styleTable, defaultTextStyle);

        // Step 2: Convert structured data to JSON result
        const result = {
            slides: [] as JsonSlideResult[],
            slideSize,
            thumbnail,
            styles: {
                global: genGlobalCSS(styleTable)
            },
            metadata,
            customProps: parsedData.customProps,
            charts: [] as Array<Record<string, unknown>>
        };

        // Step 3: Process slides and keep as structured data
        for (const slideData of parsedData.slides) {
            // 本链路不做 HTML 转换，需独立扫描一次图表部件，
            // 否则 msgQueue 始终为空、结果 charts 恒为 []
            await extractChartsFromSlide(slideData.data, zip);

            result.slides.push({
                data: slideData.data,
                slideNum: slideData.slideNum,
                fileName: slideData.fileName
            });

            if (callbacks.onSlide) {
                callbacks.onSlide(slideData.data, {
                    slideNum: slideData.slideNum,
                    fileName: slideData.fileName
                });
            }
        }

        // Step 4: Trigger other callbacks
        if (thumbnail && callbacks.onThumbnail) {
            callbacks.onThumbnail(thumbnail);
        }

        if (slideSize && callbacks.onSlideSize) {
            callbacks.onSlideSize(slideSize);
        }

        if (callbacks.onGlobalCSS) {
            callbacks.onGlobalCSS(result.styles.global);
        }

        // Step 5: Process message queue for charts
        processMsgQueue(msgQueue, result);
        isDone = true;

        // semantic 模式：附加标准 PptxDocument（与 jsonToPptx 同源）
        if (options.mode === 'semantic') {
            (result as any).document = await buildStandardDocument(parsedData, zip, { rawDeps: options.rawDeps || 'auto' });
        }

        if (callbacks.onComplete) {
            callbacks.onComplete({
                executionTime,
                slideWidth: slideSize?.width || 0,
                slideHeight: slideSize?.height || 0,
                styleTable,
                settings
            });
        }

        return result;
    }

    // Process the file data
    if (fileData) {
        return convertToJson(fileData);
    }
    return null;
}

/**
 * PPTX → 标准 JSON（统一契约 PptxDocument）
 *
 * 直接产出 types/pptx-document.ts 定义的 PptxDocument，与 jsonToPptx 输入同源，
 * 可立即交回 jsonToPptx 还原，实现 JSON 级 round-trip。等价于 pptxToJson(..., {mode:'semantic'}).document。
 * @param {ArrayBuffer} fileData - The PPTX file data
 * @param {Object} options - 同 pptxToJson 的解析选项
 * @returns {Promise<PptxDocument>} 标准 PPTX JSON
 */
async function pptxToStandard(fileData: PptxFileData, options: Partial<ParseSettings> & StandardExtractOptions = {}) {
    // Merge default settings with user options
    const settings: ParseSettings = {
        mediaProcess: true,
        mediaMuted: false,
        themeProcess: true,
        incSlide: {
            width: 0,
            height: 0
        },
        styleTable: {},
        ...options
    };

    const callbacks = settings.callbacks || {};

    let defaultTextStyle: any = null;
    const chartId = { value: 0 };
    const styleTable = settings.styleTable as StyleTable;

    if (callbacks.onFileStart) {
        callbacks.onFileStart();
    }

    const { parsedData, zip } = await processToJson(fileData, settings, callbacks, chartId, styleTable, defaultTextStyle);

    const doc = await buildStandardDocument(parsedData, zip, { rawDeps: options.rawDeps || 'auto' });

    if (callbacks.onComplete) {
        callbacks.onComplete({
            executionTime: parsedData.executionTime,
            slideWidth: parsedData.slideSize?.width || 0,
            slideHeight: parsedData.slideSize?.height || 0,
            styleTable,
            settings
        });
    }

    return doc;
}

/**
 * PPTX to File Index and Content converter
 * @param {ArrayBuffer} fileData - The PPTX file data
 * @returns {Promise<Object>} File index and content result
 */
async function pptxToFiles(fileData: PptxFileData) {
    if ((typeof fileData === 'string' ? fileData.length : fileData.byteLength) < 10) {
        throw new Error("Invalid file: file too small");
    }

    const zip: JSZip = JSZip.loadAsync ? await JSZip.loadAsync(fileData) : (new JSZip() as unknown as { load: (f: PptxFileData) => JSZip }).load(fileData);

    const result: { files: FileIndexEntry[]; content: Record<string, unknown> } = {
        files: [],
        content: {}
    };

    // Iterate through all files in the zip
    const promises: Promise<void>[] = [];
    zip.forEach((relativePath: string, zipEntry: JSZip.JSZipObject) => {
        result.files.push({
            name: relativePath,
            dir: zipEntry.dir,
            size: (zipEntry as unknown as { _data: { uncompressedSize: number } })._data.uncompressedSize
        });

        // Read file content based on type
        const promise = (async () => {
            try {
                if (zipEntry.dir) {
                    return;
                }

                const ext = (relativePath.split('.').pop() ?? '').toLowerCase();

                // For XML files, read as text
                if (ext === 'xml' || ext === 'rels') {
                    const content = await zipEntry.async('text');
                    result.content[relativePath] = {
                        type: 'text',
                        content: content
                    };
                }
                // For image files, read as base64
                else if (['png', 'jpg', 'jpeg', 'gif', 'bmp', 'svg'].includes(ext)) {
                    const base64 = await zipEntry.async('base64');
                    result.content[relativePath] = {
                        type: 'image',
                        format: ext,
                        base64: base64,
                        dataUrl: `data:image/${ext === 'jpg' ? 'jpeg' : ext};base64,${base64}`
                    };
                }
                // For other binary files, read as base64
                else {
                    const base64 = await zipEntry.async('base64');
                    result.content[relativePath] = {
                        type: 'binary',
                        base64: base64
                    };
                }
            } catch (error: unknown) {
                result.content[relativePath] = {
                    type: 'error',
                    error: error instanceof Error ? error.message : String(error)
                };
            }
        })();

        promises.push(promise);
    });

    await Promise.all(promises);

    return result;
}

/**
 * 从 notesSlide XML 提取演讲者备注纯文本。
 * 只取正文占位符（ph type=body）与无占位符文本框，跳过页码/日期/页脚/幻灯片缩略图占位符，
 * 避免把自动生成的 "1" / 日期混进备注；同一段落的多个 run 合并为一行。
 * 注意：语义层的 extractNotes（json-from-pptx）取所有 run 逐行拼接，二者口径不同——
 * 此处面向讲者视图展示，故过滤占位符并按段落分行。
 */
function extractNotesFromContent(notesContent: XmlNode | null | undefined): string | undefined {
    if (!notesContent) return undefined;
    const spTree = PPTXXmlUtils.getTextByPathList(notesContent, ['p:notesSlide', 'p:cSld', 'p:spTree']);
    if (!spTree) return undefined;
    const asArr = <T>(v: T | T[] | undefined): T[] => (Array.isArray(v) ? v : v != null ? [v] : []);
    const texts: string[] = [];
    for (const sp of asArr<any>(spTree['p:sp'])) {
        const nvSpPr = sp?.['p:nvSpPr'];
        const nvPr = nvSpPr?.['p:nvPr'];
        const ph = nvPr?.['p:ph'];
        const phType = ph?.attrs?.type ?? ph?.attrs?.['type'];
        // 正文占位符或无占位符的独立文本框才计入；其余（sldNum/dt/ftr/sldImg）跳过
        if (ph && phType != null && phType !== 'body') continue;
        const txBody = sp['p:txBody'];
        if (!txBody) continue;
        for (const p of asArr<any>(txBody['a:p'])) {
            let line = '';
            for (const r of asArr<any>(p['a:r'])) {
                const t = r?.['a:t'];
                if (typeof t === 'string') line += t;
                else if (t && typeof t === 'object' && typeof (t as any).text === 'string') line += (t as any).text;
            }
            if (line) texts.push(line);
        }
    }
    const joined = texts.join('\n').trim();
    return joined.length ? joined : undefined;
}

// Export functions
/**
 * 提取幻灯片过渡效果数据
 * @param {Object} slideContent - 幻灯片内容
 * @returns {Object|null} 过渡效果数据或null
 */
function extractSlideTransition(slideContent: XmlNode) {
    // 检查slide中是否有transition元素
    const sld = slideContent["p:sld"];
    if (!sld) return null;
    
    const transition = PPTXXmlUtils.getTextByPathList(sld, ["p:transition"]);
    if (!transition) return null;
    
    // 解析过渡效果类型
    let transitionType = "fade"; // 默认淡入淡出
    let duration = 1000; // 默认1秒
    
    // 检查具体的过渡类型
    const transitionTypes = [
        "p:blinds", "p:checker", "p:circle", "p:comb", 
        "p:cover", "p:dissolve", "p:fade", "p:push",
        "p:random", "p:split", "p:strips", "p:wipe"
    ];
    
    for (const type of transitionTypes) {
        if (transition[type]) {
            transitionType = type.replace("p:", "");
            break;
        }
    }
    
    // 获取持续时间
    if (transition.attrs && transition.attrs["spd"]) {
        // spd值: slow=3, med=2, fast=1
        const speedMap: Record<string, number> = { "1": 500, "2": 1000, "3": 2000 };
        duration = speedMap[transition.attrs["spd"]] || 1000;
    }
    
    const out: any = {
        type: transitionType,
        duration: duration
    };
    // 自动换片与点击换片：与标准 JSON（extractSlideTransition → PptxTransition）保持同一字段，
    // 让预览放映（data-transition）与编辑放映读到同一套语义。
    const ta = (transition as any).attrs;
    if (ta) {
        if (ta.advTm != null) out.advanceAfterTime = Math.round(Number(ta.advTm) || 0);
        // 与标准 JSON 链路一致：规范属性名 advClick，兼容历史误写的 advanceOnClick
        const clickAttr = ta.advClick ?? ta.advanceOnClick;
        if (clickAttr === '0' || clickAttr === 0 || clickAttr === 'false' || clickAttr === false) {
            out.advanceOnClick = false;
        }
    }
    // dir 属于类型子元素（如 p:wipe@dir），不是 p:transition 本身；
    // 生成端正是这样写的，故从 p:<type> 节点取，p:transition@dir 仅作旧文件兜底。
    const typeNode = (transition as any)[`p:${transitionType}`];
    const dir = (typeNode && typeNode.attrs && typeNode.attrs.dir) ?? ta?.dir;
    if (dir != null) out.direction = String(dir);
    return out;
}

/**
 * 提取幻灯片计时（自动播放 + 元素动画），解析自 p:timing。
 * 与标准 JSON 链路共用 parseTiming，保证预览端与编辑端读到的动画一致。
 * @returns {Object|null} { advanceTime, animations:[{spid,type,duration,trigger,direction,...}] } 或 null
 */
function extractSlideTiming(slideContent: XmlNode) {
    const parsed = parseTiming(slideContent);
    if (parsed.advanceTime == null && parsed.animations.length === 0) return null;
    const animations = parsed.animations.map((a) => {
        const anim: Record<string, unknown> = {
            spid: Number(a.spid), type: a.type, duration: a.duration
        };
        if (a.presetClass) anim.presetClass = a.presetClass;
        if (a.presetId != null) anim.presetId = a.presetId;
        if (a.direction) anim.direction = a.direction;
        if (a.trigger) anim.trigger = a.trigger;
        if (a.delay != null) anim.delay = a.delay;
        if (a.repeat != null) anim.repeat = a.repeat;
        return anim;
    });
    return { advanceTime: parsed.advanceTime, animations };
}

export default pptxToHtml;
export { pptxToJson, pptxToHtml, pptxToFiles, jsonToPptx, editPptx, PPTXComposer, pptxToStandard };
// SmartArt 重布局引擎（P2-9）：对解析端 diagram 元素按目标布局类别重排节点，
// 生成端自动重建 data/drawing 部件并复用 __raw 的 layout/colors/quickStyle 原件
export { relayoutDiagram, inferDiagramType, extractDiagramNodes } from './core/diagram-relayout';
export type { DiagramRelayoutOptions } from './core/diagram-relayout';
export { PPTXShapeUtils } from './shape/shape';
export { presetShapePath } from './shape/preset-shape';
export * from './utils/color';
export * from './utils/geometry';
export * from './utils/units';
export * from './utils/format';
export * from './utils/misc';
// 转换引擎的 base64 编解码工具（双端可用、无重依赖），供编辑器前端复用
export { base64ToBytes, bytesToBase64 } from './convert/core/input';
export * from './types/pptx-document';
export * from './compatibility-types';

// Headless 编辑器内核（与 UI 无关：文档模型 + PPTX 双向转换 + 状态/操作 + 图表 + 元素几何）
export * from './editor/model';
export { createStore, EditorStore, normalizeDoc, normalizeElement } from './editor/store';
export { createActions } from './editor/actions';
export { renderChartSVG } from './editor/charts';
export { elementRect, rotatedRect, effectMargin, absoluteElementRect, snapBox } from './editor/geometry';
export type { SnapGuide, SnapBoxRect, SnapResult } from './editor/geometry';
export { updateDiagramTexts } from './editor/diagram-text';
export type { DiagramTextUpdate } from './editor/diagram-text';