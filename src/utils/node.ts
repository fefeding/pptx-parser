/**
 * 节点工具函数模块
 * 
 * 处理 PPTX 节点的各种操作，包括：
 * - 幻灯片节点处理
 * - 图表生成
 * - SmartArt 图表处理
 * - 节点索引和查询
 * 
 * @module utils/node
 */

import type { XmlNode, WarpObject, ParseSettings, SmartArtData, SmartArtNode } from '../core/types';
import { PPTXXmlUtils } from './xml';
import { PPTXStyleUtils } from './style';
import { PPTXTextUtils } from './text';
import { PPTXShapeUtils } from '../shape/shape';
import { genChart } from './chart';
import { SLIDE_FACTOR } from '../core/constants';

/**
 * 在 diagram 部件的解析结果中查找内嵌的绘图图元（p:drawing/p:spTree/p:sp）
 *
 * 部件根标签不固定：结构级部件为 dsdgm:dataModel / dgm:dataModel，
 * 缓存绘图部件为 dsp:drawing（读取时已重写为 p:drawing），
 * 且 readXmlFile 返回的对象最外层键即根标签，故用广度遍历定位而非写死路径。
 * @param {Object} root - 已解析的部件对象
 * @returns {Array|undefined} 图元节点数组
 */
function findDiagramShapeList(root: unknown) {
    const visited = new Set<unknown>();
    const queue: any[] = [root];
    while (queue.length) {
        const current = queue.shift();
        if (!current || typeof current !== 'object' || visited.has(current)) continue;
        visited.add(current);

        const drawing = current['p:drawing'];
        const tree = drawing && drawing['p:spTree'];
        if (tree) {
            const sp = tree['p:sp'];
            const cxn = tree['p:cxnSp'];
            const collected = [
                ...(sp ? (Array.isArray(sp) ? sp : [sp]) : []),
                ...(cxn ? (Array.isArray(cxn) ? cxn : [cxn]) : [])
            ];
            if (collected.length) return collected;
        }

        for (const key of Object.keys(current)) {
            if (key === 'attrs') continue;
            const child = current[key];
            if (child && typeof child === 'object') queue.push(child);
        }
    }
    return undefined;
}

/**
 * 解析兜底：当标准 drawing 与 data 内嵌绘图都缺失时，从 dataN.xml 的节点树（dgm:pt/dsdgm:pt +
 * dgm:cxn/dsdgm:cxn）做简单层级布局，保证不空白。仅用于第三方工具生成/旧版自产等缺失绘图信息的场景。
 * @param {Object} data - dataN.xml 解析对象（dgm:dataModel / dsdgm:dataModel）
 * @returns {string} 层级缩进的 HTML
 */
function buildDiagramHtmlFromData(data: any): string {
    if (!data) return '';
    const esc = (s: string) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const extractText = (p: any): string => {
        const ts = findAllNodes(p, 'a:t');
        for (const t of ts) { const v = (t as any).text ?? (t as any).attrs?.val; if (v) return String(v); }
        for (const key of ['dsdgm:str', 'dgm:str', 'str']) {
            const ss = findAllNodes(p, key);
            for (const s of ss) { const v = (s as any).attrs?.val; if (v) return String(v); }
        }
        return '';
    };
    const pts = [...findAllNodes(data, 'dgm:pt'), ...findAllNodes(data, 'dsdgm:pt')];
    const byId: Record<string, { id: string; text: string; children: string[]; parent: string | null }> = {};
    let rootId: string | null = null;
    for (const p of pts) {
        const id = p?.attrs?.modelId;
        if (!id) continue;
        byId[id] = { id, text: extractText(p), children: [], parent: null };
        if (p.attrs?.type === 'doc') rootId = id;
    }
    const cxns = [...findAllNodes(data, 'dgm:cxn'), ...findAllNodes(data, 'dsdgm:cxn')];
    for (const c of cxns) {
        const s = c?.attrs?.srcId, d = c?.attrs?.destId;
        if (s && d && byId[s] && byId[d]) { byId[s].children.push(d); byId[d].parent = s; }
    }
    const root = (rootId && byId[rootId]) ? byId[rootId]
        : (Object.values(byId).find(x => !x.parent) || null);
    if (!root) return '';
    const colors = ['#1CADE4', '#2E7D32', '#ED6C02', '#9C27B0', '#C62828', '#00796B'];
    const render = (n: { text: string; children: string[] }, depth: number): string => {
        const pad = 16 + depth * 30;
        const col = colors[depth % colors.length];
        let h = `<div style="margin:6px 0 6px ${pad}px;padding:8px 14px;background:${col};color:#fff;border-radius:6px;display:inline-block;font-size:16px;white-space:pre-wrap;">${esc(n.text)}</div><div style="clear:both;"></div>`;
        for (const c of n.children) h += render(byId[c], depth + 1);
        return h;
    };
    return `<div class="smartart-fallback" style="width:100%;box-sizing:border-box;padding:8px;">${render(root, 0)}</div>`;
}

/**
 * 生成 Diagram HTML
 * @param {Object} node - 节点
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源类型
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @param {Object} parentNode - 父节点（用于组合元素的坐标计算）
 * @returns {Promise<string>} 生成的HTML
 */
async function genDiagram(node: XmlNode | undefined, wrapObj: WarpObject, source: string, shapeType: string, settings: ParseSettings, parentNode: XmlNode | undefined) {
    if (!node) return '';
    const order = node.attrs?.order;
    const zip = wrapObj.zip;
    let xfrmNode = PPTXXmlUtils.getTextByPathList(node, ['p:xfrm']);
    const dgmRelIds = PPTXXmlUtils.getTextByPathList(node, ['a:graphic', 'a:graphicData', 'dgm:relIds', 'attrs']);
    if (!dgmRelIds) {
        console.warn('[genDiagram] dgm:relIds not found, skip diagram');
        return '';
    }
    const dgmClrFileId = dgmRelIds['r:cs'];
    const dgmDataFileId = dgmRelIds['r:dm'];
    const dgmLayoutFileId = dgmRelIds['r:lo'];
    const dgmQuickStyleFileId = dgmRelIds['r:qs'];

    const relTargetOf = (relId?: string) =>
        relId && wrapObj.slideResObj[relId] ? wrapObj.slideResObj[relId].target : undefined;
    const dgmClrFileName = relTargetOf(dgmClrFileId);
    const dgmDataFileName = relTargetOf(dgmDataFileId);
    const dgmLayoutFileName = relTargetOf(dgmLayoutFileId);
    const dgmQuickStyleFileName = relTargetOf(dgmQuickStyleFileId);
    if (!dgmClrFileName || !dgmDataFileName || !dgmLayoutFileName || !dgmQuickStyleFileName) {
        console.warn('[genDiagram] missing diagram part reference, skip diagram');
        return '';
    }

    const dgmClr = await PPTXXmlUtils.readXmlFile(zip, dgmClrFileName);
    const dgmData = await PPTXXmlUtils.readXmlFile(zip, dgmDataFileName);
    const dgmLayout = await PPTXXmlUtils.readXmlFile(zip, dgmLayoutFileName);
    const dgmQuickStyle = await PPTXXmlUtils.readXmlFile(zip, dgmQuickStyleFileName);

    // 优先用标准缓存绘图部件（Microsoft dsp:drawing，含完整形状/填充/文字，与 PowerPoint 对齐）；
    // 其次用数据部件内嵌的绘图（本生成器兜底）；两者皆无时降级为节点树文本布局
    const spArray = findDiagramShapeList(wrapObj.diagramContent) || findDiagramShapeList(dgmData);
    let result = '';

    if (spArray !== undefined) {
        const results = [];
        for (const dspShape of spArray) {
            if (dspShape && dspShape['p:nvCxnSpPr']) {
                results.push(processCxnSpNode(dspShape, node, wrapObj, 'diagramBg', shapeType, settings));
            } else {
                results.push(processSpNode(dspShape, node, wrapObj, 'diagramBg', shapeType));
            }
        }
        const resolvedResults = await Promise.all(results);
        result = resolvedResults.join('');
    } else {
        // 解析兜底：drawing 缺失（如第三方工具生成/旧版自产），从 dataN.xml 的节点树做简单层级布局
        result = buildDiagramHtmlFromData(dgmData);
    }

    // 处理组合缩放 - 当diagram在group-abs类型组合中时需要应用缩放
    let workingXfrmNode = xfrmNode;
    if (shapeType === 'group-abs' && wrapObj.currentGroupScale && xfrmNode) {
        const { scaleX, scaleY, childX, childY } = wrapObj.currentGroupScale;

        // 创建缩放后的xfrmNode
        workingXfrmNode = JSON.parse(JSON.stringify(xfrmNode));

        // 缩放尺寸
        if (xfrmNode['a:ext'] && xfrmNode['a:ext'].attrs) {
            const originalCx = parseInt(xfrmNode['a:ext'].attrs.cx);
            const originalCy = parseInt(xfrmNode['a:ext'].attrs.cy);
            workingXfrmNode['a:ext'].attrs.cx = Math.round(originalCx * scaleX);
            workingXfrmNode['a:ext'].attrs.cy = Math.round(originalCy * scaleY);
        }

        // 调整位置(相对于childX/childY)
        if (xfrmNode['a:off'] && xfrmNode['a:off'].attrs) {
            const originalOffX = parseInt(xfrmNode['a:off'].attrs.x);
            const originalOffY = parseInt(xfrmNode['a:off'].attrs.y);

            // 计算相对于childOff的偏移
            const relativeX = originalOffX - (childX / SLIDE_FACTOR);
            const relativeY = originalOffY - (childY / SLIDE_FACTOR);

            // 应用缩放
            workingXfrmNode['a:off'].attrs.x = Math.round(childX / SLIDE_FACTOR + relativeX * scaleX);
            workingXfrmNode['a:off'].attrs.y = Math.round(childY / SLIDE_FACTOR + relativeY * scaleY);
        }
    }

    const position = PPTXXmlUtils.getPosition(workingXfrmNode, parentNode, undefined, undefined, shapeType);
    const size = PPTXXmlUtils.getSize(workingXfrmNode, undefined, undefined);

    // 提取位置和尺寸信息
    let offX = 0, offY = 0, extCx = 0, extCy = 0;
    if (workingXfrmNode !== undefined) {
        if (workingXfrmNode['a:off'] && workingXfrmNode['a:off'].attrs) {
            offX = workingXfrmNode['a:off'].attrs.x || 0;
            offY = workingXfrmNode['a:off'].attrs.y || 0;
        }
        if (workingXfrmNode['a:ext'] && workingXfrmNode['a:ext'].attrs) {
            extCx = workingXfrmNode['a:ext'].attrs.cx || 0;
            extCy = workingXfrmNode['a:ext'].attrs.cy || 0;
        }
    }

    // 生成 data- 属性
    const dataAttrs = ` data-node-type="diagram" data-off-x="${offX}" data-off-y="${offY}" data-ext-cx="${extCx}" data-ext-cy="${extCy}"`;

    return `<div class='block diagram-content' style='${position}${size}'${dataAttrs}>${result}</div>`;
}

/**
 * 索引幻灯片节点
 * @param {Object} content - 幻灯片内容
 * @returns {Object} 包含idTable、idxTable和typeTable的对象
 */
function indexNodes(content: XmlNode | undefined) {
    const empty = () => ({ idTable: {}, idxTable: {}, typeTable: {} });
    if (!content) return empty();
    // 根节点与 cSld/spTree 可能带不同前缀或使用默认命名空间，按 localName 查找
    let spTreeNode: any;
    for (const key of Object.keys(content)) {
        const root = content[key];
        if (!root || typeof root !== 'object') continue;
        spTreeNode = PPTXXmlUtils.getChildByLocalName(PPTXXmlUtils.getChildByLocalName(root, 'cSld'), 'spTree');
        if (spTreeNode) break;
    }
    if (!spTreeNode || typeof spTreeNode !== 'object' || Array.isArray(spTreeNode)) return empty();

    const idTable: Record<string, string> = {};
    const idxTable: Record<string, XmlNode> = {};
    const typeTable: Record<string, XmlNode> = {};

    for (const key in spTreeNode) {
        if (key === 'p:nvGrpSpPr' || key === 'p:grpSpPr') {
            continue;
        }

        const targetNode = spTreeNode[key];

        if (Array.isArray(targetNode)) {
            for (const node of targetNode) {
                const nvSpPrNode = node?.['p:nvSpPr'];
                const id = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:cNvPr', 'attrs', 'id']);
                const idx = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:nvPr', 'p:ph', 'attrs', 'idx']);
                const type = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:nvPr', 'p:ph', 'attrs', 'type']);

                if (id !== undefined) idTable[id] = node;
                if (idx !== undefined) idxTable[idx] = node;
                if (type !== undefined) typeTable[type] = node;
            }
        } else {
            const nvSpPrNode = targetNode?.['p:nvSpPr'];
            const id = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:cNvPr', 'attrs', 'id']);
            const idx = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:nvPr', 'p:ph', 'attrs', 'idx']);
            const type = PPTXXmlUtils.getTextByPathList(nvSpPrNode, ['p:nvPr', 'p:ph', 'attrs', 'type']);

            if (id !== undefined) idTable[id] = targetNode;
            if (idx !== undefined) idxTable[idx] = targetNode;
            if (type !== undefined) typeTable[type] = targetNode;
        }
    }

    return { idTable, idxTable, typeTable };
}

/**
 * 辅助函数：将对象属性转换为 data- 属性字符串
 * @param {Object} obj - 要转换的对象
 * @param {string} prefix - data- 属性前缀（可选）
 * @returns {string} data- 属性字符串
 */
function objectToDataAttributes(obj: Record<string, unknown>, prefix = '') {
    if (!obj || typeof obj !== 'object') {
        return '';
    }
    
    let result = '';
    for (const key in obj) {
        if (obj.hasOwnProperty(key)) {
            const value = obj[key];
            const dataKey = prefix ? `${prefix}-${key}` : key;
            
            if (typeof value === 'object' && value !== null && !Array.isArray(value)) {
                // 递归处理嵌套对象
                result += objectToDataAttributes(value as Record<string, unknown>, dataKey);
            } else if (typeof value === 'string' || typeof value === 'number') {
                // 对数值类型进行四舍五入保留2位小数
                let attrValue;
                if (typeof value === 'number') {
                    attrValue = Math.round(value * 100) / 100;
                } else {
                    attrValue = value;
                }
                // 转换为 data- 属性
                const escapedValue = String(attrValue).replace(/'/g, '&#39;').replace(/"/g, '&quot;');
                result += ` data-${dataKey}="${escapedValue}"`;
            }
            // 忽略 undefined, null, Array 等
        }
    }
    
    return result;
}

/**
 * 处理组形状节点
 * @param {Object} node - 组形状节点
 * @param {Object} parentNode - 父节点
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 生成的HTML
 */
async function processGroupSpNode(node: XmlNode | undefined, parentNode: XmlNode | undefined, wrapObj: WarpObject, source: string, settings: ParseSettings) {
    if (!node) return '';
    const xfrmNode = PPTXXmlUtils.getTextByPathList(node, ['p:grpSpPr', 'a:xfrm']);

    let groupStyle = '';
    let shapeType = 'group';
    let top, left, width, height;
    let rotate = 0;

    // 初始化所有变量，避免未定义错误
    let x = 0, y = 0, cx = 0, cy = 0;
    let childX = 0, childY = 0, childCx = 0, childCy = 0;

    // a:off/a:ext/a:chOff/a:chExt 均为可选元素，缺失时按 0 处理，避免整个组合解析失败
    const toPx = (value: unknown, fallback = 0) => {
        const n = Math.round(parseInt(String(value)) * SLIDE_FACTOR * 100) / 100;
        return isNaN(n) ? fallback : n;
    };

    if (xfrmNode !== undefined) {
        const offAttrs = xfrmNode['a:off']?.attrs ?? {};
        x = toPx(offAttrs.x);
        y = toPx(offAttrs.y);

        // 计算相对位置（对于嵌套组合）
        let parentChOffX = 0, parentChOffY = 0;
        if (parentNode !== undefined) {
            const parentGrpXfrmNode = PPTXXmlUtils.getTextByPathList(parentNode, ['p:grpSpPr', 'a:xfrm']);
            const parentChOff = parentGrpXfrmNode?.['a:chOff']?.attrs;
            if (parentChOff !== undefined) {
                parentChOffX = toPx(parentChOff.x);
                parentChOffY = toPx(parentChOff.y);
            }
        }

        // 根据ECMA-376标准，a:chOff和a:chExt是可选元素
        // 当不存在时，应该使用父元素的对应值作为默认值

        const chOffAttrs = xfrmNode['a:chOff']?.attrs;
        if (chOffAttrs !== undefined) {
            childX = toPx(chOffAttrs.x, x);
            childY = toPx(chOffAttrs.y, y);
        } else {
            // 当a:chOff不存在时，使用a:off的值作为默认值
            childX = x;
            childY = y;
        }

        // 对于嵌套组合，计算相对位置
        if (parentChOffX > 0 || parentChOffY > 0) {
            // 调整 childX/childY 为相对于父组的坐标
            childX = childX - parentChOffX;
            childY = childY - parentChOffY;
            // 调整 off 为相对于父组的坐标（用于设置 top/left）
            x = x - parentChOffX;
            y = y - parentChOffY;
        }

        const extAttrs = xfrmNode['a:ext']?.attrs ?? {};
        cx = toPx(extAttrs.cx);
        cy = toPx(extAttrs.cy);

        const chExtAttrs = xfrmNode['a:chExt']?.attrs;
        if (chExtAttrs !== undefined) {
            childCx = toPx(chExtAttrs.cx, cx);
            childCy = toPx(chExtAttrs.cy, cy);
        } else {
            // 当a:chExt不存在时，使用a:ext的值作为默认值
            childCx = cx;
            childCy = cy;
        }

        rotate = parseInt(xfrmNode.attrs?.rot) || 0;
        let rotationStyle = '';

        // 组合容器的位置和尺寸计算
        // 根据PPTX规范：
        // - off/ext: 组合在幻灯片上的位置和裁剪区域
        // - chOff/chExt: 子元素的坐标系原点和范围
        //
        // 策略：
        // - 当子元素不超出ext时，使用off/ext作为容器
        // - 当子元素超出ext时，子元素需要按比例缩放以适应容器
        if (childCx > cx || childCy > cy) {
            // 子元素超出ext边界，PPT会缩放子元素以适应容器
            // 计算缩放比例
            const scaleX = childCx > 0 ? cx / childCx : 1;
            const scaleY = childCy > 0 ? cy / childCy : 1;

            // 存储缩放比例供子元素使用
            wrapObj.currentGroupScale = { scaleX, scaleY, childX, childY };

            // 使用off/ext作为容器尺寸
            top = y;
            left = x;
            width = cx;
            height = cy;

            // 标记子元素需要使用绝对定位和缩放
            shapeType = 'group-abs';
        } else {
            // 子元素在ext边界内，使用off/ext
            wrapObj.currentGroupScale = null;
            top = y;
            left = x;
            width = cx;
            height = cy;
        }

        if (!isNaN(rotate)) {
            const degrees = PPTXXmlUtils.angleToDegrees(rotate);
            rotationStyle = `transform: rotate(${degrees}deg); transform-origin: center;`;
            if (degrees !== 0) {
                shapeType = 'group-rotate';
            }
        }

        if (rotationStyle) groupStyle += rotationStyle;
    }

    if (top !== undefined) groupStyle += `top: ${top}px;`;
    if (left !== undefined) groupStyle += `left: ${left}px;`;
    if (width !== undefined) groupStyle += `width: ${width}px;`;
    if (height !== undefined) groupStyle += `height: ${height}px;`;

    const order = node.attrs?.order;
    // 生成 data- 属性
    const dataAttrs = objectToDataAttributes({
        'node-id': PPTXXmlUtils.getTextByPathList(node, ['p:nvGrpSpPr', 'p:cNvPr', 'attrs', 'id']),
        'node-name': PPTXXmlUtils.getTextByPathList(node, ['p:nvGrpSpPr', 'p:cNvPr', 'attrs', 'name']),
        'off-x': x,
        'off-y': y,
        'ext-cx': cx,
        'ext-cy': cy,
        'ch-off-x': childX,
        'ch-off-y': childY,
        'ch-ext-cx': childCx,
        'ch-ext-cy': childCy,
        'shape-type': shapeType,
        'rotate': rotate
    });
    
    let result = `<div class='block group' style='z-index: ${order};${groupStyle}'${dataAttrs}>`;

    // 保存之前的缩放信息(处理嵌套组合)
    const previousGroupScale = wrapObj.currentGroupScale;

    // Process all child nodes
    for (const nodeKey in node) {
        if (Array.isArray(node[nodeKey])) {
            for (const childNode of node[nodeKey]) {
                result += await processNodesInSlide(nodeKey, childNode, node, wrapObj, source, shapeType, settings, node);
            }
        } else {
            result += await processNodesInSlide(nodeKey, node[nodeKey], node, wrapObj, source, shapeType, settings, node);
        }
    }

    // 清除当前组合的缩放信息,恢复之前的缩放信息
    wrapObj.currentGroupScale = previousGroupScale;

    result += '</div>';
    return result;
}

/**
 * 应用组合缩放到元素的xfrm节点
 * @param {Object} xfrmNode - 元素的xfrm节点
 * @param {string} shapeType - 形状类型
 * @param {Object} wrapObj - 包装对象
 * @returns {Object|null} 缩放后的xfrm节点,如果不需要缩放则返回null
 */
function applyGroupScale(xfrmNode: XmlNode | undefined, shapeType: string, wrapObj: WarpObject) {
    if (shapeType !== 'group-abs' || !wrapObj.currentGroupScale || !xfrmNode) {
        return null;
    }

    const { scaleX, scaleY, childX, childY } = wrapObj.currentGroupScale;

    // 创建缩放后的xfrmNode
    const scaledXfrmNode = JSON.parse(JSON.stringify(xfrmNode));

    // 缩放尺寸
    if (xfrmNode['a:ext'] && xfrmNode['a:ext'].attrs) {
        const originalCx = parseInt(xfrmNode['a:ext'].attrs.cx);
        const originalCy = parseInt(xfrmNode['a:ext'].attrs.cy);
        scaledXfrmNode['a:ext'].attrs.cx = Math.round(originalCx * scaleX);
        scaledXfrmNode['a:ext'].attrs.cy = Math.round(originalCy * scaleY);
    }

    // 调整位置(相对于childX/childY)
    if (xfrmNode['a:off'] && xfrmNode['a:off'].attrs) {
        const originalOffX = parseInt(xfrmNode['a:off'].attrs.x);
        const originalOffY = parseInt(xfrmNode['a:off'].attrs.y);

        // 计算相对于childOff的偏移
        const childXEmu = childX / SLIDE_FACTOR;
        const childYEmu = childY / SLIDE_FACTOR;
        const relativeX = originalOffX - childXEmu;
        const relativeY = originalOffY - childYEmu;

        // 应用缩放
        scaledXfrmNode['a:off'].attrs.x = Math.round(childXEmu + relativeX * scaleX);
        scaledXfrmNode['a:off'].attrs.y = Math.round(childYEmu + relativeY * scaleY);
    }

    return scaledXfrmNode;
}

/**
 * 处理幻灯片中的节点
 * @param {string} nodeKey - 节点键
 * @param {Object} nodeValue - 节点值
 * @param {Object} nodes - 节点集合
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @param {Object} parentNode - 父节点
 * @returns {Promise<string>} 生成的HTML
 */
/**
 * OOXML 元素级隐藏（p:cNvPr@hidden）。隐藏形状保留在包内，但放映/预览不应显示。
 * 各形状类型的非可视容器键不同，且 xsd:boolean 允许 1 / true / on 三种写法。
 * 注意：只作用于 slide 内容树，母版/版式装饰形状不受此标记影响。
 */
function isHiddenShapeNode(node: XmlNode | undefined): boolean {
    if (!node) return false;
    for (const nvKey of ['p:nvSpPr', 'p:nvPicPr', 'p:nvCxnSpPr', 'p:nvGraphicFramePr', 'p:nvGrpSpPr']) {
        const nv = (node as any)[nvKey];
        const cNvPr = nv && nv['p:cNvPr'];
        const one = Array.isArray(cNvPr) ? cNvPr[0] : cNvPr;
        const raw = one && one.attrs && one.attrs.hidden;
        if (raw == null) continue;
        const v = String(raw).toLowerCase();
        if (v === '1' || v === 'true' || v === 'on') return true;
    }
    return false;
}

async function processNodesInSlide(nodeKey: string, nodeValue: XmlNode, nodes: XmlNode, wrapObj: WarpObject, source: string, shapeType: string, settings: ParseSettings, parentNode?: XmlNode | undefined) {
    // 隐藏元素不渲染（PowerPoint 语义：形状仍在包内，但放映/预览不显示）。
    // 放在统一入口，幻灯片顶层与组合内递归子节点都能覆盖。
    if (isHiddenShapeNode(nodeValue)) return '';
    switch (nodeKey) {
        case 'p:sp':    // Shape, Text
            return await processSpNode(nodeValue, parentNode, wrapObj, source, shapeType, settings);
        case 'p:cxnSp':    // Shape, Text (with connection)
            return await processCxnSpNode(nodeValue, parentNode, wrapObj, source, shapeType, settings);
        case 'p:pic':    // Picture
            return await processPicNode(nodeValue, parentNode, wrapObj, source, shapeType, settings);
        case 'p:graphicFrame':    // Chart, Diagram, Table
            return await processGraphicFrameNode(nodeValue, parentNode, wrapObj, source, shapeType, settings);
        case 'p:grpSp':
            return await processGroupSpNode(nodeValue, parentNode, wrapObj, source, settings!);
        case 'mc:AlternateContent': // Equations and formulas as Image
            const mcFallbackNode = PPTXXmlUtils.getTextByPathList(nodeValue, ['mc:Fallback']);
            return await processGroupSpNode(mcFallbackNode, parentNode, wrapObj, source, settings!);
        default:
            return '';
    }
}

/**
 * 处理形状节点
 * @param {Object} node - 形状节点
 * @param {Object} parentNode - 父节点
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 生成的HTML
 */
async function processSpNode(node: XmlNode | undefined, parentNode: XmlNode | undefined, wrapObj: WarpObject, source: string, shapeType: string, settings?: ParseSettings) {
    const id = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:cNvPr', 'attrs', 'id']);
    const name = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:cNvPr', 'attrs', 'name']);
    let idx = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'idx']);
    let type = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'type']);
    const order = PPTXXmlUtils.getTextByPathList(node, ['attrs', 'order']);

    let isUserDrawnBg;
    if (source === 'slideLayoutBg' || source === 'slideMasterBg') {
        const userDrawn = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:nvPr', 'attrs', 'userDrawn']);
        isUserDrawnBg = userDrawn === '1';
    }

    let slideLayoutSpNode;
    let slideMasterSpNode;

    if (idx !== undefined) {
        slideLayoutSpNode = wrapObj.slideLayoutTables?.idxTable?.[idx];
        if (type !== undefined) {
            slideMasterSpNode = wrapObj.slideMasterTables?.typeTable?.[type];
        } else {
            slideMasterSpNode = wrapObj.slideMasterTables?.idxTable?.[idx];
        }
    } else if (type !== undefined) {
        slideLayoutSpNode = wrapObj.slideLayoutTables?.typeTable?.[type];
        slideMasterSpNode = wrapObj.slideMasterTables?.typeTable?.[type];
    }

    if (type === undefined) {
        const txBoxVal = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:cNvSpPr', 'attrs', 'txBox']);
        if (txBoxVal === '1') {
            type = 'textBox';
        }
    }

    if (type === undefined) {
        type = PPTXXmlUtils.getTextByPathList(slideLayoutSpNode, ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'type']);
        if (type === undefined) {
            type = source === 'diagramBg' ? 'diagram' : 'obj';
        }
    }

    const result = await PPTXShapeUtils.genShape(node, parentNode, slideLayoutSpNode, slideMasterSpNode, id, name, idx, type, order, wrapObj, isUserDrawnBg, shapeType, source, settings!);
    return result;
}

/**
 * 处理连接形状节点
 * @param {Object} node - 连接形状节点
 * @param {Object} parentNode - 父节点
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 生成的HTML
 */
async function processCxnSpNode(node: XmlNode | undefined, parentNode: XmlNode | undefined, wrapObj: WarpObject, source: string, shapeType: string, settings: ParseSettings) {
    if (!node) return '';
    const cNvPrAttrs = PPTXXmlUtils.getTextByPathList(node, ['p:nvCxnSpPr', 'p:cNvPr', 'attrs']) ?? {};
    const phAttrs = PPTXXmlUtils.getTextByPathList(node, ['p:nvCxnSpPr', 'p:nvPr', 'p:ph', 'attrs']) ?? {};
    const id = cNvPrAttrs.id;
    const name = cNvPrAttrs.name;
    const idx = phAttrs.idx;
    const type = phAttrs.type;
    const order = node.attrs?.order;

    return await PPTXShapeUtils.genShape(node, parentNode, undefined, undefined, id, name, idx, type, order, wrapObj, undefined, shapeType, source, settings!);
}

/**
 * 读取图片裁剪区域（a:blipFill/a:srcRect，WPS 也可能写在 a:stretch/a:fillRect）。
 * l/t/r/b 是各边裁掉的比例（千分比 → 0~1），全为 0 视为不裁剪。
 */
function getPicSrcRect(node: XmlNode | undefined): { l: number; t: number; r: number; b: number } | undefined {
    const rectNode = PPTXXmlUtils.getTextByPathList(node, ['p:blipFill', 'a:srcRect'])
        || PPTXXmlUtils.getTextByPathList(node, ['p:blipFill', 'a:stretch', 'a:fillRect']);
    const attrs = rectNode && rectNode.attrs;
    if (attrs === undefined) return undefined;
    const toRatio = (v: any) => {
        const n = parseInt(v);
        return (v === undefined || v === '' || isNaN(n)) ? 0 : n / 100000;
    };
    const rect = { l: toRatio(attrs.l), t: toRatio(attrs.t), r: toRatio(attrs.r), b: toRatio(attrs.b) };
    if (!rect.l && !rect.t && !rect.r && !rect.b) return undefined;
    return rect;
}

/**
 * 读取图片效果：a:lum（bright/contrast，千分比）→ CSS filter，a:alphaModFix（amt）→ CSS opacity。
 * 两者都是 a:blip 的子节点，此前渲染端完全忽略，导致亮度/对比度/透明度不生效。
 */
function getPicEffectStyle(node: XmlNode | undefined): string {
    const blip = PPTXXmlUtils.getTextByPathList(node, ['p:blipFill', 'a:blip']);
    if (blip === undefined) return '';
    let style = '';
    const lum = PPTXXmlUtils.getTextByPathList(blip, ['a:lum', 'attrs']);
    if (lum !== undefined) {
        const filters: string[] = [];
        const bright = parseInt(lum.bright);
        const contrast = parseInt(lum.contrast);
        // CSS 以 100% 为基准，0 为原图；bright/contrast 是千分比偏移量
        if (!isNaN(bright) && bright !== 0) filters.push(`brightness(${Math.max(0, 100 + bright / 1000)}%)`);
        if (!isNaN(contrast) && contrast !== 0) filters.push(`contrast(${Math.max(0, 100 + contrast / 1000)}%)`);
        if (filters.length > 0) style += `filter: ${filters.join(' ')};`;
    }
    const alpha = PPTXXmlUtils.getTextByPathList(blip, ['a:alphaModFix', 'attrs']);
    if (alpha !== undefined) {
        const amt = parseInt(alpha.amt);
        if (!isNaN(amt) && amt < 100000) style += `opacity: ${Math.max(0, amt / 100000)};`;
    }
    return style;
}

/**
 * 处理图片节点
 * @param {Object} node - 图片节点
 * @param {Object} parentNode - 父节点（用于组合元素的坐标计算）
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 生成的HTML
 */
async function processPicNode(node: XmlNode | undefined, parentNode: XmlNode | undefined, wrapObj: WarpObject, source: string, shapeType: string, settings: ParseSettings) {
    if (!node) return '';
    const order = node.attrs?.order;
    const rid = node['p:blipFill']['a:blip'].attrs['r:embed'];
    // 图片裁剪（a:srcRect）与效果（a:lum / a:alphaModFix）
    const picSrcRect = getPicSrcRect(node);
    const picEffectStyle = getPicEffectStyle(node);
    
    let resObj;
    if (source === 'slideMasterBg') {
        resObj = wrapObj.masterResObj;
    } else if (source === 'slideLayoutBg') {
        resObj = wrapObj.layoutResObj;
    } else {
        resObj = wrapObj.slideResObj;
    }
    
    // 如果 resObj 不存在，尝试使用 slideResObj 作为备用
    if (resObj === undefined) {
        resObj = wrapObj.slideResObj;
    }
    
    // 如果仍然为 undefined，返回空字符串
    if (resObj === undefined) {
        return '';
    }
    
    const imgName = resObj[rid]?.target;

    if (imgName === undefined) {
        return '';
    }

    const imgFileExt = PPTXXmlUtils.extractFileExtension(imgName).toLowerCase();
    const zip = wrapObj.zip;
    
    // 确定上下文类型用于路径解析
    let context = 'slide';
    if (source === 'slideMasterBg') {
        context = 'master';
    } else if (source === 'slideLayoutBg') {
        context = 'layout';
    }
    
    // 使用改进的媒体文件查找方法
    const imgFile = PPTXXmlUtils.findMediaFile(zip, imgName, context, '');
    if (imgFile === null) {
        return '';
    }
    
    const imgArrayBuffer = await imgFile.async("arraybuffer");
    let xfrmNode = node['p:spPr']?.['a:xfrm'];
    
    if (xfrmNode === undefined) {
        const idx = PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:nvPr', 'p:ph', 'attrs', 'idx']);
        if (idx !== undefined) {
            xfrmNode = PPTXXmlUtils.getTextByPathList(wrapObj.slideLayoutTables, ['idxTable', idx, 'p:spPr', 'a:xfrm']);
        }
    }

    // 计算旋转角度
    let rotate = 0;
    const rotateNode = PPTXXmlUtils.getTextByPathList(node, ['p:spPr', 'a:xfrm', 'attrs', 'rot']);
    if (rotateNode !== undefined) {
        rotate = PPTXXmlUtils.angleToDegrees(rotateNode);
    }

    // 处理视频
    let mediaSupportFlag = false;
    let mediaPicFlag = false;
    let isVideoLink = false;
    let videoBlob, videoFile;
    
    const vdoNode = PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:nvPr', 'a:videoFile']);
    const mediaProcess = settings.mediaProcess;
    
    if (vdoNode !== undefined && mediaProcess) {
        const vdoRid = vdoNode.attrs['r:link'];
        videoFile = resObj[vdoRid].target;
        const checkIfLink = PPTXXmlUtils.IsVideoLink(videoFile);
        
        if (checkIfLink) {
            // 使用新的URL转换函数将视频链接转换为embed格式
            videoFile = PPTXXmlUtils.convertVideoToEmbed(videoFile);
            videoFile = PPTXXmlUtils.escapeHtml(videoFile);
            isVideoLink = true;
            mediaSupportFlag = true;
            mediaPicFlag = true;
        } else {
            const vdoFileExt = PPTXXmlUtils.extractFileExtension(videoFile).toLowerCase();
            if (['mp4', 'webm', 'ogg'].includes(vdoFileExt)) {
                const vdoFileObj = PPTXXmlUtils.findMediaFile(zip, videoFile, context, '');
                if (vdoFileObj !== null) {
                    const uInt8Array = await vdoFileObj.async("arraybuffer");
                    const vdoMimeType = PPTXXmlUtils.getMimeType(vdoFileExt);
                    const blob = new Blob([uInt8Array], { type: vdoMimeType });
                    videoBlob = URL.createObjectURL(blob);
                    mediaSupportFlag = true;
                    mediaPicFlag = true;
                }
            }
        }
    }

    // 处理音频
    let audioBlob;
    
    const audioNode = PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:nvPr', 'a:audioFile']);
    
    if (audioNode !== undefined && mediaProcess) {
        const audioRid = audioNode.attrs['r:link'];
        const audioFile = resObj[audioRid].target;
        const audioFileExt = PPTXXmlUtils.extractFileExtension(audioFile).toLowerCase();
        
        if (['mp3', 'wav', 'ogg'].includes(audioFileExt)) {
            const audioFileObj = PPTXXmlUtils.findMediaFile(zip, audioFile, context, '');
            if (audioFileObj !== null) {
                const uInt8ArrayAudio = await audioFileObj.async("arraybuffer");
                const blobAudio = new Blob([uInt8ArrayAudio]);
                audioBlob = URL.createObjectURL(blobAudio);

                mediaSupportFlag = true;
                mediaPicFlag = true;
            }
        }
    }

    const mimeType = PPTXXmlUtils.getMimeType(imgFileExt);

    // 检查是否需要应用组合缩放
    let scaledXfrmNode = null;
    if (shapeType === 'group-abs' && wrapObj.currentGroupScale) {
        const { scaleX, scaleY, childX, childY } = wrapObj.currentGroupScale;

        // 创建缩放后的xfrmNode
        if (xfrmNode !== undefined) {
            scaledXfrmNode = JSON.parse(JSON.stringify(xfrmNode)); // 深拷贝

            // 缩放尺寸
            if (xfrmNode['a:ext'] && xfrmNode['a:ext'].attrs) {
                const originalCx = parseInt(xfrmNode['a:ext'].attrs.cx);
                const originalCy = parseInt(xfrmNode['a:ext'].attrs.cy);
                scaledXfrmNode['a:ext'].attrs.cx = Math.round(originalCx * scaleX);
                scaledXfrmNode['a:ext'].attrs.cy = Math.round(originalCy * scaleY);
            }

            // 调整位置(相对于childX/childY)
            if (xfrmNode['a:off'] && xfrmNode['a:off'].attrs) {
                const originalOffX = parseInt(xfrmNode['a:off'].attrs.x);
                const originalOffY = parseInt(xfrmNode['a:off'].attrs.y);

                // 计算相对于childOff的偏移
                const relativeX = originalOffX - (childX / SLIDE_FACTOR);
                const relativeY = originalOffY - (childY / SLIDE_FACTOR);

                // 应用缩放
                scaledXfrmNode['a:off'].attrs.x = Math.round(childX / SLIDE_FACTOR + relativeX * scaleX);
                scaledXfrmNode['a:off'].attrs.y = Math.round(childY / SLIDE_FACTOR + relativeY * scaleY);
            }
        }
    }

    const position = PPTXXmlUtils.getPosition(scaledXfrmNode || xfrmNode, parentNode, undefined, undefined, shapeType);
    const size = PPTXXmlUtils.getSize(scaledXfrmNode || xfrmNode, undefined, undefined);

    // 提取图片位置信息
    let imgOffX = 0, imgOffY = 0, imgExtCx = 0, imgExtCy = 0;
    if (xfrmNode !== undefined) {
        if (xfrmNode['a:off'] && xfrmNode['a:off'].attrs) {
            imgOffX = parseInt(xfrmNode['a:off'].attrs.x) * SLIDE_FACTOR;
            imgOffY = parseInt(xfrmNode['a:off'].attrs.y) * SLIDE_FACTOR;
        }
        if (xfrmNode['a:ext'] && xfrmNode['a:ext'].attrs) {
            imgExtCx = parseInt(xfrmNode['a:ext'].attrs.cx) * SLIDE_FACTOR;
            imgExtCy = parseInt(xfrmNode['a:ext'].attrs.cy) * SLIDE_FACTOR;
        }
    }

    // 生成 data- 属性
    const dataAttrs = objectToDataAttributes({
        'node-id': PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:cNvPr', 'attrs', 'id']),
        'node-name': PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:cNvPr', 'attrs', 'name']),
        'node-descr': PPTXXmlUtils.getTextByPathList(node, ['p:nvPicPr', 'p:cNvPr', 'attrs', 'descr']),
        'off-x': imgOffX,
        'off-y': imgOffY,
        'ext-cx': imgExtCx,
        'ext-cy': imgExtCy,
        'shape-type': shapeType,
        'rotate': rotate,
        'is-video': (vdoNode !== undefined) ? 'true' : 'false',
        'is-audio': (audioNode !== undefined) ? 'true' : 'false',
        'is-gif': (mimeType === 'image/gif') ? 'true' : 'false'
    });

    // 裁剪时容器需裁剪溢出内容（img 会被放大并负向偏移来呈现裁剪窗口）
    const clipStyle = picSrcRect ? ' overflow: hidden;' : '';
    let result = `<div class='block content' style='${position}${size} z-index: ${order};transform: rotate(${rotate}deg);${clipStyle}'${dataAttrs}>`;
    
    if ((vdoNode === undefined && audioNode === undefined) || !mediaProcess || !mediaSupportFlag) {
        const base64Data = PPTXXmlUtils.base64ArrayBuffer(imgArrayBuffer);
        // 检测GIF格式，添加autoplay支持（GIF自动播放是浏览器默认行为）
        const gifAttrs = (mimeType === 'image/gif') ? 'autoplay loop muted playsinline' : '';
        // 裁剪：img 放大 1/(1-l-r) 倍并按裁剪起点负向偏移，配合容器 overflow:hidden 得到裁剪窗口。
        // 偏移量按“容器宽度的百分比”计，故为 l/(1-l-r)。
        let imgGeomStyle = 'width: 100%; height: 100%;';
        if (picSrcRect) {
            const cropW = Math.max(0.01, 1 - picSrcRect.l - picSrcRect.r);
            const cropH = Math.max(0.01, 1 - picSrcRect.t - picSrcRect.b);
            imgGeomStyle = `position: absolute; left: ${(-picSrcRect.l / cropW * 100).toFixed(4)}%;`
                + ` top: ${(-picSrcRect.t / cropH * 100).toFixed(4)}%;`
                + ` width: ${(100 / cropW).toFixed(4)}%; height: ${(100 / cropH).toFixed(4)}%; max-width: none;`;
        }
        result += `<img src='data:${mimeType};base64,${base64Data}' style='${imgGeomStyle}${picEffectStyle}' ${gifAttrs}/>`;
    } else if ((vdoNode !== undefined || audioNode !== undefined) && mediaProcess && mediaSupportFlag) {
        if (vdoNode !== undefined && !isVideoLink) {
            // 不再硬编码 muted：静音会让用户无法开启声音，且每次重渲染都会重置静音状态。
            // 需要保持旧的“静音自动播放”行为时，传入 mediaMuted: true。
            const mutedAttr = settings.mediaMuted ? ' muted' : '';
            // 标准（PowerPoint）静态渲染：显示 p:pic blipFill 的封面图（poster），
            // 不自动播放（与编辑器一致）；保留 controls 供用户手动播放。
            const posterData = `data:${mimeType};base64,${PPTXXmlUtils.base64ArrayBuffer(imgArrayBuffer)}`;
            result += `<video src='${videoBlob}' poster='${posterData}'${mutedAttr} controls style='width: 100%; height: 100%'>Your browser does not support the video tag.</video>`;
        } else if (vdoNode !== undefined && isVideoLink) {
            // 使用iframe嵌入视频，支持YouTube/Vimeo等
            // 添加allowfullscreen支持，并设置合适的sandbox权限
            const iframeAttrs = 'allowfullscreen allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture" loading="lazy"';
            result += `<iframe src='${videoFile}' ${iframeAttrs} style='width: 100%; height: 100%; border: none;'></iframe>`;
        }
        if (audioNode !== undefined) {
            result += `<audio id="audio_player" controls><source src="${audioBlob}"></audio>`;
        }
    }
    
    if (!mediaSupportFlag && mediaPicFlag) {
        result += `<span style='color:red;font-size:40px;position: absolute;'>This media file Not supported by HTML5</span>`;
    }
    
    result += '</div>';
    return result;
}

/**
 * 处理图形框架节点
 * @param {Object} node - 图形框架节点
 * @param {Object} wrapObj - 包装对象
 * @param {string} source - 源
 * @param {string} shapeType - 形状类型
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 生成的HTML
 */
async function processGraphicFrameNode(node: XmlNode | undefined, parentNode: XmlNode | undefined, wrapObj: WarpObject, source: string, shapeType: string, settings: ParseSettings) {
    const graphicTypeUri = PPTXXmlUtils.getTextByPathList(node, ['a:graphic', 'a:graphicData', 'attrs', 'uri']);

    switch (graphicTypeUri) {
        case 'http://schemas.openxmlformats.org/drawingml/2006/table':
            return await PPTXTextUtils.genTable(node!, wrapObj, shapeType);
        case 'http://schemas.openxmlformats.org/drawingml/2006/chart':
            return await genChart(node, wrapObj, parentNode);
        case 'http://schemas.openxmlformats.org/drawingml/2006/diagram':
            return await genDiagram(node, wrapObj, source, shapeType, settings, parentNode);
        case 'http://schemas.openxmlformats.org/presentationml/2006/ole':
            let oleObjNode = PPTXXmlUtils.getTextByPathList(node, ['a:graphic', 'a:graphicData', 'mc:AlternateContent', 'mc:Fallback', 'p:oleObj']);
            if (oleObjNode === undefined) {
                oleObjNode = PPTXXmlUtils.getTextByPathList(node, ['a:graphic', 'a:graphicData', 'p:oleObj']);
            }
            if (oleObjNode !== undefined) {
                return await processGroupSpNode(oleObjNode, undefined, wrapObj, source, settings!);
            }
            return '';
        default:
            return '';
    }
}

/**
 * 处理形状属性节点
 * @param {Object} node - 形状属性节点
 * @param {Object} wrapObj - 包装对象
 */
function processSpPrNode(node: XmlNode | undefined, wrapObj: WarpObject) {
    // TODO: Implement shape properties processing
}

/**
 * 获取幻灯片背景
 * @param {Object} wrapObj - 包装对象
 * @param {Object} slideSize - 幻灯片尺寸
 * @param {number} index - 幻灯片索引
 * @param {Object} settings - 设置对象
 * @returns {Promise<string>} 背景HTML
 */
async function getBackground(wrapObj: WarpObject, slideSize: { width: number; height: number }, index: number, settings: ParseSettings) {
    const { slideContent, slideLayoutContent, slideMasterContent } = wrapObj;

    const nodesSldLayout = PPTXXmlUtils.getTextByPathList(slideLayoutContent, ['p:sldLayout', 'p:cSld', 'p:spTree']);
    const nodesSldMaster = PPTXXmlUtils.getTextByPathList(slideMasterContent, ['p:sldMaster', 'p:cSld', 'p:spTree']);
    const showMasterSp = PPTXXmlUtils.getTextByPathList(slideLayoutContent, ['p:sldLayout', 'attrs', 'showMasterSp']);
    
    const bgColor = await PPTXStyleUtils.getSlideBackgroundFill(wrapObj, index);
    let result = `<div class='slide-background-${index}' style='width:${slideSize.width}px; height:${slideSize.height}px;${bgColor}'>`;

    if (nodesSldLayout !== undefined) {
        for (const nodeKey in nodesSldLayout) {
            if (Array.isArray(nodesSldLayout[nodeKey])) {
                for (const node of nodesSldLayout[nodeKey]) {
                    const phType = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'type']);
                    if (phType !== 'pic') {
                        result += await processNodesInSlide(nodeKey, node, nodesSldLayout, wrapObj, 'slideLayoutBg', 'group', settings, undefined);
                    }
                }
            } else {
                const phType = PPTXXmlUtils.getTextByPathList(nodesSldLayout[nodeKey], ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'type']);
                if (phType !== 'pic') {
                    result += await processNodesInSlide(nodeKey, nodesSldLayout[nodeKey], nodesSldLayout, wrapObj, 'slideLayoutBg', 'group', settings, undefined);
                }
            }
        }
    }
    
    if (nodesSldMaster !== undefined && (showMasterSp === '1' || showMasterSp === undefined)) {
        for (const nodeKey in nodesSldMaster) {
            if (Array.isArray(nodesSldMaster[nodeKey])) {
                for (const node of nodesSldMaster[nodeKey]) {
                    const phType = PPTXXmlUtils.getTextByPathList(node, ['p:nvSpPr', 'p:nvPr', 'p:ph', 'attrs', 'type']);
                    result += await processNodesInSlide(nodeKey, node, nodesSldMaster, wrapObj, 'slideMasterBg', 'group', settings, undefined);
                }
            } else {
                result += await processNodesInSlide(nodeKey, nodesSldMaster[nodeKey], nodesSldMaster, wrapObj, 'slideMasterBg', 'group', settings, undefined);
            }
        }
    }
    
    return result;
}

// 创建兼容的 PPTXNodeUtils 对象
const PPTXNodeUtils = {
    indexNodes,
    processGroupSpNode,
    processNodesInSlide,
    processSpNode,
    processCxnSpNode,
    processPicNode,
    processGraphicFrameNode,
    processSpPrNode,
    getBackground,
    genDiagram
};

/**
 * 渲染SmartArt图表
 * @param {Object} smartArtData - SmartArt数据对象
 * @param {Object} xfrmNode - 变换节点
 * @param {number} order - 顺序
 * @param {Object} wrapObj - 包装对象
 * @param {string} shapeType - 形状类型
 * @returns {string} HTML内容
 */
function renderSmartArt(smartArtData: XmlNode, xfrmNode: XmlNode | undefined, order: string | number, wrapObj: WarpObject, shapeType: string) {
    // 如果没有数据文件，返回空内容
    if (!smartArtData.data) {
        return '';
    }
    
    const data = smartArtData.data;
    
    // 解析SmartArt数据结构
    const nodes = extractSmartArtNodes(data);
    const layout = smartArtData.layout || {};
    const colors = smartArtData.colors || {};
    const styles = smartArtData.style || {};
    
    // 生成HTML结构
    let html = '<div class="smartart-container" style="width:100%;height:100%;">';
    
    // 渲染根节点
    if (nodes.root) {
        html += renderSmartArtNode(nodes.root, nodes.nodes, layout, colors, styles, 0);
    }
    
    html += '</div>';
    
    return html;
}

/**
 * 提取SmartArt节点数据
 * @param {Object} data - SmartArt数据
 * @returns {Object} 节点映射
 */
function extractSmartArtNodes(data: XmlNode) {
    const nodes: Record<string, SmartArtNode> = {};
    const rootNodes: SmartArtNode[] = [];
    
    // 查找所有节点
    const allNodes = findAllNodes(data, 'dgm:pt');
    
    allNodes.forEach((node: XmlNode | undefined) => {
        if (!node) return;
        if (node.attrs && node.attrs["modelId"]) {
            const nodeId = node.attrs["modelId"];
            const modelType = node.attrs["modelType"] || "node";
            
            // 提取文本内容
            let text = "";
            if (node["p:prSet"] && node["p:prSet"]["p:phldr"]) {
                text = node["p:prSet"]["p:phldr"]["attrs"]["text"] || "";
            }
            
            nodes[nodeId] = {
                id: nodeId,
                type: modelType,
                text: text,
                children: [],
                parent: null
            };
            
            // 根节点没有父节点
            if (modelType === "doc") {
                rootNodes.push(nodeId);
            }
        }
    });
    
    // 建立父子关系
    const connections = findAllNodes(data, 'dgm:cxn');
    connections.forEach((conn: XmlNode) => {
        if (conn.attrs) {
            const srcId = conn.attrs["srcId"];
            const destId = conn.attrs["destId"];
            
            if (nodes[srcId] && nodes[destId]) {
                nodes[srcId].children.push(destId);
                nodes[destId].parent = srcId;
            }
        }
    });
    
    // 确定根节点
    let root: SmartArtNode | undefined = undefined;
    if (rootNodes.length > 0) {
        root = nodes[rootNodes[0].id];
    } else {
        // 找到没有父节点的节点作为根
        for (const nodeId in nodes) {
            if (!nodes[nodeId].parent) {
                root = nodes[nodeId];
                break;
            }
        }
    }
    
    return {
        nodes: nodes,
        root: root
    };
}

/**
 * 递归查找所有指定类型的节点
 * @param {Object} obj - 对象
 * @param {string} type - 节点类型
 * @returns {Array} 节点数组
 */
function findAllNodes(obj: unknown, type: string) {
    const results: XmlNode[] = [];

    function traverse(current: unknown) {
        if (Array.isArray(current)) {
            current.forEach(item => traverse(item));
        } else if (typeof current === 'object' && current !== null) {
            const node = current as Record<string, unknown>;
            if (Object.prototype.hasOwnProperty.call(node, type)) {
                const value = node[type];
                if (Array.isArray(value)) {
                    results.push(...(value as XmlNode[]));
                } else {
                    results.push(value as XmlNode);
                }
            }

            Object.values(node).forEach(value => {
                if (typeof value === 'object' && value !== null) {
                    traverse(value);
                }
            });
        }
    }

    traverse(obj);
    return results;
}

/**
 * 渲染单个SmartArt节点
 * @param {Object} node - 节点
 * @param {Object} allNodes - 所有节点
 * @param {Object} layout - 布局数据
 * @param {Object} colors - 颜色数据
 * @param {Object} styles - 样式数据
 * @param {number} depth - 深度
 * @returns {string} HTML内容
 */
function renderSmartArtNode(node: SmartArtNode | undefined, allNodes: Record<string, SmartArtNode>, layout: Record<string, unknown>, colors: Record<string, unknown>, styles: Record<string, unknown>, depth: number) {
    if (!node) return '';
    
    let html = `<div class="smartart-node level-${depth}" style="padding: 5px; margin: 2px; border: 1px solid #ccc; background: #f9f9f9;">`;
    html += `<div class="smartart-text">${escapeHtml(node.text)}</div>`;
    
    // 渲染子节点
    if (node.children && node.children.length > 0) {
        html += '<div class="smartart-children" style="margin-top: 5px;">';
        node.children.forEach((childId: string) => {
            const child = allNodes[childId];
            if (child) {
                html += renderSmartArtNode(child, allNodes, layout, colors, styles, depth + 1);
            }
        });
        html += '</div>';
    }
    
    html += '</div>';
    
    return html;
}

/**
 * HTML转义
 * @param {string} str - 字符串
 * @returns {string} 转义后的字符串
 */
function escapeHtml(str: unknown) {
    if (str === null || str === undefined || str === '') return '';
    return String(str).replace(/[&<>'"]/g, (tag: string) => {
    const charsToReplace: Record<string, string> = {
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        "'": '&#39;',
        '"': '&quot;'
    };
    return charsToReplace[tag] || tag;
});
}

export { PPTXNodeUtils };
export default PPTXNodeUtils;
