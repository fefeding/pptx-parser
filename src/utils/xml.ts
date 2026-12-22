/**
 * XML 工具函数模块
 * 
 * 提供 XML 节点遍历和查询功能，是整个项目的核心工具模块。
 * 
 * 主要功能:
 * - getTextByPathList: 通过路径数组访问嵌套的 XML 节点
 * - getTextByPathStr: 通过路径字符串访问嵌套的 XML 节点
 * - readXmlFile: 从 ZIP 文件中读取 XML 文件
 * 
 * @module utils/xml
 */

import { SLIDE_FACTOR, FONT_SIZE_FACTOR } from '../core/constants';
import type { XmlNode, XmlPath, WarpObject, ParseSettings } from '../core/types';
import tXml from '../core/tXml';

export const PPTXXmlUtils = (function() {

    /**
     * 将 tXml simplify 的「单节点是对象、多节点是数组」统一为数组
     */
    function toArray<T>(value: T | T[] | undefined | null): T[] {
        if (value === undefined || value === null) return [];
        return Array.isArray(value) ? value : [value];
    }

    /**
     * 按 localName 取子节点：兼容 <p:sld> 之类的前缀写法与默认命名空间写法 <sld>。
     * 优先精确匹配，其次匹配任意前缀；不改写节点结构，仅在取值时容错。
     */
    function getChildByLocalName(node: any, localName: string): any {
        if (node === undefined || node === null || typeof node !== 'object' || Array.isArray(node)) {
            return undefined;
        }
        if (node[localName] !== undefined) return node[localName];
        for (const key of Object.keys(node)) {
            if (key === 'attrs' || key === 'order') continue;
            const colon = key.indexOf(':');
            if (colon !== -1 && key.slice(colon + 1) === localName) return node[key];
        }
        return undefined;
    }

    /**
     * getTextByPathStr - 通过路径字符串获取XML文本
     * @param {Object} node - XML节点
     * @param {string} pathStr - 路径字符串（空格分隔）
     * @returns {*} 获取的值
     */
    function getTextByPathStr(node: XmlNode | undefined, pathStr: string) {
        return getTextByPathList(node, pathStr.trim().split(/\s+/));
    }

    /**
     * getTextByPathList - 通过路径数组获取XML文本
     * @param {Object} node - XML节点
     * @param {string[]} path - 路径数组
     * @returns {*} 获取的值
     */
    function getTextByPathList(node: XmlNode | undefined, path: XmlPath): any {
        if (path.constructor !== Array) {
            throw Error("Error of path type! path is not array.");
        }

        if (node === undefined) {
            return undefined;
        }

        let cur: any = node;
        const l = path.length;
        for (let i = 0; i < l; i++) {
            if (cur === undefined || cur === null || typeof cur !== 'object') {
                return undefined;
            }
            cur = cur[path[i]];
            if (cur === undefined) {
                return undefined;
            }
        }

        return cur;
    }

    /**
     * setTextByPathList - 通过路径数组设置XML文本
     * @param {Object} node - XML节点
     * @param {string[]} path - 路径数组
     * @param {*} value - 要设置的值
     */
    function setTextByPathList(node: XmlNode | undefined, path: XmlPath, value: any): any {
        if (path.constructor !== Array) {
            throw Error("Error of path type! path is not array.");
        }

        if (node === undefined) {
            return undefined;
        }

        let obj: any = node;
        const len = path.length;
        for (let i = 0; i < len; i++) {
            const p = path[i];
            if (obj[p] === undefined) {
                if (i === len - 1) {
                    obj[p] = value;
                } else {
                    obj[p] = {};
                }
            }
            obj = obj[p];
        }
        return obj;
    }

    /**
     * eachElement - 遍历节点数组或单个节点
     * @param {Object|Array} node - XML节点或节点数组
     * @param {Function} doFunction - 对每个节点执行的函数
     * @returns {string} 所有函数返回值的拼接
     */
    function eachElement(node: XmlNode | XmlNode[] | undefined, doFunction: (el: XmlNode, idx: number) => string) {
        if (node === undefined) {
            return;
        }
        let result = "";
        const target: any = node;
        if (target.constructor === Array) {
            let l = target.length;
            for (let i = 0; i < l; i++) {
                result += doFunction(target[i], i);
            }
        } else {
            result += doFunction(target, 0);
        }
        return result;
    }

    /**
     * angleToDegrees - 将角度转换为度数
     * @param {number} angle - 角度值（EMU单位）
     * @returns {number} 转换后的度数
     */
    function angleToDegrees(angle: number | string) {
        if (angle == "" || angle == null) {
            return 0;
        }
        return Math.round(Number(angle) / 60000);
    }

    /**
     * degreesToRadians - 将度数转换为弧度
     * @param {number} degrees - 度数
     * @returns {number} 弧度
     */
    function degreesToRadians(degrees: number | string) {
        if (degrees == "" || degrees == null || degrees == undefined) {
            return 0;
        }
        return Number(degrees) * (Math.PI / 180);
    }

    /**
     * escapeHtml - 转义HTML特殊字符
     * @param {string} text - 原始文本
     * @returns {string} 转义后的文本
     */
    function escapeHtml(text: string) {
        let map: Record<string, string> = {
            '&': '&amp;',
            '<': '&lt;',
            '>': '&gt;',
            '"': '&quot;',
            "'": '&#039;'
        };
        return text.replace(/[&<>"']/g, (m: string) => map[m]);
    }

    /**
     * readXmlFile - 读取XML文件并解析为对象
     * @param {Object} zip - JSZip实例
     * @param {string} filename - 文件名
     * @param {boolean} isSlideContent - 是否为幻灯片内容
     * @param {number} appVersion - 应用版本
     * @returns {Promise<Object>} 解析后的XML对象
     */
    async function readXmlFile(zip: any, filename: string, isSlideContent?: boolean, appVersion?: number) {
        try {
            const zipFile = zip.file(filename);
            if (!zipFile) return null;
            let fileContent = zipFile.async? await zipFile.async("text"): zipFile.asText();
            if (isSlideContent && appVersion !== undefined && appVersion <= 12) {
                //< office2007
                //remove "<!CDATA[ ... ]]>" tag
                fileContent = fileContent.replace(/<!\[CDATA\[(.*?)\]\]>/g, '$1');
            }
            let xmlData = tXml(fileContent, { simplify: true }) as XmlNode;
            if (xmlData["?xml"] !== undefined) {
                return xmlData["?xml"];
            } else {
                return xmlData;
            }
        } catch (e) {
            //console.log("error readXmlFile: the file '" + filename + "' not exit")
            return null;
        }
    }

    /**
     * 获取内容类型
     * @param {Object} zip - JSZip实例
     * @param {number} appVersion - Office版本
     * @returns {Promise<Object>} 包含slides和slideLayouts的对象
     */
    async function getContentTypes(zip: any, appVersion?: number) {
        const ContentTypesJson = await PPTXXmlUtils.readXmlFile(zip, "[Content_Types].xml", false, appVersion);
        const types = PPTXXmlUtils.getChildByLocalName(ContentTypesJson, "Types");
        const overrides = PPTXXmlUtils.toArray(PPTXXmlUtils.getChildByLocalName(types, "Override")) as XmlNode[];
        const slidesLocArray: string[] = [];
        const slideLayoutsLocArray: string[] = [];
        for (const item of overrides) {
            const attrs = item?.["attrs"] ?? {};
            const partName = attrs["PartName"];
            if (typeof partName !== "string") continue;
            switch (attrs["ContentType"]) {
                case "application/vnd.openxmlformats-officedocument.presentationml.slide+xml":
                    slidesLocArray.push(partName.replace(/^\//, ""));
                    break;
                case "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml":
                    slideLayoutsLocArray.push(partName.replace(/^\//, ""));
                    break;
                default:
            }
        }
        // [Content_Types].xml 缺失、带前缀或 Override 不规范时，按包内实际部件兜底，
        // 保证仍能打开非 Office 导出的演示文稿。
        if (slidesLocArray.length === 0) {
            for (const name of Object.keys(zip?.files ?? {})) {
                if (/^ppt\/slides\/[^/]+\.xml$/.test(name)) slidesLocArray.push(name);
                else if (/^ppt\/slideLayouts\/[^/]+\.xml$/.test(name)) slideLayoutsLocArray.push(name);
            }
            const natural = (a: string, b: string) => a.localeCompare(b, undefined, { numeric: true });
            slidesLocArray.sort(natural);
            slideLayoutsLocArray.sort(natural);
        }
        return {
            "slides": slidesLocArray,
            "slideLayouts": slideLayoutsLocArray
        };
    }

    /**
     * 获取幻灯片尺寸并设置默认文本样式
     * @param {Object} zip - JSZip实例
     * @param {Object} settings - 设置对象
     * @param {number} SLIDE_FACTOR - 尺寸转换因子
     * @returns {Promise<Object>} 包含width和height的对象
     */
    async function getSlideSizeAndSetDefaultTextStyle(zip: any, settings: ParseSettings) {
        //get app version (app.xml may be missing, prefixed, or omit AppVersion)
        let app = await PPTXXmlUtils.readXmlFile(zip, "docProps/app.xml");
        const appProperties = app?.["Properties"] ?? app?.["ap:Properties"] ?? {};
        const app_verssion_str = appProperties["AppVersion"] ?? appProperties["ap:AppVersion"];
        const app_verssion = Number(app_verssion_str ?? NaN);

        //get slide dimensions
        let rtenObj: { width: number; height: number; defaultTextStyle: XmlNode };
        const content = await PPTXXmlUtils.readXmlFile(zip, "ppt/presentation.xml");
        const presentation = PPTXXmlUtils.getChildByLocalName(content, "presentation");
        const sldSzAttrs = PPTXXmlUtils.getChildByLocalName(presentation, "sldSz")?.["attrs"] ?? {};
        const parsedWidth = parseInt(sldSzAttrs["cx"]);
        const parsedHeight = parseInt(sldSzAttrs["cy"]);
        // presentation.xml 缺失、无 p:sldSz 或尺寸非法时回退到 16:9 标准尺寸
        let sldSzWidth = Number.isFinite(parsedWidth) && parsedWidth > 0 ? parsedWidth : 12192000;
        let sldSzHeight = Number.isFinite(parsedHeight) && parsedHeight > 0 ? parsedHeight : 6858000;
        let sldSzType = sldSzAttrs["type"];

        //1 inches  = 96px = 2.54cm
        // 1 EMU = 1 / 914400 inch
        // Pixel = EMUs * Resolution / 914400;  (Resolution = 96)
        //var standardHeight = 6858000;
        //console.log("SLIDE_FACTOR: ", SLIDE_FACTOR, "standardHeight:", standardHeight, (standardHeight - sldSzHeight) / standardHeight)
        
        //SLIDE_FACTOR = (96 * (1 + ((standardHeight - sldSzHeight) / standardHeight))) / 914400 ;

        //SLIDE_FACTOR = SLIDE_FACTOR + sldSzHeight*((standardHeight - sldSzHeight) / standardHeight) ;

        //var ration = sldSzWidth / sldSzHeight;
        
        //Scale
        // var viewProps = readXmlFile(zip, "ppt/viewProps.xml");
        // var scaleLoc = getTextByPathList(viewProps, ["p:viewPr", "p:slideViewPr", "p:cSldViewPr", "p:cViewPr","p:scale"]);
        // var scaleXnodes, scaleX = 1, scaleYnode, scaleY = 1;
        // if (scaleLoc !== undefined){
        //     scaleXnodes = scaleLoc["a:sx"]["attrs"];
        //     var scaleXnodesN = scaleXnodes["n"];
        //     var scaleXnodesD = scaleXnodes["d"];
        //     if (scaleXnodesN !== undefined && scaleXnodesD !== undefined && scaleXnodesN != 0){
        //         scaleX = parseInt(scaleXnodesD)/parseInt(scaleXnodesN);
        //     }
        //     scaleYnode = scaleLoc["a:sy"]["attrs"];
        //     var scaleYnodeN = scaleYnode["n"];
        //     var scaleYnodeD = scaleYnode["d"];
        //     if (scaleYnodeN !== undefined && scaleYnodeD !== undefined && scaleYnodeN != 0) {
        //         scaleY = parseInt(scaleYnodeD) / parseInt(scaleYnodeN) ;
        //     }

        // }
        //console.log("scaleX: ", scaleX, "scaleY:", scaleY)
        //SLIDE_FACTOR = SLIDE_FACTOR * scaleX;

        const defaultTextStyle = PPTXXmlUtils.getChildByLocalName(presentation, "defaultTextStyle");

        const slideWidth = (sldSzWidth * SLIDE_FACTOR + (settings.incSlide?.width ?? 0))|0;// * scaleX;//parseInt(sldSzAttrs["cx"]) * 96 / 914400;
        const slideHeight = (sldSzHeight * SLIDE_FACTOR + (settings.incSlide?.height ?? 0))|0;// * scaleY;//parseInt(sldSzAttrs["cy"]) * 96 / 914400;
        rtenObj = {
            "width": slideWidth,
            "height": slideHeight,
            defaultTextStyle
        };
        return rtenObj;
    }

    // Export to global namespace
    /**
     * 解析媒体文件路径
     * 根据PPTX标准，处理不同上下文下的媒体文件路径
     * @param {string} mediaPath - 媒体文件路径（来自resObj[target]）
     * @param {string} context - 上下文类型：'slide', 'master', 'layout'
     * @param {string} basePath - 基础路径（通常是当前XML文件所在目录）
     * @returns {string} 解析后的完整路径
     */
    function resolveMediaPath(mediaPath: string, context: string, basePath: string) {
        // 如果已经是绝对路径（以ppt/开头），直接返回
        if (mediaPath.startsWith('ppt/')) {
            return mediaPath;
        }
            
        // 处理相对路径
        let resolvedPath = mediaPath;
            
        // 根据上下文确定基础目录
        let baseDir = '';
        switch (context) {
            case 'slide':
                // 幻灯片中的媒体文件通常相对于ppt/slides/
                baseDir = 'ppt/slides/';
                break;
            case 'master':
                // 幻灯片母版中的媒体文件通常相对于ppt/slideMasters/
                baseDir = 'ppt/slideMasters/';
                break;
            case 'layout':
                // 版式中的媒体文件通常相对于ppt/slideLayouts/
                baseDir = 'ppt/slideLayouts/';
                break;
            default:
                // 默认情况，使用传入的基础路径
                baseDir = basePath || '';
        }
            
        // 处理路径中的../
        if (mediaPath.startsWith('../')) {
            // 移除../并构建相对于ppt/的路径
            resolvedPath = `ppt/${mediaPath.substring(3)}`;
        } else if (!mediaPath.includes('/')) {
            // 如果没有路径分隔符，可能是直接在media目录下的文件
            resolvedPath = `ppt/media/${mediaPath}`;
        } else {
            // 其他相对路径，拼接基础目录
            resolvedPath = baseDir + mediaPath;
        }
            
        // 清理路径中的重复斜杠
        resolvedPath = resolvedPath.replace(/\/+/g, '/');
            
        // 移除开头的./
        if (resolvedPath.startsWith('./')) {
            resolvedPath = resolvedPath.substring(2);
        }
            
        return resolvedPath;
    }
        
    /**
     * 查找媒体文件（尝试多种可能的路径）
     * @param {Object} zip - JSZip实例
     * @param {string} originalPath - 原始路径
     * @param {string} context - 上下文类型
     * @param {string} basePath - 基础路径
     * @returns {Object|null} 找到的文件对象或null
     */
    function findMediaFile(zip: any, originalPath: string, context: string, basePath: string) {
        // 首先尝试原始路径
        let file = zip.file(originalPath);
        if (file) {
            return file;
        }
            
        // 尝试解析后的标准路径
        const resolvedPath = resolveMediaPath(originalPath, context, basePath);
        file = zip.file(resolvedPath);
        if (file) {
            return file;
        }
            
        // 尝试常见的替代路径
        const alternativePaths = [];
            
        // 如果是media目录下的文件，尝试不同的前缀
        if (originalPath.includes('media/') || !originalPath.includes('/')) {
            const fileName = originalPath.split('/').pop();
            alternativePaths.push(
                `ppt/media/${fileName}`,
                `media/${fileName}`,
                fileName
            );
        }
            
        // 如果包含embeddings，也尝试相关路径
        if (originalPath.includes('embeddings/')) {
            const fileName = originalPath.split('/').pop();
            alternativePaths.push(
                `ppt/embeddings/${fileName}`,
                `embeddings/${fileName}`
            );
        }
            
        // 尝试所有备选路径
        for (const altPath of alternativePaths) {
            file = zip.file(altPath);
            if (file) {
                return file;
            }
        }
            
        // 如果都没找到，返回null
        return null;
    }
        
    /**
     * 将ArrayBuffer转换为Base64字符串
     * @param {ArrayBuffer} arrayBuffer - 要转换的ArrayBuffer
     * @returns {string} Base64字符串
     */
    function base64ArrayBuffer(arrayBuffer: ArrayBuffer) {
        // Node.js: use Buffer (fastest)
        if (typeof Buffer !== 'undefined' && Buffer.from) {
            return Buffer.from(arrayBuffer).toString('base64');
        }

        // Browser: use btoa with chunked processing for large buffers
        const bytes = new Uint8Array(arrayBuffer);
        const byteLength = bytes.byteLength;

        if (typeof btoa === 'function') {
            const CHUNK_SIZE = 0x8000;
            let binary = '';
            for (let i = 0; i < byteLength; i += CHUNK_SIZE) {
                const chunk = bytes.subarray(i, Math.min(i + CHUNK_SIZE, byteLength));
                binary += String.fromCharCode.apply(null, (chunk as any));
            }
            return btoa(binary);
        }

        // Fallback: manual encoding
        const encodings = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
        const byteRemainder = byteLength % 3;
        const mainLength = byteLength - byteRemainder;
        const parts = [];

        for (let i = 0; i < mainLength; i += 3) {
            const chunk = (bytes[i] << 16) | (bytes[i + 1] << 8) | bytes[i + 2];
            parts.push(
                encodings[(chunk & 16515072) >> 18] +
                encodings[(chunk & 258048) >> 12] +
                encodings[(chunk & 4032) >> 6] +
                encodings[chunk & 63]
            );
        }

        if (byteRemainder === 1) {
            const chunk = bytes[mainLength];
            parts.push(`${encodings[(chunk & 252) >> 2]}${encodings[(chunk & 3) << 4]}==`);
        } else if (byteRemainder === 2) {
            const chunk = (bytes[mainLength] << 8) | bytes[mainLength + 1];
            parts.push(`${encodings[(chunk & 64512) >> 10]}${encodings[(chunk & 1008) >> 4]}${encodings[(chunk & 15) << 2]}=`);
        }

        return parts.join('');
    }

    function extractFileExtension(filename: string) {
            return filename.substr((~-filename.lastIndexOf(".") >>> 0) + 2);
        }
    function getMimeType(imgFileExt: string) {
            let mimeType = "";
            //console.log(imgFileExt)
            switch (imgFileExt.toLowerCase()) {
                case "jpg":
                case "jpeg":
                    mimeType = "image/jpeg";
                    break;
                case "png":
                    mimeType = "image/png";
                    break;
                case "gif":
                    mimeType = "image/gif";
                    break;
                case "emf": // Not native support
                    mimeType = "image/x-emf";
                    break;
                case "wmf": // Not native support
                    mimeType = "image/x-wmf";
                    break;
                case "svg":
                    mimeType = "image/svg+xml";
                    break;
                case "mp4":
                    mimeType = "video/mp4";
                    break;
                case "webm":
                    mimeType = "video/webm";
                    break;
                case "ogg":
                    mimeType = "video/ogg";
                    break;
                case "avi":
                    mimeType = "video/avi";
                    break;
                case "mpg":
                    mimeType = "video/mpg";
                    break;
                case "wmv":
                    mimeType = "video/wmv";
                    break;
                case "mp3":
                    mimeType = "audio/mpeg";
                    break;
                case "wav":
                    mimeType = "audio/wav";
                    break;
                case "bmp":
                    mimeType = "image/bmp";
                    break;
                case "webp":
                    mimeType = "image/webp";
                    break;
                case "tif":
                case "tiff":
                    mimeType = "image/tiff";
                    break;
            }
            return mimeType;
        }

    
        function getPosition(slideSpNode: XmlNode | undefined, pNode: XmlNode | undefined, slideLayoutSpNode: XmlNode | undefined, slideMasterSpNode: XmlNode | undefined, sType?: string) {
            let off;
            let x = -1, y = -1;

            if (slideSpNode !== undefined) {
                off = slideSpNode["a:off"]?.["attrs"];
            }

            if (off === undefined && slideLayoutSpNode !== undefined) {
                off = slideLayoutSpNode["a:off"]?.["attrs"];
            } else if (off === undefined && slideMasterSpNode !== undefined) {
                off = slideMasterSpNode["a:off"]?.["attrs"];
            }
            let offX = 0, offY = 0;
            // 计算子元素的偏移量
            if (sType == "group" && pNode !== undefined) {
                const grpXfrmNode = PPTXXmlUtils.getTextByPathList(pNode, ["p:grpSpPr", "a:xfrm"]);
                if (grpXfrmNode !== undefined && grpXfrmNode["a:chOff"] !== undefined && grpXfrmNode["a:chOff"]["attrs"] !== undefined) {
                    offX = parseInt(grpXfrmNode["a:chOff"]["attrs"]["x"]) * SLIDE_FACTOR;
                    offY = parseInt(grpXfrmNode["a:chOff"]["attrs"]["y"]) * SLIDE_FACTOR;
                    offX = Math.round(offX * 100) / 100;
                    offY = Math.round(offY * 100) / 100;
                }
            } else if (sType == "group-abs" && pNode !== undefined) {
                // 当容器扩展时，子元素使用相对chOff的绝对定位
                // 但相对于新的容器位置(minY, minX)
                const grpXfrmNode = PPTXXmlUtils.getTextByPathList(pNode, ["p:grpSpPr", "a:xfrm"]);
                if (grpXfrmNode !== undefined && grpXfrmNode["a:chOff"] !== undefined && grpXfrmNode["a:chOff"]["attrs"] !== undefined) {
                    offX = parseInt(grpXfrmNode["a:chOff"]["attrs"]["x"]) * SLIDE_FACTOR;
                    offY = parseInt(grpXfrmNode["a:chOff"]["attrs"]["y"]) * SLIDE_FACTOR;
                    offX = Math.round(offX * 100) / 100;
                    offY = Math.round(offY * 100) / 100;
                }
            }
            if (sType == "group-rotate" && pNode !== undefined && pNode["p:grpSpPr"] !== undefined) {
                const chOffAttrs = PPTXXmlUtils.getTextByPathList(pNode, ["p:grpSpPr", "a:xfrm", "a:chOff", "attrs"]);
                // var ox = parseInt(xfrmNode["a:off"]["attrs"]["x"]) * SLIDE_FACTOR;
                // var oy = parseInt(xfrmNode["a:off"]["attrs"]["y"]) * SLIDE_FACTOR;
                const chx = parseInt(chOffAttrs?.["x"]) * SLIDE_FACTOR;
                const chy = parseInt(chOffAttrs?.["y"]) * SLIDE_FACTOR;

                if (!isNaN(chx)) offX = Math.round(chx * 100) / 100;
                if (!isNaN(chy)) offY = Math.round(chy * 100) / 100;
            }
            if (off === undefined) {
                return "";
            } else {
                x = parseInt(off["x"]) * SLIDE_FACTOR;
                y = parseInt(off["y"]) * SLIDE_FACTOR;
                x = Math.round(x * 100) / 100;
                y = Math.round(y * 100) / 100;
                // 当元素在组合内时，减去chOff得到相对于组合的位置
                let finalX = Math.round((x - offX) * 100) / 100;
                let finalY = Math.round((y - offY) * 100) / 100;
                return (isNaN(finalX) || isNaN(finalY)) ? "" : `top:${finalY}px; left:${finalX}px;`;
            }

        }

        function getSize(slideSpNode: XmlNode | undefined, slideLayoutSpNode: XmlNode | undefined, slideMasterSpNode: XmlNode | undefined) {
            let ext = undefined;
            let w = -1, h = -1;

            if (slideSpNode !== undefined) {
                ext = slideSpNode["a:ext"]?.["attrs"];
            }
            if (ext === undefined && slideLayoutSpNode !== undefined) {
                ext = slideLayoutSpNode["a:ext"]?.["attrs"];
            }
            if (ext === undefined && slideMasterSpNode !== undefined) {
                ext = slideMasterSpNode["a:ext"]?.["attrs"];
            }

            if (ext === undefined) {
                return "";
            } else {
                w = parseInt(ext["cx"]) * SLIDE_FACTOR;
                h = parseInt(ext["cy"]) * SLIDE_FACTOR;
                w = Math.round(w * 100) / 100;
                h = Math.round(h * 100) / 100;
                return (isNaN(w) || isNaN(h)) ? "" : `width:${w}px; height:${h}px;`;
            }

        }

    function IsVideoLink(vdoFile: string) {
            /*
            var ext = PPTXXmlUtils.extractFileExtension(vdoFile);
            if (ext.length == 3){
                return false;
            }else{
                return true;
            }
            */
            let urlregex = /^(https?|ftp):\/\/([a-zA-Z0-9.-]+(:[a-zA-Z0-9.&%$-]+)*@)*((25[0-5]|2[0-4][0-9]|1[0-9]{2}|[1-9][0-9]?)(\.(25[0-5]|2[0-4][0-9]|1[0-9]{2}|[1-9]?[0-9])){3}|([a-zA-Z0-9-]+\.)*[a-zA-Z0-9-]+\.(com|edu|gov|int|mil|net|org|biz|arpa|info|name|pro|aero|coop|museum|[a-zA-Z]{2}))(:[0-9]+)*(\/($|[a-zA-Z0-9.,?'\\+&%$#=~_-]+))*$/;
            return urlregex.test(vdoFile);
        }

        /**
         * 将视频URL转换为YouTube embed格式
         * 支持的URL格式：
         * - https://www.youtube.com/watch?v=VIDEO_ID
         * - https://youtube.com/watch?v=VIDEO_ID
         * - https://youtu.be/VIDEO_ID
         * - https://www.youtube.com/embed/VIDEO_ID
         * - https://www.youtube.com/v/VIDEO_ID
         * 
         * @param {string} videoUrl - 原始视频URL
         * @returns {string} 转换后的embed URL
         */
        function convertYouTubeUrl(videoUrl: string) {
            if (!videoUrl) return videoUrl;
            
            // YouTube视频ID正则表达式
            const youtubeIdPatterns = [
                /(?:youtube\.com\/watch\?v=|youtu\.be\/|youtube\.com\/embed\/|youtube\.com\/v\/|youtube\.com\/shorts\/)([a-zA-Z0-9_-]{11})/,
                /youtube\.com\/watch\?.*list=([a-zA-Z0-9_-]+)/,
                /youtube\.com\/playlist\?list=([a-zA-Z0-9_-]+)/
            ];
            
            // 检查是否是YouTube链接
            const isYouTubeUrl = videoUrl.includes('youtube.com') || videoUrl.includes('youtu.be');
            
            if (!isYouTubeUrl) {
                return videoUrl;
            }
            
            // 提取YouTube视频ID
            for (const pattern of youtubeIdPatterns) {
                const match = videoUrl.match(pattern);
                if (match && match[1]) {
                    const videoId = match[1];
                    // 转换为embed格式，添加必要的参数
                    const embedUrl = `https://www.youtube.com/embed/${videoId}?rel=0&modestbranding=1`;
                    return embedUrl;
                }
            }
            
            // 如果已经是embed格式，直接返回
            if (videoUrl.includes('/embed/')) {
                return videoUrl;
            }
            
            return videoUrl;
        }

        /**
         * 将视频URL转换为Vimeo embed格式
         * 支持的URL格式：
         * - https://vimeo.com/VIDEO_ID
         * - https://www.vimeo.com/VIDEO_ID
         * 
         * @param {string} videoUrl - 原始视频URL
         * @returns {string} 转换后的embed URL
         */
        function convertVimeoUrl(videoUrl: string) {
            if (!videoUrl) return videoUrl;
            
            // 检查是否是Vimeo链接
            const isVimeoUrl = videoUrl.includes('vimeo.com');
            
            if (!isVimeoUrl) {
                return videoUrl;
            }
            
            // 提取Vimeo视频ID
            const vimeoMatch = videoUrl.match(/vimeo\.com\/(\d+)/);
            if (vimeoMatch && vimeoMatch[1]) {
                const videoId = vimeoMatch[1];
                return `https://player.vimeo.com/video/${videoId}?title=0&byline=0&portrait=0`;
            }
            
            return videoUrl;
        }

        /**
         * 统一转换视频URL为embed格式
         * @param {string} videoUrl - 原始视频URL
         * @returns {string} 转换后的embed URL
         */
        function convertVideoToEmbed(videoUrl: string) {
            if (!videoUrl) return videoUrl;
            
            // 优先处理YouTube
            if (videoUrl.includes('youtube.com') || videoUrl.includes('youtu.be')) {
                return convertYouTubeUrl(videoUrl);
            }
            
            // 处理Vimeo
            if (videoUrl.includes('vimeo.com')) {
                return convertVimeoUrl(videoUrl);
            }
            
            // 其他视频链接直接返回（可能是iframe支持的直接嵌入URL）
            return videoUrl;
        }   
    return {
        toArray: toArray,
        getChildByLocalName: getChildByLocalName,
        getTextByPathStr: getTextByPathStr,
        getTextByPathList: getTextByPathList,
        setTextByPathList: setTextByPathList,
        eachElement: eachElement,
        angleToDegrees: angleToDegrees,
        degreesToRadians: degreesToRadians,
        escapeHtml: escapeHtml,
        readXmlFile: readXmlFile,
        getContentTypes: getContentTypes,
        getSlideSizeAndSetDefaultTextStyle: getSlideSizeAndSetDefaultTextStyle,
        resolveMediaPath: resolveMediaPath,
        findMediaFile: findMediaFile,
        base64ArrayBuffer: base64ArrayBuffer,
        extractFileExtension,
        getMimeType,
        getPosition,
        getSize,
        IsVideoLink,
        convertYouTubeUrl,
        convertVimeoUrl,
        convertVideoToEmbed,
    };
})();
