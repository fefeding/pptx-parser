# @fefeding/ppt-parser

A lightweight PPTX parsing library that makes working with PowerPoint files simple. Built with pure TypeScript, zero framework dependencies, and full support for both browser and Node.js environments.

## Features

- **Simple & Easy** — Parse and convert PPTX files with just a few lines of code
- **No Framework Lock-in** — Works in any JavaScript/TypeScript project; runtime dependencies are limited to file/format handling (ZIP, DOCX, PDF, Markdown, HTML parsing)
- **Dual Conversion** — Parse PPTX to HTML or JSON, and serialize JSON (or the fluent `PPTXComposer`) back to a valid PPTX file
- **Format Conversion** — Export PPTX to DOCX / PDF / Markdown / HTML via a pluggable converter registry (`@fefeding/ppt-parser/convert`)
- **Comprehensive Elements** — Text, shapes, tables, images, charts and more
- **Smart Unit Handling** — Automatic EMU to PX conversion
- **Universal Module** — Supports both ESM and CommonJS
- **Browser & Node.js** — Runs seamlessly in both environments

## Live Demo

Try it online: [https://fefeding.github.io/pptx-parser/examples/index.html](https://fefeding.github.io/pptx-parser/examples/index.html)

## Installation

```bash
npm install @fefeding/ppt-parser
```

Or use directly from the `dist` folder for browser builds.

## Quick Start

### Parse PPTX to HTML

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

  // result.slides contains the parsed slide HTML
  console.log('Slides:', result.slides.length);
  console.log('Slide size:', result.slideSize);
  console.log('Metadata:', result.metadata);
  console.log('Charts:', result.charts);

  // Render slides
  const container = document.getElementById('preview');
  result.slides.forEach(slide => {
    const div = document.createElement('div');
    div.innerHTML = slide.html;
    container.appendChild(div);
  });
  // Speaker notes are emitted as a hidden <div class="pptx-notes" data-notes="…">;
  // reveal it in a presenter view via CSS if needed.
});
```

### Parse PPTX to JSON

```javascript
import { pptxToJson } from '@fefeding/ppt-parser';

const result = await pptxToJson(fileData);
console.log('Slides:', result.slides.length);
console.log('Slide size:', result.slideSize);
console.log('Metadata:', result.metadata);
```

### Extract File Contents

```javascript
import { pptxToFiles } from '@fefeding/ppt-parser';

const result = await pptxToFiles(fileData);
console.log('Files:', result.files);
console.log('Content:', result.content);
```

## Serialize JSON to PPTX

### Fluent Composer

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
    // Hyperlinks: external URLs, or '#N' to jump to slide N
    slide.addText(t => t.runs([
      { text: 'External link', options: { href: 'https://example.com' } },
      { text: ' / ', options: {} },
      { text: 'Jump to slide 1', options: { href: '#1' } }
    ]).x(100).y(100));
  });

const data = await composer.save(); // Uint8Array
```

Object-style config is also accepted: `slide.addText({ text: 'Hi', x: 0, y: 0 })`. To emit a PowerPoint template (`.potx`) instead of a presentation, pass `{ asTemplate: true }` to `jsonToPptx` or `composer.save()` — it switches `presentation.xml`'s content type to `template.main+xml`.

### JSON to PPTX

```javascript
import { jsonToPptx } from '@fefeding/ppt-parser';

const data = await jsonToPptx({
  metadata: { title: 'My Deck', author: 'me' },
  slideSize: { width: 1280, height: 720 },  // px, default 16:9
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

Supported elements: text (multi-paragraph, runs with font size/color/bold/italic/underline/font face, hyperlinks, bullets, numbered lists, outline, shadow, dynamic fields), preset shapes (gradient/solid/picture/pattern fills, tiling, cropping, shadow, glow, 3D extrusion, custom geometry), images (dataURL/base64/remote URL, cropping, brightness/contrast/transparency), tables (per-cell borders, diagonal borders, spans, styles), charts (2D/3D, multi-series, trendlines, secondary axis, point colors, gridlines), groups, diagrams (SmartArt), connectors, video/audio, OLE objects, math formulas, and more.

### Edit Existing PPTX

```javascript
import { editPptx } from '@fefeding/ppt-parser';

const editor = await editPptx(fileData);
await editor.deleteSlide(2);                       // remove slide 2
await editor.moveSlide(1, 3);                      // reorder
await editor.addSlide({ elements: [/* same element format */] });
await editor.setMetadata({ title: 'Updated', author: 'me' });
const updated = await editor.save();
```

Generated files round-trip through `pptxToJson` / `pptxToHtml`.

## Options

```typescript
interface PptxParserOptions {
  // Process media files (images, etc.)
  mediaProcess?: boolean;

  // Theme processing mode
  themeProcess?: boolean | 'colorsAndImageOnly';

  // Slide size adjustment
  incSlide?: {
    width: number;
    height: number;
  };

  // Custom style table
  styleTable?: Record<string, { name: string; text: string; suffix?: string }>;

  // Callbacks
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

## Headless Editor Core

Beyond the command-style `editPptx` wrapper, the library ships a **UI-agnostic editor core** (`src/editor`, included in the package). It lifts the document model, PPTX round-trip, edit operations, chart rendering and element geometry out of any specific renderer, so any frontend framework or custom UI can reuse the same business logic without rewriting it.

```javascript
import {
  createStore, createActions, docFromPptx, docToPptx, renderChartSVG,
  elementRect, rotatedRect, effectMargin, absoluteElementRect, snapBox,
  normalizeDoc, normalizeElement, updateDiagramTexts, animDurationMs,
  base64ToBytes, bytesToBase64,
  EditorStore
} from '@fefeding/pptx-parser';

// 1) Create a UI-free document state (optional persistence via a getItem/setItem storage adapter)
const store = createStore({ storage: localStorage });
const sem = await pptxToJson(fileData, { mode: 'semantic' });
store.setDoc(docFromPptx(sem.document));

// 2) Create edit operations (factory, no singleton — easy multi-instance/testing)
const actions = createActions(store);
actions.addSlide({ elements: [/* element format as above */] });
actions.alignElements('hcenter');
actions.updateElement(id, { fill: { color: '#4f46e5' } });

// 3) Export back to PPTX
const pptxDoc = docToPptx(store.doc);
const data = await jsonToPptx(pptxDoc);

// 4) Chart & geometry (pure functions — host decides how to mount)
const svg = renderChartSVG(chartElement); // returns an SVG string
const rect = elementRect(element);        // actual rect (group = union of children)
```

Core API:

- `createStore(options?)` → `EditorStore`: holds `doc` as a public property, exposes `setDoc / update`, with optional persistence (pass a `storage` implementing `getItem/setItem`).
- `createActions(store)` → `EditorActions`: returns `addSlide / deleteSelected / duplicateSelected / copySelected / paste / selectAll / nudge / zOrder / alignElements / distribute / groupSelection / ungroupSelection / toggleLock / toggleHidden / addSlide / duplicateSlide / deleteSlide / moveSlide / toggleSlideHidden / applyLayout / setBackground / setSlideSize / applyTheme / setNotes / applyTextStyleSel / setBackgroundImage / setElementGeo / resizeTable / updateElement / findInDoc / setTransition / addAnimation / updateAnimation / removeAnimation / moveAnimation`. `findInDoc(doc, id, slideIndex?)` accepts an explicit slide index (async dialogs opened on one page can still save after the user switches pages); `updateElement(id, patch, { slideIndex? })` forwards the same option.
- `docFromPptx(semanticDoc, { fileName? })` / `docToPptx(doc)`: bidirectional conversion between the editor document and the standard `PptxDocument`. `docFromPptx` resolves the document title with priority `core.xml dc:title` > `fileName` (extension stripped) > `'导入的演示文稿'`; when the source file has no title metadata, the file name is used as a fallback and written back into `core.xml` on export so the title stays consistent round-trip.
- `renderChartSVG(chartEl)`: renders a chart element to an SVG string (host decides how to mount it).
- `elementRect / rotatedRect / effectMargin / absoluteElementRect`: element geometry helpers (group union rect, rotated bounding box, shadow/glow margin, absolute rect relative to a parent).
- `snapBox(box, others, size, zoom, tolerancePx?)` → `{ dx, dy, guides }`: smart-snap a moving rectangle to sibling edges/centers and the canvas; pure calculation, no DOM. Types `SnapBoxRect`, `SnapGuide`, `SnapResult` are exported.
- `animDurationMs(duration)` → `number`: normalize animation duration/delay (standard JSON seconds vs. OOXML milliseconds, `< 20` treated as seconds) — the single source of truth shared by the editor and preview.
- `updateDiagramTexts(el, texts)` → `DiagramTextUpdate`: update SmartArt text in both `diagrams/dataN.xml` (semantic `el.texts`) and `drawingN.xml` (cached shapes). Editing `el.texts` alone is not enough because export writes `__raw` back verbatim.
- `base64ToBytes / bytesToBase64`: dependency-free base64 codec shared by the editor and conversion engine; `stripDataUrl(dataUrl)` strips a `data:` prefix (also exported from the root).
- `normalizeDoc(doc)` / `normalizeElement(el)`: fill in default fields after import/merge (`slideSize`, `elements`, `zIndex`, element `id`/`name`, …) to keep the document complete.
- `EditorStore` (type): `{ doc, setDoc, update, ... }` returned by `createStore`; read the current document via the `doc` property.

## Format Conversion (plugin-based)

Convert a PPTX into other document formats via the `@fefeding/ppt-parser/convert` subpath. The engine is a **registry of pluggable converters** — four are built in (`docx`, `pdf`, `md`, `html`), and you can register or override your own:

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

- `convert(input, target, options)` — dispatches to the registered converter for `target`; accepts `ArrayBuffer | Uint8Array | Buffer | Blob | base64 | data URL` input. Binary targets return `Uint8Array`, text targets return `string`.
- `registerConverter(converter)` / `converters` (`register/get/has/list/remove`) — extend or replace converters at runtime. A converter is `{ id, ext, label?, convert(input, options) }`.
- Built-in behaviour: `pdf` and `html` render slide-by-slide (faithful layout); `docx` and `md` go through a block-based intermediate representation (`pptxToBlocks` → `blocksToMarkdown` / `generateDocx`).
- Fidelity details: DOCX inserts a page break per slide (`slidePageBreak`) and maps slide/subheadings to `Heading 1` / `Heading 2` with the original run styling; table cell borders (colour/width, including `none`) are carried from the PPTX through the block IR into DOCX cell borders, HTML inline `border-*` CSS and PDF `drawLine` edges; PDF/HTML resolve `schemeClr` against the slide's real theme. Chinese PDF font auto-probing works in Node (browser callers can pass `fonts` explicitly, TTF only — WOFF2/EOT bytes are rejected).
- `convertPptx(input, target, options)` remains as a backward-compatible alias of `convert`. The fine-grained converters (`pptxToBlocks`, `blocksToMarkdown`, `pptxToSlideHtml`, `pptxToPdf`, …) are internal building blocks under `src/convert` and are not part of the public subpath API.

## Supported Elements

- **Text** — Multi-paragraph, runs with font size/color/bold/italic/underline/font face, hyperlinks (external URL or `#N` to jump to slide N), bullet & numbered lists, line spacing, indentation, text box inset, vertical text direction, multi-column, autofit, WordArt transforms, run-level outline & shadow, dynamic fields (slide number, datetime)
- **Shapes** — All preset geometries (`rect`, `roundRect`, `ellipse`, `triangle`, `arrow`, `star5`, `foldedCorner`, …); gradient (linear + radial `a:path`) / solid / picture / pattern / inherit-group (`a:grpFill`) fills; picture fill with tiling (`tile`) and source-rectangle cropping (`srcRect`); line style, shadow & glow effects; geometric adjustment (`avLst`); horizontal/vertical flip; custom geometry paths (`custGeom`); 3D extrusion, bevel, camera & lighting (`threeD`)
- **Preset geometry paths** — `presetShapePath(prst, w, h, adj)` returns the SVG outline of any preset shape (star family, pie/arc/chord, callouts, ribbons, cylinders, moon, sun, cloud, donut, gear, heart, lightning, cube, bevel, folded corner …). The preview renderer and the headless editor share this single implementation, so both sides draw the same outline; `fillRule` is set for shapes that need holes (e.g. `donut`).
- **Images** — PNG, JPEG, GIF, BMP, WEBP, SVG; base64/dataURL or remote `src`; cropping, brightness/contrast/transparency
- **Tables** — Full styling: per-cell borders, diagonal borders (`tlBr` / `blTr` / `both`), cell inset, span (`colSpan`/`rowSpan`), merge (`hMerge`/`vMerge`), fill, alignment, and table styles (`tableStyleId`)
- **Charts** — Bar/column, line, area, pie/doughnut, ofPie, scatter, bubble, radar, stock, surface (2D & 3D); multi-series, series colors, per-point colors (`pointColors`), legend, data labels, grouping, `barDir`, `holeSize`, `ofPieType`, `bubble3D`, `wireframe`, 3D view (`view3D`), secondary axis, trendlines, gridlines, axis titles
- **Group** — `group` elements with `childrenCoordinates: 'local' | 'page' | 'relative'`; group-level fill with child `fill: { type: 'group' }` inheriting it (`a:grpFill`)
- **Diagram** — SmartArt (list / hierarchy / process / cycle / pyramid) with cached drawing shapes and connectors
- **Connector** — Connection lines (`straightConnector1` / `bentConnector3` / `curvedConnector2`) with precise start/end points
- **Media** — Video (`mp4`/`m4v`) and audio (`m4a`/`mp3`) with optional poster
- **OLE** — Embedded objects (Excel sheets, etc.) with icon/poster
- **Math** — OMML formulas
- **Slide-level** — Background (solid/gradient/image), transition (with sound/direction), auto-advance timing, animations (entr/exit/emph/path with triggers), hidden slides, notes, comments, custom document properties
- **Document-level** — Masters/layouts/placeholders, sections, embedded fonts (with XOR obfuscation), semantic theme (colors/fonts)

## Platform Usage

### Browser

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

### Vue Example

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

> For chart rendering in Vue, copy `examples/chart-lib/chart-renderer.js` to your project and set up `echarts` as a global dependency. See the `examples/vue-demo` directory for a complete working example.

## VSCode Extension

Don't want to write code? Install the official extension **[PPTX Editor](https://marketplace.visualstudio.com/items?itemName=fefeding.vscode-pptx)** ([source](https://github.com/fefeding/vscode-pptx), MIT) — it is built directly on top of the Headless Editor Core described above (`createStore` / `docFromPptx` / `createActions` / `renderSlideInto`), and is the largest real-world consumer of that core.

Install:

```bash
code --install-extension fefeding.vscode-pptx
```

Or search for `PPTX Editor` in the VS Code Extensions view (extension ID: `fefeding.vscode-pptx`).

Highlights:

- **Default `.pptx` handler** — registered as the default custom editor for `*.pptx`, so double-clicking a file in the Explorer just works; no Office installation required.
- **Slide preview** — renders every slide at its original aspect ratio via `pptxToHtml` (most faithful); thumbnail navigation in the left sidebar with fit-to-window zoom and a grid view.
- **Visual editing** — click to select, drag to move, drag handles to resize, drag the rotation grip to rotate; the properties panel covers position / size / rotation, text (content / font size / color / alignment / bold / italic / underline), shape fill and line, and image replacement; insert text boxes, rectangles and local images.
- **Line editing** — connector endpoint dragging and vertex editing (including bezier control points); endpoints snap to nearby shapes as glue points and follow shapes when they move.
- **Slide operations** — add blank slide, duplicate, delete, move up/down, background color, lock, hide, speaker notes.
- **Layout tools** — align / distribute / group / z-order / find-and-replace.
- **Presentation mode** — press `F5` for a fullscreen slideshow; navigate with arrow keys, space, or click.
- **Save & export** — `Ctrl/Cmd+S` to save; `PPTX: Export Copy…` and `PPTX: Discard Changes and Reload` from the command palette.
- **Format conversion** — `PPTX: Convert Document Format...` from the command palette (DOCX / PDF / Markdown / HTML); the extension calls this library's `@fefeding/ppt-parser/convert` entry (same registry, same fidelity improvements as the Node/browser builds), with a 60s timeout and Chinese PDF font auto-probing.
- **Undo / redo** — `Ctrl/Cmd+Z`, `Ctrl/Cmd+Y`.

Known limitations: complex objects such as SmartArt, OLE and equations are retained as raw OOXML (`__raw`); their layout is not visually editable (SmartArt **text**, however, can be edited in a dialog via `updateDiagramTexts`). On save the slide masters / layouts are rewritten to a single blank layout, while content elements — text, shapes, images, charts, tables — are fully preserved.

## Development

```bash
# Clone the repo
git clone https://github.com/fefeding/pptx-parser.git
cd pptx-parser

# Install dependencies
npm install

# Development mode
npm run dev

# Build
npm run build

# Run tests
npm test
```

The VSCode extension (`vscode/`) builds against the same source via aliases and ships its own conversion end-to-end check:

```bash
cd vscode
npm run verify:convert   # test-sample.pptx -> docx/pdf/md/html + command-path (31 assertions)
```

## TypeScript

This package includes built-in TypeScript definitions. All interfaces and types are exported from the package entry.

## Browser Support

- Chrome >= 80
- Firefox >= 75
- Edge >= 80
- Safari >= 14

## AI Skills

This repository ships a ready-to-use skill for AI coding assistants under [`skills/pptx-parser/`](skills/pptx-parser). It is also published inside the npm tarball (the `skills` entry in `package.json` `files`), so any project depending on `@fefeding/ppt-parser` gets it.

The skill documents the exact contract for **parsing PPTX to HTML / JSON / standard JSON, generating or editing PPTX from JSON, and fixing OOXML compliance issues** — with copy-paste element recipes, a full field reference, and a list of real pitfalls (e.g. `tableCellInsets` is not valid OOXML, `a:lnTlToBr` is itself a line, `tableStyleId` must have a matching definition in `tableStyles.xml`).

```
skills/pptx-parser/
├── SKILL.md                 # entry point: capability matrix, quick start, verification workflow, known limits
├── references/
│   ├── api.md               # every exported API: signatures, options, return shapes
│   ├── json-schema.md       # PptxDocument field contract + unit conversions
│   ├── cookbook.md          # element recipes (text/shape/image/table/chart/group/diagram/media/...)
│   └── ooxml-pitfalls.md    # real "silently ignored by PowerPoint/WPS" cases + self-check checklist
└── scripts/
    ├── pptx-info.mjs        # print file overview (pages, elements, text, metadata, charts)
    ├── pptx-to-html.mjs     # render a self-contained HTML (needs jsdom in Node)
    └── json-to-pptx.mjs     # JSON → PPTX, with --check round-trip self-check
```

Point your AI assistant at `skills/pptx-parser/SKILL.md` (or configure it as a skill) whenever you need to preview, extract, generate, or modify PPTX programmatically.

## License

[MIT](LICENSE)

## Acknowledgements

Inspired by the [pptxjs](https://github.com/meshesha/pptxjs) project. Thanks to the original authors for the foundational architecture.
