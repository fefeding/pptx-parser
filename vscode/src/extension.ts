import * as vscode from 'vscode';
import { statSync } from 'node:fs';
import * as nodePath from 'node:path';
import { PDFDocument } from 'pdf-lib';
import { PptxCustomDocument } from './pptx-document';
import { inspectPackage, formatPackageReport, exportSemanticJson } from './inspect';
import { CONVERT_TARGETS, convertPptxBytes, isPptxPath } from './convert';
import type { ConvertTargetMeta } from './convert';
import type { EditorMode, HostToWebview, ViewerConfig, WebviewToHost } from './protocol';

const VIEW_TYPE = 'pptx-parser.pptxEditor';

/**
 * Localized host-side string. `vscode.l10n.t` echoes the key back when no bundle is installed
 * (or the locale is untranslated), so the English fallback is kept as a second argument.
 */
function loc(key: string, fallback: string, ...args: string[]): string {
  const value = vscode.l10n.t(key, ...args);
  return !value || value === key ? fallback.replace('{0}', args[0] ?? '') : value;
}

/** Viewer settings are stored in VS Code configuration so they survive window reloads. */
function viewerConfig(): ViewerConfig {
  const cfg = vscode.workspace.getConfiguration('pptxViewer');
  return { grid: !!cfg.get<boolean>('grid'), snap: cfg.get<boolean>('snap', true) !== false };
}

/** Preserve the setting's existing scope so workspace values are not silently overridden. */
function configTargetFor(cfg: vscode.WorkspaceConfiguration, key: string): vscode.ConfigurationTarget {
  const inspected = cfg.inspect<boolean>(key);
  if (inspected?.workspaceFolderValue !== undefined) return vscode.ConfigurationTarget.WorkspaceFolder;
  if (inspected?.workspaceValue !== undefined) return vscode.ConfigurationTarget.Workspace;
  return vscode.ConfigurationTarget.Global;
}

function getNonce(): string {
  let text = '';
  const possible = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  for (let i = 0; i < 32; i++) {
    text += possible.charAt(Math.floor(Math.random() * possible.length));
  }
  return text;
}

/**
 * Cache-busting query for a local webview asset: VS Code caches resources by URL, so a rebuilt
 * bundle with an unchanged path would keep serving the old JS to already-open panels. Appending
 * the file's mtime makes the URL change whenever the bundle changes, forcing a fresh load.
 */
function assetVersion(extensionUri: vscode.Uri, relPath: string): string {
  try {
    return `?v=${statSync(nodePath.join(extensionUri.fsPath, relPath)).mtimeMs}`;
  } catch {
    return '';
  }
}

class PptxEditorProvider implements vscode.CustomEditorProvider<PptxCustomDocument> {
  public static readonly viewType = VIEW_TYPE;

  private readonly _onDidChangeCustomDocument = new vscode.EventEmitter<
    vscode.CustomDocumentEditEvent<PptxCustomDocument> | vscode.CustomDocumentContentChangeEvent<PptxCustomDocument>
  >();
  public readonly onDidChangeCustomDocument = this._onDidChangeCustomDocument.event;

  /** The currently focused document (used by commands like "Export Copy"). */
  private _activeDoc: PptxCustomDocument | undefined;

  /** The webview panel of the currently focused document (so title-bar commands can message it). */
  private _activePanel: vscode.WebviewPanel | undefined;

  /** Per-panel "serialize now, before saving" handshakes (keyed by panel to avoid cross-document races). */
  private readonly _pendingFlushes = new Map<vscode.WebviewPanel, { promise: Promise<boolean>; resolve: (ok: boolean) => void }>();

  /** All open PPTX documents (for external-change detection). */
  private readonly _openDocs = new Set<PptxCustomDocument>();
  /** Every open panel, so configuration updates reach background editors too. */
  private readonly _panels = new Map<PptxCustomDocument, vscode.WebviewPanel>();
  /** Last time we wrote each document, so our own save doesn't trigger a reload prompt. */
  private readonly _savedAt = new Map<string, number>();

  constructor(private readonly context: vscode.ExtensionContext) {
    // Creation events are irrelevant (we only care about already-open documents).
    const watcher = vscode.workspace.createFileSystemWatcher('**/*.pptx', true, false, false);
    context.subscriptions.push(
      watcher,
      watcher.onDidChange((uri) => void this.reloadExternalChange(uri)),
      watcher.onDidDelete((uri) => void this.handleExternalDelete(uri))
    );
  }

  async openCustomDocument(
    uri: vscode.Uri,
    _openContext: vscode.CustomDocumentOpenContext,
    _token: vscode.CancellationToken
  ): Promise<PptxCustomDocument> {
    const document = await PptxCustomDocument.create(uri);
    this._openDocs.add(document);

    // Notify the editor when document content changes (for dirty indicator / save prompt)
    document.onDidChange(() => this._onDidChangeCustomDocument.fire({ document }));
    document.onDidRevert(() => this._onDidChangeCustomDocument.fire({ document }));
    document.onDidSave(() => this._onDidChangeCustomDocument.fire({ document }));
    return document;
  }

  async resolveCustomEditor(
    document: PptxCustomDocument,
    webviewPanel: vscode.WebviewPanel,
    _token: vscode.CancellationToken
  ): Promise<void> {
    webviewPanel.webview.options = {
      enableScripts: true,
      enableCommandUris: false,
      localResourceRoots: [this.context.extensionUri]
    };
    const nonce = getNonce();
    webviewPanel.webview.html = this.getWebviewHtml(webviewPanel.webview, nonce);

    // Not every host fires onDidChangeViewState when a panel opens. Register right away so
    // title-bar / ribbon commands can resolve the active document on the first click.
    this._activeDoc = document;
    this._activePanel = webviewPanel;
    this._panels.set(document, webviewPanel);
    this.syncContext();
    this.pushConfig(webviewPanel);
    webviewPanel.onDidDispose(() => {
      this._openDocs.delete(document);
      this._panels.delete(document);
      this._savedAt.delete(document.uri.fsPath);
      // Release any save handshake waiting on this panel so a save never hangs after close.
      this.resolveFlush(webviewPanel, false);
      if (this._activePanel === webviewPanel) {
        this._activePanel = undefined;
        this._activeDoc = undefined;
      }
    });

    webviewPanel.onDidChangeViewState((e) => {
      if (e.webviewPanel.active) {
        this._activeDoc = document;
        this._activePanel = webviewPanel;
        this.syncContext();
        this.pushConfig(webviewPanel);
      }
    });

    const send = (msg: HostToWebview) => webviewPanel.webview.postMessage(msg);
    // 首次发送与 webview 的 ready 响应都会触发 sendInit；这一对只发一次，避免二次解析/重置编辑态。
    // 但 revert / 外部文件变更必须强制重发，否则 webview 仍持有编辑中的字节，下一次保存会把编辑写回去。
    let initSent = false;
    const sendInit = async (force = false) => {
      if (initSent && !force) return;
      initSent = true;
      const s = document.snapshot();
      send({
        type: 'init',
        mode: s.mode,
        originalBytes: s.originalBytes,
        bytes: s.bytes,
        chartLibs: this.chartLibUris(webviewPanel.webview),
        nonce,
        title: document.uri.path.split('/').pop() || 'presentation.pptx',
        dirty: document.isDirty,
        locale: vscode.env.language,
        config: viewerConfig()
      });
    };

    // Surface the host's real dirty state so the webview's dot matches VS Code's own save/revert.
    // The webview no longer implements saving (VS Code handles Ctrl+S / File › Save), so the
    // authoritative dirty flag lives here and is pushed down on every change.
    document.onDidSave(() => {
      this._savedAt.set(document.uri.fsPath, Date.now());
      send({ type: 'saved' });
    });
    document.onDidRevert(() => {
      void sendInit(true);
      send({ type: 'reverted' });
    });

    // Register listener before sending, so the webview never misses a message if the host throws
    webviewPanel.webview.onDidReceiveMessage(async (message: WebviewToHost) => {
      try {
        switch (message.type) {
          case 'ready':
            await sendInit();
            break;
          case 'setMode':
            document.mode = message.mode;
            // Keep the `pptx:editing` context key in sync with the active document's mode.
            if (this._activeDoc === document) this.syncContext();
            break;
          case 'sync':
            document.setBytes(message.bytes);
            document.setDirty(message.dirty);
            // 不在此释放保存握手：syncBytes 若正在序列化会把新编辑排队，
            // 第一条 sync 携带的是旧快照。握手只认 webview 排空队列后的 flushDone。
            break;
          case 'flushDone':
            this.resolveFlush(webviewPanel, true);
            break;
          case 'syncError':
            // Never let a timeout fall back to stale bytes: abort the write instead.
            this.resolveFlush(webviewPanel, false);
            send({ type: 'info', kind: 'error', message: message.message });
            break;
          case 'config': {
            const cfg = vscode.workspace.getConfiguration('pptxViewer');
            if (message.patch.grid !== undefined) {
              await cfg.update('grid', message.patch.grid, configTargetFor(cfg, 'grid'));
            }
            if (message.patch.snap !== undefined) {
              await cfg.update('snap', message.patch.snap, configTargetFor(cfg, 'snap'));
            }
            break;
          }
          case 'save':
            // 走 VS Code 标准保存：它会调用 saveCustomDocument（含保存前的 flush 握手），
            // 并正确清除标题栏的未保存标记。直接 document.save() 会绕过 VS Code，导致
            // 标题栏仍显示未保存。写盘完成后 onDidSave 会把 `saved` 推回 webview。
            await vscode.commands.executeCommand('workbench.action.files.save');
            break;
          case 'saveAs':
            await this.saveAs(document, message.bytes);
            break;
          case 'exportImage':
            await this.saveImageFile(document, message);
            break;
          case 'exportImages':
            await this.saveImageFiles(document, message);
            break;
          case 'exportPdf':
            await this.savePdf(document, message);
            break;
          case 'convert':
            // Ribbon button: always convert the document this panel belongs to, never
            // guess from activeTextEditor (which may be a different file).
            await this.convertUri(document.uri);
            break;
          case 'convertTo':
            // Ribbon one-click export: convert this panel's document straight to the given format.
            await this.convertUri(document.uri, message.target);
            break;
          case 'revert':
            await document.revert();
            await sendInit(true);
            send({ type: 'info', kind: 'info', message: loc('extension.reloaded', 'Reloaded') });
            break;
          case 'error':
            send({ type: 'info', kind: 'error', message: message.message });
            break;
        }
      } catch (err: any) {
        send({ type: 'info', kind: 'error', message: err?.message || String(err) });
      }
    });

    // First send: failures only show a toast in the webview; don't let the entire editor stall on an empty view
    try {
      await sendInit();
    } catch (err: any) {
      send({ type: 'info', kind: 'error', message: loc('extension.initFailed', 'Initialization failed: {0}', String(err?.message || err)) });
    }
  }

  // ---- CustomEditorProvider required methods ----
  /**
   * Edits are pushed to the host with a 350ms debounce plus async PPTX serialization. Without
   * this handshake, Ctrl+S right after an edit can save the *previous* bytes (e.g. an animation
   * added a moment ago is absent after reopening). Ask the webview to flush and wait for its
   * `sync` reply (bounded by a timeout so saving never hangs).
   */
  /** Resolves `false` when the webview could not serialize (or did not reply in time). */
  private flushPendingSync(document: PptxCustomDocument): Promise<boolean> {
    // Resolve the panel from the document itself — a background editor can be saved too, and
    // relying on _activeDoc/_activePanel would silently skip its in-flight edits.
    const panel = this._panels.get(document);
    if (!panel) return Promise.resolve(true);

    // Reuse an in-flight handshake for the same panel so concurrent saves cannot clobber each
    // other's resolver (the old single-slot _pendingFlush dropped the first waiter).
    const existing = this._pendingFlushes.get(panel);
    if (existing) return existing.promise;

    let timer: ReturnType<typeof setTimeout>;
    let resolve!: (ok: boolean) => void;
    const promise = new Promise<boolean>((r) => {
      timer = setTimeout(() => this.resolveFlush(panel, false), 2000);
      resolve = (ok) => {
        clearTimeout(timer);
        r(ok);
      };
    });
    this._pendingFlushes.set(panel, { promise, resolve });
    void panel.webview.postMessage({ type: 'flush' } as HostToWebview);
    return promise;
  }

  /** Release the save handshake belonging to a specific panel (no-op when none is pending). */
  private resolveFlush(panel: vscode.WebviewPanel, ok: boolean): void {
    const entry = this._pendingFlushes.get(panel);
    if (!entry) return;
    this._pendingFlushes.delete(panel);
    entry.resolve(ok);
  }

  async saveCustomDocument(document: PptxCustomDocument, _token: vscode.CancellationToken): Promise<void> {
    if (!(await this.flushPendingSync(document))) throw new Error('无法序列化最新编辑，已取消保存');
    await document.save();
  }
  async saveCustomDocumentAs(
    document: PptxCustomDocument,
    target: vscode.Uri,
    _token: vscode.CancellationToken
  ): Promise<void> {
    // VS Code calls this directly for File › Save As (it does not go through the webview 'save'
    // message), so flush the debounced edits here as well or the copy misses the latest changes.
    if (!(await this.flushPendingSync(document))) throw new Error('无法序列化最新编辑，已取消另存为');
    await document.save(target);
  }
  async revertCustomDocument(document: PptxCustomDocument, _token: vscode.CancellationToken): Promise<void> {
    await document.revert();
  }
  async backupCustomDocument(
    document: PptxCustomDocument,
    context: vscode.CustomDocumentBackupContext,
    _token: vscode.CancellationToken
  ): Promise<vscode.CustomDocumentBackup> {
    await document.backup(context.destination);
    return {
      id: context.destination.toString(),
      delete: () => {
        vscode.workspace.fs.delete(context.destination).then(
          () => undefined,
          () => undefined
        );
      }
    };
  }

  private async saveAs(document: PptxCustomDocument, bytes?: string | null): Promise<void> {
    const uri = await vscode.window.showSaveDialog({
      defaultUri: document.uri,
      saveLabel: loc('extension.exportCopy', 'Export Copy'),
      filters: { 'PowerPoint': ['pptx'] }
    });
    if (!uri) return;
    // Adopt the webview's latest bytes when provided, then export (saving to another
    // targetUri intentionally leaves the dirty flag untouched)
    if (bytes) document.setBytes(bytes);
    await document.save(uri);
    vscode.window.showInformationMessage(loc('extension.exported', 'Exported copy: {0}', uri.fsPath));
  }

  // ---- Export targets (PNG / PDF): the webview renders slides offscreen, the host writes files ----

  private async saveImageFile(
    document: PptxCustomDocument,
    msg: { bytes: string; suggestedName: string }
  ): Promise<void> {
    const uri = await vscode.window.showSaveDialog({
      defaultUri: vscode.Uri.joinPath(document.uri, '..', msg.suggestedName || 'slide.png'),
      filters: { 'PNG': ['png'] }
    });
    if (!uri) return;
    await vscode.workspace.fs.writeFile(uri, Buffer.from(msg.bytes, 'base64'));
    vscode.window.showInformationMessage(loc('extension.imageSaved', 'Image saved: {0}', uri.fsPath));
  }

  private async saveImageFiles(
    document: PptxCustomDocument,
    msg: { images: { name: string; bytes: string }[] }
  ): Promise<void> {
    const folders = await vscode.window.showOpenDialog({
      canSelectFiles: false,
      canSelectFolders: true,
      canSelectMany: false,
      defaultUri: vscode.Uri.joinPath(document.uri, '..'),
      openLabel: loc('extension.chooseFolder', 'Choose Folder')
    });
    if (!folders?.length) return;
    const dir = folders[0];
    for (const img of msg.images) {
      await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(dir, img.name), Buffer.from(img.bytes, 'base64'));
    }
    vscode.window.showInformationMessage(
      loc('extension.imagesSaved', 'Saved {0} images to {1}', String(msg.images.length), dir.fsPath)
    );
  }

  private async savePdf(
    document: PptxCustomDocument,
    msg: { images: { bytes: string }[]; widthPx: number; heightPx: number; suggestedName: string }
  ): Promise<void> {
    if (!msg.images?.length) return;
    const pdf = await PDFDocument.create();
    // px → pt (1px = 0.75pt, the same conversion the parser uses elsewhere)
    const w = (msg.widthPx || 1280) * 0.75;
    const h = (msg.heightPx || 720) * 0.75;
    for (const img of msg.images) {
      const embedded = await pdf.embedPng(Buffer.from(img.bytes, 'base64'));
      const page = pdf.addPage([w, h]);
      page.drawImage(embedded, { x: 0, y: 0, width: w, height: h });
    }
    const uri = await vscode.window.showSaveDialog({
      defaultUri: vscode.Uri.joinPath(document.uri, '..', msg.suggestedName || 'slides.pdf'),
      filters: { 'PDF': ['pdf'] }
    });
    if (!uri) return;
    await vscode.workspace.fs.writeFile(uri, Buffer.from(await pdf.save()));
    vscode.window.showInformationMessage(loc('extension.pdfSaved', 'PDF saved: {0}', uri.fsPath));
  }

  public async revertActive(): Promise<void> {
    if (this._activeDoc) await this._activeDoc.revert();
  }
  public async exportActive(): Promise<void> {
    if (this._activeDoc) await this.saveAs(this._activeDoc);
  }

  /** 刷新编辑器标题栏切换所需的上下文键（pptx:editing）。 */
  private syncContext(): void {
    void vscode.commands.executeCommand('setContext', 'pptx:editing', this._activeDoc?.mode === 'edit');
  }

  /** 标题栏「预览 / 编辑」命令：把模式推给当前活动的 webview。 */
  public async setActiveMode(mode: EditorMode): Promise<void> {
    const doc = this._activeDoc;
    if (!doc) return;
    doc.mode = mode;
    this.syncContext();
    await this._activePanel?.webview.postMessage({ type: 'setMode', mode } as HostToWebview);
  }

  /** 标题栏切换按钮：在预览 / 编辑之间翻转当前活动文档的模式。 */
  public async toggleActiveMode(): Promise<void> {
    const doc = this._activeDoc;
    if (!doc) return;
    await this.setActiveMode(doc.mode === 'edit' ? 'preview' : 'edit');
  }

  /** Push configuration changes (including changes made in Settings UI) to the active editor. */
  public pushConfig(target?: vscode.WebviewPanel): void {
    const config = viewerConfig();
    const message = { type: 'config', config } as HostToWebview;
    if (target) { target.webview.postMessage(message); return; }
    for (const panel of this._panels.values()) panel.webview.postMessage(message);
  }

  /** A deleted file cannot be reverted from disk; warn but keep the in-memory document. */
  private async handleExternalDelete(uri: vscode.Uri): Promise<void> {
    if (uri.path.includes('/node_modules/')) return;
    const doc = Array.from(this._openDocs).find((d) => d.uri.fsPath === uri.fsPath);
    if (!doc) return;
    const name = uri.fsPath.split(/[\\/]/).pop() || uri.fsPath;
    void vscode.window.showWarningMessage(loc('extension.fileDeleted', '"{0}" was deleted from disk. Save As to keep your changes.', name));
  }

  /** Re-read a file changed on disk when the matching editor is open and has no unsaved edits. */
  private async reloadExternalChange(uri: vscode.Uri): Promise<void> {
    if (uri.path.includes('/node_modules/')) return;
    const key = uri.fsPath;
    const doc = Array.from(this._openDocs).find((d) => d.uri.fsPath === key);
    if (!doc || doc.isDirty) return;
    if (Date.now() - (this._savedAt.get(key) || 0) < 2000) return;
    const name = key.split(/[\\/]/).pop() || key;
    const reload = loc('extension.reloadChanged', 'Reload "{0}"? The file changed on disk.', name);
    const reloadLabel = loc('extension.reload', 'Reload');
    const keepLabel = loc('extension.keepCurrent', 'Keep current');
    const choice = await vscode.window.showInformationMessage(reload, reloadLabel, keepLabel);
    if (choice !== reloadLabel) return;
    await doc.revert();
  }

  // ---- Document format conversion (PPTX -> docx / pdf / md / html) ----

  /**
   * Convert a PPTX file into another document format.
   *
   * `uri` comes from the Explorer / editor context menus. When invoked from the command
   * palette or the ribbon we fall back to the active custom editor first (a custom editor
   * has no activeTextEditor) and then to the active text editor. For the active custom
   * editor we use its in-memory bytes so unsaved edits are reflected in the output.
   */
  /** Resolve the PPTX bytes to inspect: active editor (incl. unsaved edits) or a file on disk. */
  private async inspectBytes(uri?: vscode.Uri): Promise<{ bytes: Uint8Array; name: string } | null> {
    const active = this._activeDoc;
    const target = uri || active?.uri || vscode.window.activeTextEditor?.document.uri;
    if (!target) {
      vscode.window.showInformationMessage(loc('extension.pickInspect', 'Open a PPTX file or select one in the Explorer to inspect it.'));
      return null;
    }
    if (!isPptxPath(target.path)) {
      vscode.window.showWarningMessage(loc('extension.inspectUnsupported', 'Only .pptx files can be inspected.'));
      return null;
    }
    const fromMemory = !!active && target.toString() === active.uri.toString();
    if (fromMemory && active && !(await this.flushPendingSync(active))) {
      throw new Error('无法序列化最新编辑，已取消检查');
    }
    const bytes = fromMemory && active ? active.currentBytes : await vscode.workspace.fs.readFile(target);
    const name = target.path.split(/[\\/]/).pop() || 'presentation.pptx';
    return { bytes, name };
  }

  /** Inspect OOXML package parts in an untitled text document. */
  public async inspectPackage(uri?: vscode.Uri): Promise<void> {
    try {
      const src = await this.inspectBytes(uri);
      if (!src) return;
      const result = await inspectPackage(src.bytes);
      const doc = await vscode.workspace.openTextDocument({
        language: 'markdown',
        content: `<!-- ${src.name} -->\n\n${formatPackageReport(result)}`
      });
      await vscode.window.showTextDocument(doc, { preview: true });
    } catch (e: any) {
      vscode.window.showErrorMessage(loc('extension.inspectFailed', 'Failed to inspect PPTX: {0}', String(e?.message || e)));
    }
  }

  /** Export the semantic JSON document for diagnostics / diffing. */
  public async exportJson(uri?: vscode.Uri): Promise<void> {
    try {
      const src = await this.inspectBytes(uri);
      if (!src) return;
      const json = await exportSemanticJson(src.bytes);
      const doc = await vscode.workspace.openTextDocument({ language: 'json', content: json });
      await vscode.window.showTextDocument(doc, { preview: true });
    } catch (e: any) {
      vscode.window.showErrorMessage(loc('extension.inspectFailed', 'Failed to inspect PPTX: {0}', String(e?.message || e)));
    }
  }

  public async convertUri(uri?: vscode.Uri, forcedTarget?: string): Promise<void> {
    const active = this._activeDoc;
    const target = uri || active?.uri || vscode.window.activeTextEditor?.document.uri;
    if (!target) {
      vscode.window.showInformationMessage(
        loc('extension.pickConvert', 'Open a PPTX file or select one in the Explorer to convert it.')
      );
      return;
    }
    if (!isPptxPath(target.path)) {
      vscode.window.showWarningMessage(
        loc('extension.unsupported', 'Document conversion currently supports .pptx files only.')
      );
      return;
    }

    const sourceName = target.path.split('/').pop() || 'presentation.pptx';
    const base = sourceName.replace(/\.[^.]+$/, '');

    // Ribbon 一键导出：跳过格式选择器，直接解析目标元数据
    let meta: ConvertTargetMeta | undefined;
    if (forcedTarget) {
      meta = CONVERT_TARGETS.find((m) => m.id === forcedTarget);
      if (!meta) return;
    } else {
      const items = CONVERT_TARGETS.map((m) => ({ label: loc(m.labelKey, m.label), meta: m }));
      const picked = await vscode.window.showQuickPick(items, {
        placeHolder: loc('extension.convertTo', 'Convert "{0}" to which format?', sourceName),
        title: loc('extension.convertTitle', 'PPTX: Convert Document Format')
      });
      if (!picked) return;
      meta = picked.meta;
    }
    await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Notification, title: loc('extension.converting', 'Converting document…') },
      async () => {
        try {
          const fromMemory = !!active && target.toString() === active.uri.toString();
          // Ribbon 导出走内存字节：先做 flush 握手，避免 350ms 防抖内的最新编辑没进快照。
          if (fromMemory && active && !(await this.flushPendingSync(active))) {
            throw new Error('无法序列化最新编辑，已取消转换');
          }
          const bytes = fromMemory
            ? Uint8Array.from(Buffer.from(active!.snapshot().bytes, 'base64'))
            : await vscode.workspace.fs.readFile(target);
          const result = await convertPptxBytes(bytes, meta.id, base);
          const dir = target.path.replace(/[^/]+$/, '');
          const outUri = await vscode.window.showSaveDialog({
            defaultUri: target.with({ path: dir + base + '.' + meta.ext }),
            saveLabel: loc('extension.saveResult', 'Save converted file'),
            filters: meta.filters
          });
          if (!outUri) return;
          const output = typeof result === 'string' ? new TextEncoder().encode(result) : result;
          await vscode.workspace.fs.writeFile(outUri, output);
          vscode.window.showInformationMessage(
            loc('extension.converted', 'Converted and saved: {0}', outUri.fsPath)
          );
        } catch (err: any) {
          vscode.window.showErrorMessage(
            loc('extension.convertFailed', 'Conversion failed: {0}', String(err?.message || err))
          );
        }
      }
    );
  }

  /** Chart libs are sent as URIs so the webview can load them only for files with charts. */
  private chartLibUris(webview: vscode.Webview): { echarts: string; echartsGl: string } {
    const uri = (rel: string) => webview.asWebviewUri(
      vscode.Uri.joinPath(this.context.extensionUri, 'media', rel)
    ).with({ query: assetVersion(this.context.extensionUri, `media/${rel}`).replace(/^\?/, '') }).toString();
    return { echarts: uri('echarts.min.js'), echartsGl: uri('echarts-gl.min.js') };
  }

  private getWebviewHtml(webview: vscode.Webview, nonce: string): string {
    const scriptUri = webview.asWebviewUri(
      vscode.Uri.joinPath(this.context.extensionUri, 'dist', 'webview.js')
    ).with({ query: assetVersion(this.context.extensionUri, 'dist/webview.js').replace(/^\?/, '') });
    // Base layout skeleton (.block/.content etc.) now comes from the parser's styles.global,
    // injected by the webview via ensureGlobalStyles().
    const csp = [
      `default-src 'none';`,
      `img-src ${webview.cspSource} data: blob:;`,
      `media-src ${webview.cspSource} data: blob:;`,
      `style-src ${webview.cspSource} 'unsafe-inline';`,
      // 'unsafe-eval' is required by echarts-gl: it uses new Function() to parse expr() expressions,
      // otherwise 3D charts throw "Invalid expression." (CSP blocks it and the real cause is swallowed by catch)
      `script-src 'nonce-${nonce}' 'unsafe-eval' ${webview.cspSource};`
    ].join(' ');
    return `<!DOCTYPE html>
<html lang="${vscode.env.language}">
<head>
<meta charset="utf-8" />
<meta http-equiv="Content-Security-Policy" content="${csp}" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>PPTX Editor</title>
</head>
<body>
<div id="app"></div>
<script nonce="${nonce}" src="${scriptUri}"></script>
</body>
</html>`;
  }
}

export function activate(context: vscode.ExtensionContext): void {
  const provider = new PptxEditorProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(VIEW_TYPE, provider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false
    })
  );

  // Seed `pptx:editing` with a concrete boolean so the context key is never undefined.
  void vscode.commands.executeCommand('setContext', 'pptx:editing', false);

  context.subscriptions.push(
    vscode.workspace.onDidChangeConfiguration((e) => {
      if (e.affectsConfiguration('pptxViewer')) provider.pushConfig();
    })
  );

  context.subscriptions.push(
    vscode.commands.registerCommand('pptx-parser.revert', () => provider.revertActive()),
    vscode.commands.registerCommand('pptx-parser.exportCopy', () => provider.exportActive()),
    vscode.commands.registerCommand('pptx-parser.viewMode', () => provider.setActiveMode('preview')),
    vscode.commands.registerCommand('pptx-parser.editMode', () => provider.setActiveMode('edit')),
    vscode.commands.registerCommand('pptx-parser.toggleMode', () => provider.toggleActiveMode()),
    vscode.commands.registerCommand('pptx-parser.convert', (uri?: vscode.Uri) => provider.convertUri(uri)),
    vscode.commands.registerCommand('pptx-parser.inspectPackage', (uri?: vscode.Uri) => provider.inspectPackage(uri)),
    vscode.commands.registerCommand('pptx-parser.exportJson', (uri?: vscode.Uri) => provider.exportJson(uri))
  );
}

export function deactivate(): void {
  // no-op
}
