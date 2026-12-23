import * as vscode from "vscode";
import * as fs from "fs";
import * as path from "path";
import { formatWindowsCommand } from "./commandLine";
import { LaunchDeduplicator, launchKey } from "./launchDeduplicator";
import {
  resolveWpsLaunchPlan,
  type LaunchPlanResult,
  type LaunchStatus,
  type WpsLaunchPlan,
} from "./wpsDiscovery";
import { launchWpsProcess } from "./wpsProcess";

const VIEW_TYPE = "wps-office-viewer.officeDoc";
const OUTPUT_CHANNEL_NAME = "WPS Office Viewer";

let output: vscode.OutputChannel | undefined;
const recentLaunches = new LaunchDeduplicator();

function log(message: string): void {
  if (!output) {
    return;
  }
  output.appendLine(`[${new Date().toISOString()}] ${message}`);
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function planSummary(plan: WpsLaunchPlan): string {
  return [
    `启动方式：${plan.description}`,
    `程序：${plan.executable}`,
    `命令：${formatWindowsCommand(plan.executable, plan.args)}`,
  ].join("\n");
}

function getNonce(): string {
  let t = "";
  const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
  for (let i = 0; i < 32; i++) {
    t += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return t;
}

function getActiveOfficeFile(): vscode.Uri | undefined {
  const tab = vscode.window.tabGroups.activeTabGroup.activeTab;
  if (tab?.input instanceof vscode.TabInputCustom && tab.input.viewType === VIEW_TYPE) {
    return tab.input.uri;
  }
  return vscode.window.activeTextEditor?.document.uri;
}

function configurationPath(): string {
  return vscode.workspace.getConfiguration("wpsOfficeViewer").get<string>("wpsOffice6Path", "") ?? "";
}

function isFile(candidate: string): boolean {
  try {
    return fs.statSync(candidate).isFile();
  } catch {
    return false;
  }
}

/** Accept office6 itself, its version parent, or wps.exe directly. */
function isUsableWpsSelection(selected: string): boolean {
  if (path.basename(selected).toLowerCase() === "wps.exe") {
    return isFile(selected);
  }
  return isFile(path.join(selected, "wps.exe")) || isFile(path.join(selected, "office6", "wps.exe"));
}

/**
 * Ask the user for a WPS directory and persist it at the right settings scope.
 * Returns true when a valid path was saved.
 */
async function pickAndSaveWpsPath(): Promise<boolean> {
  const picked = await vscode.window.showOpenDialog({
    canSelectFiles: true,
    canSelectFolders: true,
    canSelectMany: false,
    openLabel: "选择 WPS 安装目录",
    title: "选择 WPS 的 office6 文件夹，或其上级版本目录（必须包含 wps.exe）",
  });
  if (!picked || picked.length === 0) {
    return false;
  }

  const selected = picked[0].fsPath;
  if (!isUsableWpsSelection(selected)) {
    void vscode.window.showErrorMessage(
      `所选位置不是可用的 WPS 目录：${selected}。请选择包含 wps.exe 的 office6 文件夹，或包含 office6 的版本目录。`
    );
    return false;
  }

  const config = vscode.workspace.getConfiguration("wpsOfficeViewer");
  const inspected = config.inspect<string>("wpsOffice6Path");
  let target = vscode.ConfigurationTarget.Global;
  if (inspected?.workspaceFolderValue !== undefined) {
    target = vscode.ConfigurationTarget.WorkspaceFolder;
  } else if (inspected?.workspaceValue !== undefined) {
    target = vscode.ConfigurationTarget.Workspace;
  }

  try {
    await config.update("wpsOffice6Path", selected, target);
    log(`Saved wpsOfficeViewer.wpsOffice6Path = ${selected}`);
    void vscode.window.showInformationMessage(`已保存 WPS 路径：${selected}`);
    return true;
  } catch (error) {
    void vscode.window.showErrorMessage(`保存 WPS 路径失败：${errorMessage(error)}`);
    return false;
  }
}

interface EditorEntry {
  uri: vscode.Uri;
  nonce: string;
  status: LaunchStatus;
  generation: number;
}

class OfficeDocEditorProvider implements vscode.CustomReadonlyEditorProvider {
  private readonly entries = new Map<vscode.WebviewPanel, EditorEntry>();

  constructor(private readonly context: vscode.ExtensionContext) {}

  async openCustomDocument(
    uri: vscode.Uri,
    _openContext: vscode.CustomDocumentOpenContext,
    _token: vscode.CancellationToken
  ): Promise<vscode.CustomDocument> {
    return { uri, dispose: () => {} };
  }

  async resolveCustomEditor(
    document: vscode.CustomDocument,
    webviewPanel: vscode.WebviewPanel,
    _token: vscode.CancellationToken
  ): Promise<void> {
    const uri = document.uri;
    webviewPanel.webview.options = {
      enableScripts: true,
      localResourceRoots: [this.context.extensionUri],
    };

    const entry: EditorEntry = {
      uri,
      nonce: getNonce(),
      status: { state: "checking", message: "正在检测并启动 WPS…" },
      generation: 0,
    };
    this.entries.set(webviewPanel, entry);

    webviewPanel.webview.html = this.renderHtml(uri, entry.nonce, entry.status, webviewPanel.webview.cspSource);

    webviewPanel.webview.onDidReceiveMessage((message) => {
      if (message?.type === "launchAgain") {
        void this.launch(webviewPanel);
      } else if (message?.type === "reveal") {
        void vscode.commands.executeCommand("revealFileInOS", uri);
      } else if (message?.type === "selectWpsPath") {
        void this.selectWpsPath(webviewPanel);
      } else if (message?.type === "redetect") {
        this.redetect(webviewPanel);
      } else if (message?.type === "copyDiagnostics") {
        void this.copyDiagnostics(webviewPanel);
      } else if (message?.type === "showLog") {
        output?.show(true);
      }
    });

    webviewPanel.onDidDispose(() => {
      this.entries.delete(webviewPanel);
    });

    const launchOnOpen = vscode.workspace.getConfiguration("wpsOfficeViewer").get<boolean>("launchOnOpen", true);
    if (!launchOnOpen) {
      this.updateStatus(webviewPanel, entry, {
        state: "idle",
        message: "已关闭打开文档时自动启动（wpsOfficeViewer.launchOnOpen）。可点击“再次用 WPS 打开”。",
      });
      return;
    }

    void this.launch(webviewPanel);
  }

  private updateStatus(panel: vscode.WebviewPanel, entry: EditorEntry, status: LaunchStatus): void {
    entry.status = status;
    void panel.webview.postMessage({ type: "status", status }).then(undefined, (error) => {
      log(`Failed to update webview status: ${errorMessage(error)}`);
    });
  }

  private async launch(panel: vscode.WebviewPanel): Promise<void> {
    const entry = this.entries.get(panel);
    if (!entry) {
      return;
    }

    const key = launchKey(entry.uri.fsPath);
    if (!recentLaunches.tryBegin(key)) {
      log(`Ignored duplicate WPS launch request for ${entry.uri.fsPath}`);
      this.updateStatus(panel, entry, {
        state: "duplicate",
        message: "该文档刚刚已请求 WPS 打开，已忽略重复启动。",
        detail: recentLaunches.detail(key),
      });
      return;
    }

    const generation = ++entry.generation;
    const isCurrent = (): boolean => this.entries.get(panel) === entry && entry.generation === generation;
    const update = (status: LaunchStatus): void => {
      if (isCurrent()) {
        this.updateStatus(panel, entry, status);
      }
    };

    update({ state: "checking", message: "正在查找 WPS…" });

    let discovery: LaunchPlanResult;
    try {
      discovery = await resolveWpsLaunchPlan(entry.uri.fsPath, { configuredPath: configurationPath() });
    } catch (error) {
      const message = `检测 WPS 时出错：${errorMessage(error)}`;
      log(message);
      recentLaunches.forget(key);
      update({ state: "failed", message });
      return;
    }
    if (!isCurrent()) {
      return;
    }
    for (const note of discovery.ok ? discovery.notes : discovery.details) {
      log(`Discovery: ${note}`);
    }
    if (!discovery.ok) {
      log(`No usable WPS launch plan: ${discovery.message}`);
      recentLaunches.forget(key);
      update({
        state: "failed",
        message: discovery.message,
        detail: discovery.details.length > 0 ? discovery.details.join("\n") : undefined,
      });
      return;
    }

    const plan = discovery.plan;
    const summary = planSummary(plan);
    recentLaunches.setDetail(key, summary);
    log(`Resolved WPS launch plan [${plan.source}]: ${plan.description}`);
    update({
      state: "checking",
      message: `已找到 WPS（${plan.description}），正在启动…`,
      detail: summary,
    });

    await launchWpsProcess(plan, {
      onStatus: (status) => {
        if (status.state === "failed") {
          recentLaunches.forget(key);
        }
        update(status);
      },
      log,
    });
  }

  private async selectWpsPath(panel: vscode.WebviewPanel): Promise<void> {
    const changed = await pickAndSaveWpsPath();
    if (!changed) {
      return;
    }
    const entry = this.entries.get(panel);
    if (entry) {
      await this.refresh(panel, entry, "manual");
    }
  }

  private redetect(panel: vscode.WebviewPanel): void {
    const entry = this.entries.get(panel);
    if (entry) {
      void this.refresh(panel, entry, "manual");
    }
  }

  private async copyDiagnostics(panel: vscode.WebviewPanel): Promise<void> {
    const entry = this.entries.get(panel);
    if (!entry) {
      return;
    }
    const lines = [
      "WPS Office Viewer 诊断信息",
      `时间：${new Date().toISOString()}`,
      `扩展版本：${this.context.extension?.packageJSON?.version ?? "unknown"}`,
      `VS Code：${vscode.version}`,
      `平台：${process.platform} ${process.arch}`,
      `文件：${entry.uri.fsPath}`,
      `状态：${entry.status.state}`,
      `消息：${entry.status.message}`,
    ];
    if (entry.status.detail) {
      lines.push("详情：", entry.status.detail);
    }
    lines.push(`wpsOfficeViewer.wpsOffice6Path：${configurationPath() || "（空）"}`);
    try {
      await vscode.env.clipboard.writeText(lines.join("\n"));
      void vscode.window.showInformationMessage("诊断信息已复制到剪贴板。");
    } catch (error) {
      void vscode.window.showErrorMessage(`复制诊断信息失败：${errorMessage(error)}`);
    }
  }

  /** Re-check WPS after settings change without launching another WPS process. */
  refreshAll(): void {
    for (const [panel, entry] of this.entries) {
      void this.refresh(panel, entry);
    }
  }

  private async refresh(
    panel: vscode.WebviewPanel,
    entry: EditorEntry,
    reason: "config" | "manual" = "config"
  ): Promise<void> {
    // Do not overwrite the state of a launch in progress or a running WPS process.
    if (
      entry.status.state === "checking" ||
      entry.status.state === "launching" ||
      entry.status.state === "started"
    ) {
      return;
    }

    const generation = ++entry.generation;
    const isCurrent = (): boolean => this.entries.get(panel) === entry && entry.generation === generation;
    const update = (status: LaunchStatus): void => {
      if (isCurrent()) {
        this.updateStatus(panel, entry, status);
      }
    };

    const launchOnOpen = vscode.workspace.getConfiguration("wpsOfficeViewer").get<boolean>("launchOnOpen", true);
    if (!launchOnOpen) {
      update({
        state: "idle",
        message: "已关闭打开文档时自动启动（wpsOfficeViewer.launchOnOpen）。可点击“再次用 WPS 打开”。",
      });
      return;
    }

    update({
      state: "checking",
      message: reason === "manual" ? "正在重新检测 WPS…" : "设置已更新，正在重新检测 WPS…",
    });
    let discovery: LaunchPlanResult;
    try {
      discovery = await resolveWpsLaunchPlan(entry.uri.fsPath, { configuredPath: configurationPath() });
    } catch (error) {
      update({ state: "failed", message: `检测 WPS 时出错：${errorMessage(error)}` });
      return;
    }
    if (!isCurrent()) {
      return;
    }

    if (discovery.ok) {
      for (const note of discovery.notes) {
        log(`Discovery: ${note}`);
      }
      update({
        state: "ready",
        message:
          (reason === "manual" ? "" : "设置已更新，") +
          `已找到 WPS（${discovery.plan.description}）。点击“再次用 WPS 打开”即可启动。`,
        detail: planSummary(discovery.plan),
      });
    } else {
      for (const detail of discovery.details) {
        log(`Discovery: ${detail}`);
      }
      update({
        state: "failed",
        message: discovery.message,
        detail: discovery.details.length > 0 ? discovery.details.join("\n") : undefined,
      });
    }
  }

  private renderHtml(
    uri: vscode.Uri,
    nonce: string,
    initial: LaunchStatus,
    cspSource: string
  ): string {
    const fileName = path.basename(uri.fsPath);
    const filePath = uri.fsPath;
    const detail = initial.detail ?? "";
    const busy = initial.state === "checking" || initial.state === "launching";
    const esc = (s: string) =>
      s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

    return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src ${cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}';" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${esc(fileName)}</title>
  <style>
    body { font-family: var(--vscode-font-family); color: var(--vscode-foreground); padding: 20px; line-height: 1.5; }
    h1 { font-size: 1.25rem; font-weight: 600; margin: 0 0 8px 0; }
    .muted { opacity: 0.85; font-size: 0.9rem; word-break: break-all; }
    .status { margin: 16px 0; padding: 12px; border-radius: 6px; background: var(--vscode-editor-inactiveSelectionBackground); border-left: 4px solid var(--vscode-editorInfo-foreground, #3794ff); }
    .status.checking, .status.launching { border-left-color: var(--vscode-progressBar-background, #3794ff); }
    .status.started, .status.completed, .status.ready { border-left-color: var(--vscode-testing-iconPassed, #3fb950); }
    .status.idle { border-left-color: var(--vscode-editorWarning-foreground, #d29922); }
    .status.failed { border-left-color: var(--vscode-errorForeground, #f85149); }
    .detail { margin-top: 8px; padding-top: 8px; border-top: 1px solid var(--vscode-widget-border, rgba(128,128,128,0.25)); font-family: var(--vscode-editor-font-family); font-size: 12px; opacity: 0.9; white-space: pre-wrap; word-break: break-all; }
    .row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 16px; }
    button { cursor: pointer; padding: 8px 14px; border: none; border-radius: 4px; background: var(--vscode-button-background); color: var(--vscode-button-foreground); font-size: 13px; }
    button:hover { background: var(--vscode-button-hoverBackground); }
    button:disabled { cursor: default; opacity: 0.55; }
    button.secondary { background: var(--vscode-button-secondaryBackground); color: var(--vscode-button-secondaryForeground); }
    .note { margin-top: 24px; font-size: 0.85rem; opacity: 0.8; }
  </style>
</head>
<body>
  <h1>${esc(fileName)}</h1>
  <div class="muted">${esc(filePath)}</div>
  <div class="status ${esc(initial.state)}" id="status">
    <strong>启动状态：</strong><span id="statusText">${esc(initial.message)}</span>
    <div class="detail" id="statusDetail"${detail ? "" : " hidden"}>${esc(detail)}</div>
  </div>
  <div class="row">
    <button id="again"${busy ? " disabled" : ""}>再次用 WPS 打开</button>
    <button class="secondary" id="reveal">在资源管理器中显示</button>
  </div>
  <div class="row actions">
    <button class="secondary" id="selectWpsPath"${busy ? " disabled" : ""}>选择 WPS 安装目录</button>
    <button class="secondary" id="redetect"${busy ? " disabled" : ""}>重新检测</button>
    <button class="secondary" id="copyDiagnostics">复制诊断信息</button>
    <button class="secondary" id="showLog">查看日志</button>
  </div>
  <p class="note">说明：VS Code 的编辑器区域基于 Web 技术，无法把 WPS 窗口嵌入到标签页内。本扩展会在打开文档时启动 WPS，并在此页显示路径与状态。</p>
  <script nonce="${nonce}">
    const vscode = acquireVsCodeApi();
    const statusEl = document.getElementById('status');
    const statusText = document.getElementById('statusText');
    const statusDetail = document.getElementById('statusDetail');
    const again = document.getElementById('again');
    const selectWpsPath = document.getElementById('selectWpsPath');
    const redetect = document.getElementById('redetect');
    function applyStatus(status) {
      const state = status.state || 'idle';
      statusEl.className = 'status ' + state;
      statusText.textContent = status.message || '';
      const detail = status.detail || '';
      statusDetail.textContent = detail;
      statusDetail.hidden = !detail;
      const busy = state === 'checking' || state === 'launching';
      again.disabled = busy;
      selectWpsPath.disabled = busy || state === 'started';
      redetect.disabled = busy || state === 'started';
    }
    again.addEventListener('click', () => {
      again.disabled = true;
      vscode.postMessage({ type: 'launchAgain' });
    });
    document.getElementById('reveal').addEventListener('click', () => vscode.postMessage({ type: 'reveal' }));
    selectWpsPath.addEventListener('click', () => vscode.postMessage({ type: 'selectWpsPath' }));
    redetect.addEventListener('click', () => {
      redetect.disabled = true;
      vscode.postMessage({ type: 'redetect' });
    });
    document.getElementById('copyDiagnostics').addEventListener('click', () => vscode.postMessage({ type: 'copyDiagnostics' }));
    document.getElementById('showLog').addEventListener('click', () => vscode.postMessage({ type: 'showLog' }));
    window.addEventListener('message', (event) => {
      const message = event.data;
      if (message && message.type === 'status') {
        applyStatus(message.status);
      }
    });
  </script>
</body>
</html>`;
  }
}

async function launchActiveOfficeFile(): Promise<void> {
  const uri = getActiveOfficeFile();
  if (!uri) {
    void vscode.window.showWarningMessage(
      "没有可用的当前文件。请先打开一个 Office 文档，或切到它的标签页。"
    );
    return;
  }

  const key = launchKey(uri.fsPath);
  if (!recentLaunches.tryBegin(key)) {
    void vscode.window.showInformationMessage("该文档刚刚已请求 WPS 打开，已忽略重复启动。");
    return;
  }

  let discovery: LaunchPlanResult;
  try {
    discovery = await resolveWpsLaunchPlan(uri.fsPath, { configuredPath: configurationPath() });
  } catch (error) {
    recentLaunches.forget(key);
    void vscode.window.showErrorMessage(`检测 WPS 时出错：${errorMessage(error)}`);
    return;
  }
  for (const note of discovery.ok ? discovery.notes : discovery.details) {
    log(`Discovery: ${note}`);
  }
  if (!discovery.ok) {
    recentLaunches.forget(key);
    const pickDirectory = "选择 WPS 安装目录";
    const openSettings = "打开设置";
    const choice = await vscode.window.showErrorMessage(discovery.message, pickDirectory, openSettings);
    if (choice === pickDirectory) {
      if (await pickAndSaveWpsPath()) {
        await launchActiveOfficeFile();
      }
    } else if (choice === openSettings) {
      void vscode.commands.executeCommand("workbench.action.openSettings", "wpsOfficeViewer.wpsOffice6Path");
    }
    return;
  }

  recentLaunches.setDetail(key, planSummary(discovery.plan));
  log(`Resolved WPS launch plan [${discovery.plan.source}]: ${discovery.plan.description}`);
  let failureShown = false;
  const showFailure = (message: string): void => {
    if (!failureShown) {
      failureShown = true;
      void vscode.window.showErrorMessage(message);
    }
  };

  const status = await launchWpsProcess(discovery.plan, {
    onStatus: (next) => {
      if (next.state === "failed") {
        recentLaunches.forget(key);
        showFailure(next.message);
      }
    },
    log,
  });
  if (status.state === "failed") {
    showFailure(status.message);
  } else {
    void vscode.window.showInformationMessage(status.message);
  }
}

export function activate(context: vscode.ExtensionContext): void {
  output = vscode.window.createOutputChannel(OUTPUT_CHANNEL_NAME);
  context.subscriptions.push(output);
  log("Extension activated.");

  const provider = new OfficeDocEditorProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider(VIEW_TYPE, provider, {
      supportsMultipleEditorsPerDocument: false,
      webviewOptions: { retainContextWhenHidden: true },
    })
  );

  context.subscriptions.push(
    vscode.workspace.onDidChangeConfiguration((event) => {
      if (event.affectsConfiguration("wpsOfficeViewer")) {
        log("wpsOfficeViewer settings changed; refreshing open status panels.");
        provider.refreshAll();
      }
    })
  );

  context.subscriptions.push(
    vscode.commands.registerCommand("wpsOfficeViewer.openInWps", async () => {
      await launchActiveOfficeFile();
    })
  );
}

export function deactivate(): void {}
