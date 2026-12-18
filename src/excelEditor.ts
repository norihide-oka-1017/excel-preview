import * as vscode from 'vscode';
import { OoxmlWorkbook } from './parser';

type ExcelDocument = vscode.CustomDocument & {
  readonly uri: vscode.Uri;
};

export class ExcelEditorProvider
  implements vscode.CustomReadonlyEditorProvider<ExcelDocument>
{
  constructor(private readonly context: vscode.ExtensionContext) {}

  async openCustomDocument(
    uri: vscode.Uri,
  ): Promise<ExcelDocument> {
    return {
      uri,
      dispose: () => undefined,
    };
  }

  async resolveCustomEditor(
    document: ExcelDocument,
    webviewPanel: vscode.WebviewPanel,
  ): Promise<void> {
    webviewPanel.webview.options = {
      enableScripts: true,
      localResourceRoots: [vscode.Uri.joinPath(this.context.extensionUri, 'media')],
    };
    webviewPanel.webview.html = this.getHtml(webviewPanel.webview);

    let workbook: OoxmlWorkbook | undefined;
    let loading: Promise<OoxmlWorkbook> | undefined;
    const pendingSheets = new Set<number>();
    webviewPanel.webview.onDidReceiveMessage(async (message) => {
      try {
        if (message.type === 'ready' && !loading) {
          loading = (async () => {
            const bytes = await vscode.workspace.fs.readFile(document.uri);
            return OoxmlWorkbook.open(Buffer.from(bytes));
          })();
          workbook = await loading;
          await webviewPanel.webview.postMessage({ type: 'workbook-index', index: { sheets: workbook.sheets, activeSheet: workbook.activeSheet, warnings: [], themeColors: workbook.getThemeColors() } });
          if (!pendingSheets.has(workbook.activeSheet)) await loadSheet(workbook.activeSheet);
          for (const index of pendingSheets) await loadSheet(index);
          pendingSheets.clear();
        } else if (message.type === 'load-sheet' && workbook && Number.isInteger(message.index)) {
          await loadSheet(message.index, message.requestId);
        } else if (message.type === 'load-sheet' && Number.isInteger(message.index)) {
          pendingSheets.add(message.index);
        }
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        await webviewPanel.webview.postMessage({ type: 'error', message: detail, index: message.index, requestId: message.requestId });
      }
    });

    async function loadSheet(index: number, requestId?: number): Promise<void> {
      const model = await workbook!.loadSheet(index);
      try {
        await webviewPanel.webview.postMessage({ type: 'sheet', index, requestId, model });
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        if (/cannot be cloned|out of memory/i.test(detail)) {
          throw new Error(`Worksheet "${workbook!.sheets[index]?.name ?? index}" could not be sent to the preview. Its data is too large for the VS Code webview message channel. (${detail})`);
        }
        throw error;
      }
    }
  }

  private getHtml(webview: vscode.Webview): string {
    const scriptUri = webview.asWebviewUri(
      vscode.Uri.joinPath(this.context.extensionUri, 'media', 'render.js'),
    );
    const styleUri = webview.asWebviewUri(
      vscode.Uri.joinPath(this.context.extensionUri, 'media', 'style.css'),
    );
    const nonce = getNonce();
    return `<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta http-equiv="Content-Security-Policy"
        content="default-src 'none'; style-src ${webview.cspSource}; script-src 'nonce-${nonce}'; img-src data:;">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <link href="${styleUri}" rel="stylesheet">
  <title>Excel Preview</title>
</head>
<body>
  <div id="toolbar" hidden>
    <div id="controls">
      <button id="hidden-toggle" type="button">非表示行・列を表示</button>
      <button id="outline-toggle" type="button">アウトラインを展開</button>
    </div>
    <div id="sheets" aria-label="シート選択"></div>
  </div>
  <div id="warnings" role="alert" hidden></div>
  <div id="error" role="alert" hidden></div>
  <main id="preview" hidden>
    <canvas id="canvas" aria-label="Excelシートプレビュー"></canvas>
  </main>
  <script nonce="${nonce}" src="${scriptUri}"></script>
</body>
</html>`;
  }
}

function getNonce(): string {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let nonce = '';
  for (let index = 0; index < 32; index += 1) {
    nonce += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return nonce;
}
