import * as vscode from 'vscode';
import { parseWorkbook } from './parser';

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

    let loaded = false;
    webviewPanel.webview.onDidReceiveMessage(async (message) => {
      if (message.type !== 'ready' || loaded) {
        return;
      }
      loaded = true;
      try {
        const bytes = await vscode.workspace.fs.readFile(document.uri);
        const model = await parseWorkbook(Buffer.from(bytes));
        await webviewPanel.webview.postMessage({ type: 'workbook', model });
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        await webviewPanel.webview.postMessage({ type: 'error', message });
      }
    });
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
    <button id="hidden-toggle" type="button">非表示行・列を表示</button>
    <button id="outline-toggle" type="button">アウトラインを展開</button>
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
