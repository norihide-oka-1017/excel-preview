import * as vscode from 'vscode';
import { randomBytes } from 'node:crypto';
import { WorkbookReader } from './parser';
import { SheetModel } from './model';

function errorMessage(error: unknown): string { return error instanceof Error ? error.message : String(error); }

class ExcelEditorProvider implements vscode.CustomReadonlyEditorProvider {
  private readonly readers = new Map<string, WorkbookReader>();
  constructor(private readonly context:vscode.ExtensionContext) {}

  async openCustomDocument(uri:vscode.Uri,openContext:vscode.CustomDocumentOpenContext,token:vscode.CancellationToken):Promise<vscode.CustomDocument> {
    void openContext;
    if(token.isCancellationRequested) throw new Error('Open cancelled.');
    const key=uri.toString();
    const reader=await WorkbookReader.open(uri.fsPath); this.readers.set(key,reader);
    return {uri, dispose:()=>{reader.dispose();if(this.readers.get(key)===reader)this.readers.delete(key);}};
  }

  async resolveCustomEditor(document:vscode.CustomDocument,webviewPanel:vscode.WebviewPanel,token:vscode.CancellationToken):Promise<void> {
    const reader=this.readers.get(document.uri.toString());
    if(!reader) { webviewPanel.webview.html=this.errorHtml('Workbook reader is unavailable.'); return; }
    webviewPanel.webview.options={enableScripts:true,localResourceRoots:[this.context.extensionUri]};
    webviewPanel.webview.html=this.html(webviewPanel.webview);
    const webview=webviewPanel.webview;
    let listener:vscode.Disposable|undefined;
    webviewPanel.onDidDispose(()=>{listener?.dispose();reader.dispose();this.readers.delete(document.uri.toString());});
    const post=(message:unknown)=>webview.postMessage(message);
    listener=webview.onDidReceiveMessage(async message=>{
      if(token.isCancellationRequested) return;
      if(message?.type==='ready') {
        await post({type:'workbook',workbook:reader.model});
        await this.sendSheet(reader,reader.model.activeSheet,post);
      } else if(message?.type==='selectSheet'&&Number.isInteger(message.index)) {
        await this.sendSheet(reader,message.index,post);
      }
    });
  }

  private async sendSheet(reader:WorkbookReader,index:number,post:(message:unknown)=>Thenable<boolean>):Promise<void> {
    await post({type:'loading',loading:true});
    try { const sheet:SheetModel=await reader.loadSheet(index); await post({type:'sheet',index,sheet}); }
    catch(e) { await post({type:'error',message:errorMessage(e)}); }
    finally { await post({type:'loading',loading:false}); }
  }

  private html(webview:vscode.Webview):string {
    const nonce=randomBytes(18).toString('base64');
    const script=webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri,'dist','webview.js'));
    const style=webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri,'media','style.css'));
    return `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src ${webview.cspSource} data:; style-src ${webview.cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}'"><link rel="stylesheet" href="${style}"><title>Excel Preview</title></head><body><header id="toolbar"><button id="toggleHidden" type="button" aria-pressed="false">Show hidden rows and columns</button><label id="gridlinesOption"><input id="toggleGridlines" type="checkbox"> Show gridlines</label><label id="virtualScrollOption"><input id="toggleVirtualScroll" type="checkbox"> Virtual scrolling</label><span id="status"></span></header><nav id="tabs" aria-label="Worksheets"></nav><main id="viewport"><div id="sheetSpace"><canvas id="sheet" aria-label="Read-only spreadsheet preview"></canvas></div><div id="loading" role="status">読み取り中</div><div id="error" role="alert" hidden></div></main><script nonce="${nonce}" src="${script}"></script></body></html>`;
  }
  private errorHtml(message:string):string { return `<!doctype html><meta charset="utf-8"><p>${message.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]!))}</p>`; }
}

export function activate(context:vscode.ExtensionContext):void {
  const provider=new ExcelEditorProvider(context);
  context.subscriptions.push(vscode.window.registerCustomEditorProvider('excelPreview.editor',provider,{webviewOptions:{retainContextWhenHidden:true},supportsMultipleEditorsPerDocument:false}));
  context.subscriptions.push(vscode.commands.registerCommand('excelPreview.open',async(uri?:vscode.Uri)=>{
    const target=uri??vscode.window.activeTextEditor?.document.uri;
    if(!target){await vscode.window.showErrorMessage('Select an .xls, .xlsx or .xlsm file to preview.');return;}
    await vscode.commands.executeCommand('vscode.openWith',target,'excelPreview.editor',vscode.ViewColumn.Active);
  }));
}
export function deactivate():void {}
