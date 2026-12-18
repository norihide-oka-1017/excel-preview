import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import { OoxmlWorkbook } from '../parser';

test('renders rich text without stopping at the first rich cell', async () => {
  const sourceBook = await OoxmlWorkbook.open(readFileSync(path.resolve(__dirname, '../../tests/data/Webアプリケーションフレームワーク比較.xlsx')));
  const model = await sourceBook.loadSheet(sourceBook.activeSheet);
  const listeners = new Map<string, (event: { data?: unknown }) => void>();
  const elements = new Map<string, Record<string, unknown>>();
  let clipCalls = 0;
  const context = {
    setTransform() {},
    clearRect() {},
    fillRect() {},
    strokeRect() {},
    beginPath() {},
    moveTo() {},
    lineTo() {},
    stroke() {},
    save() {},
    restore() {},
    fillText() {},
    rect() {},
    clip() {
      clipCalls += 1;
    },
    setLineDash() {},
    measureText(text: string) {
      return { width: text.length * 7 };
    },
  };

  function element(): Record<string, unknown> {
    return {
      hidden: false,
      style: {},
      addEventListener(name: string, listener: (event: unknown) => void) {
        listeners.set(name, listener as (event: { data?: unknown }) => void);
      },
      appendChild() {},
      replaceChildren() {},
      getContext() {
        return context;
      },
      getBoundingClientRect() {
        return { left: 0, top: 0 };
      },
    };
  }

  for (const id of [
    'toolbar',
    'hidden-toggle',
    'outline-toggle',
    'sheets',
    'warnings',
    'error',
    'preview',
    'canvas',
  ]) {
    elements.set(id, element());
  }

  const windowListeners = new Map<string, (event: { data?: unknown }) => void>();
  const sandbox = {
    acquireVsCodeApi: () => ({ postMessage() {} }),
    window: {
      devicePixelRatio: 1,
      addEventListener(name: string, listener: (event: { data?: unknown }) => void) {
        windowListeners.set(name, listener);
      },
    },
    document: {
      getElementById(id: string) {
        return elements.get(id);
      },
      createElement() {
        return element();
      },
    },
  };

  vm.runInNewContext(
    readFileSync(
      path.resolve(__dirname, '../../media/render.js'),
      'utf8',
    ),
    sandbox,
  );
  const messageListener = windowListeners.get('message');
  assert.ok(messageListener);
  assert.doesNotThrow(() =>
    messageListener({ data: { type: 'workbook-index', index: { sheets: [{ id: '1', name: model.name }], activeSheet: 0, warnings: [], themeColors: sourceBook.getThemeColors() } } }),
  );
  assert.doesNotThrow(() => messageListener({ data: { type: 'sheet', index: 0, model } }));

  const syntheticModel = {
      name: 'overflow',
      rowCount: 1,
      colCount: 1,
      rows: [{ index: 1, height: 15, hidden: false, outlineLevel: 0 }],
      cols: [{ index: 1, width: 10, hidden: false, outlineLevel: 0 }],
      cells: [{
        row: 1,
        col: 1,
        value: 'A'.repeat(100),
        font: { size: 11 },
      }],
      mergedRanges: [],
      summaryBelow: true,
      summaryRight: true,
      warnings: [],
  };
  clipCalls = 0;
  assert.doesNotThrow(() =>
    messageListener({ data: { type: 'sheet', index: 0, model: syntheticModel } }),
  );
  const canvasStyle = elements.get('canvas')?.style as
    | { width: string }
    | undefined;
  assert.ok(
    parseFloat(canvasStyle?.width ?? '0') > 700,
    'Canvas should expand to the measured text width',
  );
  assert.equal(clipCalls, 0, 'Left-aligned text should not be clipped');
});
