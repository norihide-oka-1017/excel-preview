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
    clips: [] as Array<{ x: number; y: number; width: number; height: number }>,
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
    rect(x: number, y: number, width: number, height: number) {
      this.clips.push({ x, y, width, height });
    },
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
      dataset: {},
      clientWidth: 800,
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
  assert.ok(clipCalls > 0, 'Text drawing should be clipped to the available blank-cell span');

  const overflowModel = {
    name: 'overflow',
    rowCount: 1,
    colCount: 3,
    rows: [{ index: 1, height: 15, hidden: false, outlineLevel: 0 }],
    cols: [1, 2, 3].map((index) => ({ index, width: 10, hidden: false, outlineLevel: 0 })),
    cells: [
      { row: 1, col: 1, value: 'long-left-value' },
      { row: 1, col: 3, value: 'long-right-value', horizontal: 'right' },
    ],
    mergedRanges: [],
    summaryBelow: true,
    summaryRight: true,
    warnings: [],
  };
  assert.doesNotThrow(() => messageListener({ data: { type: 'sheet', index: 0, model: overflowModel } }));
  const overflowClips = (context.clips as Array<{ x: number; width: number }>).slice(-2);
  assert.ok(overflowClips[0].width >= 138, 'Left aligned text should span the following blank cell');
  assert.ok(overflowClips[1].x < overflowClips[0].x + 3 * 70, 'Right aligned text should extend into preceding blank cells');
});
