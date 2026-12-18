(function () {
  'use strict';

  const vscode = acquireVsCodeApi();

  const GUTTER_WIDTH = 40;
  const GUTTER_HEIGHT = 24;
  const ROW_HEADER_WIDTH = 48;
  const COLUMN_HEADER_HEIGHT = 24;
  const DEFAULT_FONT_SIZE = 11;

  const INDEXED_PALETTE = [
    '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
    '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
    '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
    '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
    '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
    '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
    '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333',
    '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
  ];

  const elements = {
    toolbar: document.getElementById('toolbar'),
    hiddenToggle: document.getElementById('hidden-toggle'),
    outlineToggle: document.getElementById('outline-toggle'),
    sheets: document.getElementById('sheets'),
    warnings: document.getElementById('warnings'),
    error: document.getElementById('error'),
    preview: document.getElementById('preview'),
    canvas: document.getElementById('canvas'),
  };

  const state = {
    workbook: null,
    sheets: [],
    sheetModels: new Map(),
    sheetIndex: 0,
    loadingIndex: null,
    requestId: 0,
    showHidden: false,
    collapsedGroups: new Set(),
    outlineHitTargets: [],
  };

  window.addEventListener('message', (event) => {
    const message = event.data;
    if (message.type === 'workbook-index') {
      state.workbook = message.index;
      state.sheets = message.index.sheets;
      state.sheetIndex = Math.max(0, Math.min(message.index.activeSheet, state.sheets.length - 1));
      showWorkbook();
      requestSheet(state.sheetIndex);
    } else if (message.type === 'sheet') {
      state.sheetModels.set(message.index, message.model);
      if (message.index === state.sheetIndex &&
        (message.requestId === undefined || message.requestId === state.requestId)) {
        state.loadingIndex = null;
        elements.preview.dataset.loading = 'false';
        updateWarnings();
        render();
      }
    } else if (message.type === 'error') {
      if (Number.isInteger(message.index) &&
        (message.requestId === undefined || message.requestId === state.requestId)) {
        state.loadingIndex = null;
        elements.preview.dataset.loading = 'false';
        elements.error.hidden = false;
        elements.error.textContent = `「${state.sheets[message.index]?.name ?? ''}」を読み込めませんでした。\n${message.message}`;
      } else showError(message.message);
    }
  });

  elements.hiddenToggle.addEventListener('click', () => {
    state.showHidden = !state.showHidden;
    elements.hiddenToggle.textContent = state.showHidden
      ? '非表示行・列を隠す'
      : '非表示行・列を表示';
    render();
  });

  elements.outlineToggle.addEventListener('click', () => {
    const sheet = currentSheet();
    const groups = getOutlineGroups(sheet);
    const allCollapsed = groups.length > 0 && groups.every((group) => state.collapsedGroups.has(group.key));
    state.collapsedGroups.clear();
    if (!allCollapsed) {
      groups.forEach((group) => state.collapsedGroups.add(group.key));
    }
    render();
  });

  elements.canvas.addEventListener('click', (event) => {
    const rect = elements.canvas.getBoundingClientRect();
    const x = event.clientX - rect.left;
    const y = event.clientY - rect.top;
    const target = state.outlineHitTargets.find((item) =>
      x >= item.x && x <= item.x + item.w && y >= item.y && y <= item.y + item.h,
    );
    if (!target) {
      return;
    }
    if (state.collapsedGroups.has(target.key)) {
      state.collapsedGroups.delete(target.key);
    } else {
      state.collapsedGroups.add(target.key);
    }
    render();
  });

  window.addEventListener('resize', render);
  window.addEventListener('error', (event) => {
    const message = event.error instanceof Error
      ? event.error.message
      : event.message;
    showError(message || '描画中に不明なエラーが発生しました。');
  });
  vscode.postMessage({ type: 'ready' });

  function showWorkbook() {
    elements.error.hidden = true;
    elements.toolbar.hidden = false;
    elements.preview.hidden = false;
    createSheetButtons();
    updateWarnings();
    render();
  }

  function showError(message) {
    elements.toolbar.hidden = true;
    elements.preview.hidden = true;
    elements.warnings.hidden = true;
    elements.error.hidden = false;
    elements.error.textContent = `Excelファイルを読み込めませんでした。\n${message}`;
  }

  function updateWarnings() {
    const warnings = state.workbook.warnings.concat(
      [...state.sheetModels.values()].flatMap((sheet) => sheet.warnings.map((warning) => `${sheet.name}: ${warning}`)),
    );
    elements.warnings.hidden = warnings.length === 0;
    elements.warnings.textContent = warnings.length > 0 ? warnings.join('\n') : '';
  }

  function createSheetButtons() {
    elements.sheets.replaceChildren();
    state.sheets.forEach((sheet, index) => {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = sheet.name;
      button.className = index === state.sheetIndex ? 'active' : '';
      button.addEventListener('click', () => {
        state.sheetIndex = index;
    state.requestId += 1;
        state.collapsedGroups.clear();
        createSheetButtons();
        elements.error.hidden = true;
        requestSheet(index);
        render();
      });
      elements.sheets.appendChild(button);
    });
  }

  function currentSheet() {
    return state.sheetModels.get(state.sheetIndex);
  }

  function requestSheet(index) {
    if (state.sheetModels.has(index)) {
      state.loadingIndex = null;
      render();
      return;
    }
    state.loadingIndex = index;
    elements.preview.dataset.loading = 'true';
    state.requestId += 1;
    vscode.postMessage({ type: 'load-sheet', index, requestId: state.requestId });
  }

  function render() {
    if (!state.workbook) {
      return;
    }
    const sheet = currentSheet();
    if (!sheet) {
      const context = elements.canvas.getContext('2d');
      const dpr = window.devicePixelRatio || 1;
      const width = Math.max(1, elements.preview.clientWidth);
      const height = 72;
      elements.canvas.style.width = `${width}px`;
      elements.canvas.style.height = `${height}px`;
      elements.canvas.width = Math.ceil(width * dpr);
      elements.canvas.height = Math.ceil(height * dpr);
      context.setTransform(dpr, 0, 0, dpr, 0, 0);
      context.clearRect(0, 0, width, height);
      context.font = '14px sans-serif';
      context.fillStyle = '#555';
      context.fillText(state.loadingIndex === state.sheetIndex ? 'シートを読み込み中…' : 'シートを選択してください', 12, 32);
      return;
    }
    const dpr = window.devicePixelRatio || 1;
    const canvas = elements.canvas;
    const context = canvas.getContext('2d');
    const layout = createLayout(sheet, context);
    canvas.style.width = `${layout.width}px`;
    canvas.style.height = `${layout.height}px`;
    canvas.width = Math.ceil(layout.width * dpr);
    canvas.height = Math.ceil(layout.height * dpr);
    context.setTransform(dpr, 0, 0, dpr, 0, 0);
    context.clearRect(0, 0, layout.width, layout.height);
    context.fillStyle = '#FFFFFF';
    context.fillRect(0, 0, layout.width, layout.height);

    drawHeaders(context, sheet, layout);
    drawGrid(context, sheet, layout);
    drawCells(context, sheet, layout);
    drawOutlineControls(context, sheet, layout);
    updateOutlineButton(sheet);
  }

  function createLayout(sheet, context) {
    const visibleRows = sheet.rows.filter((row) => {
      if (row.hidden && !state.showHidden) {
        return false;
      }
      return !isRowCollapsed(row.index);
    });
    const visibleCols = sheet.cols.filter((col) => {
      if (col.hidden && !state.showHidden) {
        return false;
      }
      return !isColumnCollapsed(col.index);
    });

    let contentWidth = 0;
    const columns = visibleCols.map((col) => {
      const x = GUTTER_WIDTH + ROW_HEADER_WIDTH + contentWidth;
      const width = Math.max(1, col.width * 7);
      contentWidth += width;
      return { index: col.index, x, width };
    });

    let contentHeight = 0;
    const rows = visibleRows.map((row) => {
      const y = GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT + contentHeight;
      const height = Math.max(1, row.height * 4 / 3);
      contentHeight += height;
      return { index: row.index, y, height };
    });

    const layout = {
      width: GUTTER_WIDTH + ROW_HEADER_WIDTH + contentWidth,
      height: GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT + contentHeight,
      rows,
      columns,
      rowMap: new Map(rows.map((row) => [row.index, row])),
      columnMap: new Map(columns.map((col) => [col.index, col])),
    };
    layout.width = Math.max(layout.width, textOverflowRight(sheet, layout, context));
    return layout;
  }

  function textOverflowRight(sheet, layout, context) {
    let rightEdge = layout.width;
    const mergeMap = buildMergeMap(sheet.mergedRanges);

    sheet.cells.forEach((cell) => {
      if (!canOverflow(cell)) {
        return;
      }
      const merge = mergeMap.get(`${cell.row}:${cell.col}`);
      if (merge && (merge.startRow !== cell.row || merge.startCol !== cell.col)) {
        return;
      }
      const startRow = layout.rowMap.get(cell.row);
      const startCol = layout.columnMap.get(cell.col);
      if (!startRow || !startCol) {
        return;
      }
      const endRow = merge
        ? layout.rowMap.get(merge.endRow)
        : startRow;
      const endCol = merge
        ? layout.columnMap.get(merge.endCol)
        : startCol;
      if (!endRow || !endCol) {
        return;
      }
      const rect = {
        x: startCol.x,
        y: startRow.y,
        width: endCol.x + endCol.width - startCol.x,
        height: endRow.y + endRow.height - startRow.y,
      };
      const textWidth = measureCellText(context, cell);
      if (textWidth > rect.width - 8) {
        rightEdge = Math.max(rightEdge, rect.x + 4 + textWidth + 4);
      }
    });
    return rightEdge;
  }

  function measureCellText(context, cell) {
    if (cell.richText) {
      return Math.max(0, ...splitRichTextLines(cell.richText).map((line) =>
        measureRichLine(context, line),
      ));
    }
    const font = cell.font || {};
    const size = font.size ? font.size * 4 / 3 : DEFAULT_FONT_SIZE * 4 / 3;
    context.font = fontString(font, size);
    return Math.max(0, ...String(cell.value).split('\n').map((line) =>
      context.measureText(line).width,
    ));
  }

  function canOverflow(cell) {
    return !cell.wrapText &&
      (cell.horizontal === undefined || cell.horizontal === 'left' || cell.horizontal === 'general');
  }

  function drawHeaders(context, sheet, layout) {
    context.fillStyle = '#E9E9E9';
    context.fillRect(0, 0, GUTTER_WIDTH + ROW_HEADER_WIDTH, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT);
    context.fillRect(0, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT, GUTTER_WIDTH,
      layout.height - GUTTER_HEIGHT - COLUMN_HEADER_HEIGHT);
    context.fillRect(GUTTER_WIDTH + ROW_HEADER_WIDTH, 0,
      layout.width - GUTTER_WIDTH - ROW_HEADER_WIDTH, GUTTER_HEIGHT);

    context.strokeStyle = '#B7B7B7';
    context.lineWidth = 1;
    context.strokeRect(0, 0, GUTTER_WIDTH + ROW_HEADER_WIDTH, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT);
    context.strokeRect(0, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT, GUTTER_WIDTH,
      layout.height - GUTTER_HEIGHT - COLUMN_HEADER_HEIGHT);
    context.strokeRect(GUTTER_WIDTH + ROW_HEADER_WIDTH, 0,
      layout.width - GUTTER_WIDTH - ROW_HEADER_WIDTH, GUTTER_HEIGHT);

    context.fillStyle = '#555555';
    context.font = '11px Arial';
    context.textAlign = 'center';
    context.textBaseline = 'middle';

    layout.rows.forEach((row) => {
      context.fillStyle = '#E9E9E9';
      context.fillRect(GUTTER_WIDTH, row.y, ROW_HEADER_WIDTH, row.height);
      context.strokeStyle = '#B7B7B7';
      context.strokeRect(GUTTER_WIDTH, row.y, ROW_HEADER_WIDTH, row.height);
      context.fillStyle = '#555555';
      context.fillText(String(row.index), GUTTER_WIDTH + ROW_HEADER_WIDTH / 2, row.y + row.height / 2);
    });

    layout.columns.forEach((col) => {
      context.fillStyle = '#E9E9E9';
      context.fillRect(col.x, GUTTER_HEIGHT, col.width, COLUMN_HEADER_HEIGHT);
      context.strokeStyle = '#B7B7B7';
      context.strokeRect(col.x, GUTTER_HEIGHT, col.width, COLUMN_HEADER_HEIGHT);
      context.fillStyle = '#555555';
      context.fillText(columnLetters(col.index), col.x + col.width / 2, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT / 2);
    });
  }

  function drawGrid(context, sheet, layout) {
    context.strokeStyle = '#D5D5D5';
    context.lineWidth = 0.5;
    context.setLineDash([]);
    // Grid lines are shared by adjacent cells, so draw one horizontal and
    // vertical line per row/column instead of one rectangle per cell.
    layout.rows.forEach((row) => context.strokeRect(
      GUTTER_WIDTH + ROW_HEADER_WIDTH, row.y, layout.width - GUTTER_WIDTH - ROW_HEADER_WIDTH, row.height,
    ));
    layout.columns.forEach((col) => context.strokeRect(
      col.x, GUTTER_HEIGHT + COLUMN_HEADER_HEIGHT, col.width, layout.height - GUTTER_HEIGHT - COLUMN_HEADER_HEIGHT,
    ));
  }

  function drawCells(context, sheet, layout) {
    const cellMap = new Map(sheet.cells.map((cell) => [`${cell.row}:${cell.col}`, cell]));
    const mergeMap = buildMergeMap(sheet.mergedRanges);
    const drawnMerges = new Set();
    const textRects = new Map();
    const visibleTextCells = sheet.cells.filter((cell) => cell.value !== undefined || cell.richText);

    visibleTextCells.forEach((cell) => {
      const merge = mergeMap.get(`${cell.row}:${cell.col}`);
      if (merge && (merge.startRow !== cell.row || merge.startCol !== cell.col)) return;
      const row = layout.rowMap.get(cell.row);
      const col = layout.columnMap.get(cell.col);
      const endRow = merge ? layout.rowMap.get(merge.endRow) : row;
      const endCol = merge ? layout.columnMap.get(merge.endCol) : col;
      if (!row || !col || !endRow || !endCol) return;
      textRects.set(`${cell.row}:${cell.col}`, {
        x: col.x,
        y: row.y,
        width: endCol.x + endCol.width - col.x,
        height: endRow.y + endRow.height - row.y,
      });
    });

    sheet.cells.forEach((cell) => {
      const row = layout.rowMap.get(cell.row);
      const col = layout.columnMap.get(cell.col);
      if (!row || !col) return;
      const key = `${row.index}:${col.index}`;
      const merge = mergeMap.get(key);
      if (merge && (merge.startRow !== row.index || merge.startCol !== col.index)) return;
      if (cell.value === undefined && !cell.richText) {
        if (!cell.fill && !cell.border?.top && !cell.border?.right && !cell.border?.bottom && !cell.border?.left) return;
      }
      if (merge) {
        const mergeKey = `${merge.startRow}:${merge.startCol}:${merge.endRow}:${merge.endCol}`;
        if (drawnMerges.has(mergeKey)) return;
        drawnMerges.add(mergeKey);
        const startRow = layout.rowMap.get(merge.startRow);
        const startCol = layout.columnMap.get(merge.startCol);
        const endRow = layout.rowMap.get(merge.endRow);
        const endCol = layout.columnMap.get(merge.endCol);
        if (!startRow || !startCol || !endRow || !endCol) return;
        const rect = {
          x: startCol.x,
          y: startRow.y,
          width: endCol.x + endCol.width - startCol.x,
          height: endRow.y + endRow.height - startRow.y,
        };
        drawCell(context, cell, rect);
      } else {
        if (cell.value === undefined && !cell.richText && !cell.fill &&
          !cell.border?.top && !cell.border?.right && !cell.border?.bottom && !cell.border?.left) return;
        drawCell(context, cell, { x: col.x, y: row.y, width: col.width, height: row.height },
          textRects.get(key) || { x: col.x, y: row.y, width: col.width, height: row.height },
          getTextOverflowRect(cell, row, col, layout, cellMap, mergeMap));
      }
    });
  }

  function drawCell(context, cell, rect, textRect = rect, overflowRect = rect) {
    if (!cell) {
      return;
    }
    if (cell.fill) {
      const resolved = resolveColor(cell.fill, state.workbook.themeColors);
      context.save();
      context.globalAlpha = resolved.alpha;
      context.fillStyle = resolved.color;
      context.fillRect(rect.x, rect.y, rect.width, rect.height);
      context.restore();
    }

    const border = cell.border || {};
    drawBorder(context, border.top, rect.x, rect.y, rect.x + rect.width, rect.y);
    drawBorder(context, border.right, rect.x + rect.width, rect.y, rect.x + rect.width, rect.y + rect.height);
    drawBorder(context, border.bottom, rect.x, rect.y + rect.height, rect.x + rect.width, rect.y + rect.height);
    drawBorder(context, border.left, rect.x, rect.y, rect.x, rect.y + rect.height);

    if (cell.richText) {
      drawRichText(context, cell.richText, textRect, cell, overflowRect);
    } else if (cell.value !== undefined) {
      drawPlainText(context, cell.value, textRect, cell, overflowRect);
    }
  }

  function getTextOverflowRect(cell, row, col, layout, cellMap, mergeMap) {
    const rect = { x: col.x, y: row.y, width: col.width, height: row.height };
    if (cell.wrapText || !canOverflow(cell)) return rect;
    let left = col.x;
    let right = col.x + col.width;
    const colIndex = layout.columns.findIndex((item) => item.index === col.index);
    const occupied = (candidate) => {
      const key = `${row.index}:${candidate.index}`;
      const merge = mergeMap.get(key);
      if (merge) return merge.startCol !== cell.col || merge.startRow !== cell.row;
      const neighbor = cellMap.get(key);
      return !!neighbor && (neighbor.value !== undefined || neighbor.richText || neighbor.fill || neighbor.border?.left || neighbor.border?.right);
    };

    if (cell.horizontal === 'right') {
      for (let i = colIndex - 1; i >= 0; i -= 1) {
        const candidate = layout.columns[i];
        if (occupied(candidate)) break;
        left = candidate.x;
      }
    } else {
      for (let i = colIndex + 1; i < layout.columns.length; i += 1) {
        const candidate = layout.columns[i];
        if (occupied(candidate)) break;
        right = candidate.x + candidate.width;
      }
    }
    return { x: left, y: row.y, width: right - left, height: row.height };
  }

  function drawBorder(context, edge, x1, y1, x2, y2) {
    if (!edge || !edge.style) {
      return;
    }
    const resolved = edge.color
      ? resolveColor(edge.color, state.workbook.themeColors)
      : { color: '#000000', alpha: 1 };
    context.save();
    context.globalAlpha = resolved.alpha;
    context.strokeStyle = resolved.color;
    context.lineWidth = borderWidth(edge.style);
    context.setLineDash(borderDash(edge.style));
    context.beginPath();
    context.moveTo(x1, y1);
    context.lineTo(x2, y2);
    context.stroke();
    context.restore();
  }

  function borderWidth(style) {
    if (style === 'thick') return 3;
    if (style === 'medium' || style === 'mediumDashed' || style === 'mediumDashDot') return 2;
    if (style === 'hair') return 0.25;
    return 1;
  }

  function borderDash(style) {
    if (style === 'dashed' || style === 'mediumDashed') return [4, 3];
    if (style === 'dotted') return [1, 2];
    if (style === 'dashDot' || style === 'mediumDashDot') return [4, 2, 1, 2];
    return [];
  }

  function drawPlainText(context, value, rect, cell, overflowRect = rect) {
    const font = cell.font || {};
    const size = font.size ? font.size * 4 / 3 : DEFAULT_FONT_SIZE * 4 / 3;
    const text = String(value);
    const lines = cell.wrapText
      ? wrapPlainText(context, text, Math.max(1, rect.width - 8), font)
      : text.split('\n');
    const lineHeight = size * 1.25;
    const blockHeight = lineHeight * lines.length;
    const top = verticalTop(cell.vertical, rect, blockHeight);
    const baseline = top + size;
    context.save();
    if (cell.wrapText || !canOverflow(cell)) {
      context.beginPath();
      context.rect(rect.x + 2, rect.y + 1, Math.max(1, rect.width - 4), Math.max(1, rect.height - 2));
      context.clip();
    } else {
      context.beginPath();
      context.rect(overflowRect.x + 1, overflowRect.y + 1, Math.max(1, overflowRect.width - 2), Math.max(1, overflowRect.height - 2));
      context.clip();
    }
    context.font = fontString(font, size);
    context.fillStyle = font.color
      ? resolveColor(font.color, state.workbook.themeColors).color
      : '#000000';
    context.textAlign = horizontalAlign(cell.horizontal);
    context.textBaseline = 'alphabetic';
    const x = horizontalX(cell.horizontal, rect);
    lines.forEach((line, index) => {
      const y = baseline + index * lineHeight;
      context.fillText(line, x, y);
      if (font.underline) {
        const width = context.measureText(line).width;
        context.fillRect(x - underlineOffset(cell.horizontal, width), y + 2, width, 1);
      }
      if (font.strike) {
        const width = context.measureText(line).width;
        context.fillRect(x - underlineOffset(cell.horizontal, width), y - size * 0.35, width, 1);
      }
    });
    context.restore();
  }

  function drawRichText(context, runs, rect, cell, overflowRect = rect) {
    const lines = cell.wrapText
      ? wrapRichText(context, runs, Math.max(1, rect.width - 8))
      : splitRichTextLines(runs);
    const lineHeight = Math.max(DEFAULT_FONT_SIZE * 4 / 3, ...lines.flatMap((line) =>
      line.map((run) => (run.size || DEFAULT_FONT_SIZE) * 4 / 3),
    ));
    const blockHeight = lineHeight * lines.length;
    const top = verticalTop(cell.vertical, rect, blockHeight);
    context.save();
    if (cell.wrapText || !canOverflow(cell)) {
      context.beginPath();
      context.rect(rect.x + 2, rect.y + 1, Math.max(1, rect.width - 4), Math.max(1, rect.height - 2));
      context.clip();
    } else {
      context.beginPath();
      context.rect(overflowRect.x + 1, overflowRect.y + 1, Math.max(1, overflowRect.width - 2), Math.max(1, overflowRect.height - 2));
      context.clip();
    }
    context.textAlign = 'left';
    context.textBaseline = 'alphabetic';
    lines.forEach((line, lineIndex) => {
      const width = measureRichLine(context, line);
      const x = richHorizontalX(cell.horizontal, rect, width);
      let cursor = x;
      const baseline = top + lineHeight + lineIndex * lineHeight;
      line.forEach((run) => {
        const size = run.size ? run.size * 4 / 3 : DEFAULT_FONT_SIZE * 4 / 3;
        context.font = fontString(run, size);
        context.fillStyle = run.color
          ? resolveColor(run.color, state.workbook.themeColors).color
          : '#000000';
        context.fillText(run.text, cursor, baseline);
        const runWidth = context.measureText(run.text).width;
        if (run.underline) {
          context.fillRect(cursor, baseline + 2, runWidth, 1);
        }
        if (run.strike) {
          context.fillRect(cursor, baseline - size * 0.35, runWidth, 1);
        }
        cursor += runWidth;
      });
    });
    context.restore();
  }

  function wrapPlainText(context, text, maxWidth, font) {
    context.font = fontString(font, font.size ? font.size * 4 / 3 : DEFAULT_FONT_SIZE * 4 / 3);
    const output = [];
    text.split('\n').forEach((paragraph) => {
      let line = '';
      for (const character of paragraph) {
        if (line && context.measureText(line + character).width > maxWidth) {
          output.push(line);
          line = character;
        } else {
          line += character;
        }
      }
      output.push(line);
    });
    return output;
  }

  function splitRichTextLines(runs) {
    const lines = [[]];
    runs.forEach((run) => {
      const parts = run.text.split('\n');
      parts.forEach((part, index) => {
        if (part) {
          lines[lines.length - 1].push({ ...run, text: part });
        }
        if (index < parts.length - 1) {
          lines.push([]);
        }
      });
    });
    return lines;
  }

  function wrapRichText(context, runs, maxWidth) {
    const lines = [[]];
    runs.forEach((run) => {
      const parts = run.text.split('\n');
      parts.forEach((part, partIndex) => {
        for (const character of part) {
          const line = lines[lines.length - 1];
          const candidate = [...line, { ...run, text: character }];
          if (line.length > 0 && measureRichLine(context, candidate) > maxWidth) {
            lines.push([{ ...run, text: character }]);
          } else {
            line.push({ ...run, text: character });
          }
        }
        if (partIndex < parts.length - 1) {
          lines.push([]);
        }
      });
    });
    return lines;
  }

  function measureRichLine(context, line) {
    return line.reduce((total, run) => {
      const size = run.size ? run.size * 4 / 3 : DEFAULT_FONT_SIZE * 4 / 3;
      context.font = fontString(run, size);
      return total + context.measureText(run.text).width;
    }, 0);
  }

  function fontString(font, size) {
    return `${font.italic ? 'italic ' : ''}${font.bold ? '700 ' : '400 '}${size}px Arial`;
  }

  function verticalTop(vertical, rect, blockHeight) {
    if (vertical === 'top') return rect.y + 2;
    if (vertical === 'bottom') return rect.y + rect.height - blockHeight - 2;
    return rect.y + (rect.height - blockHeight) / 2;
  }

  function horizontalAlign(horizontal) {
    if (horizontal === 'center' || horizontal === 'centerContinuous') return 'center';
    if (horizontal === 'right') return 'right';
    return 'left';
  }

  function horizontalX(horizontal, rect, width = 0) {
    if (horizontal === 'center' || horizontal === 'centerContinuous') {
      return rect.x + rect.width / 2;
    }
    if (horizontal === 'right') {
      return rect.x + rect.width - 4;
    }
    return rect.x + 4;
  }

  function richHorizontalX(horizontal, rect, width) {
    if (horizontal === 'center' || horizontal === 'centerContinuous') {
      return rect.x + rect.width / 2 - width / 2;
    }
    if (horizontal === 'right') {
      return rect.x + rect.width - 4 - width;
    }
    return rect.x + 4;
  }

  function underlineOffset(horizontal, width) {
    if (horizontal === 'center' || horizontal === 'centerContinuous') return width / 2;
    if (horizontal === 'right') return width;
    return 0;
  }

  function resolveColor(color, themeColors) {
    let rgb = '#000000';
    let alpha = 1;
    if (color.argb) {
      const argb = color.argb.replace(/^#/, '');
      if (argb.length === 8) {
        alpha = parseInt(argb.slice(0, 2), 16) / 255;
        rgb = `#${argb.slice(2)}`;
      } else {
        rgb = `#${argb}`;
      }
    } else if (typeof color.theme === 'number') {
      const theme = themeColors[color.theme] || themeColors[1] || 'FF000000';
      rgb = `#${theme.slice(2)}`;
      alpha = parseInt(theme.slice(0, 2), 16) / 255;
    } else if (typeof color.indexed === 'number') {
      rgb = INDEXED_PALETTE[color.indexed] || '#000000';
    }
    if (typeof color.tint === 'number') {
      rgb = applyTint(rgb, color.tint);
    }
    return { color: rgb, alpha };
  }

  function applyTint(hex, tint) {
    const channels = [
      parseInt(hex.slice(1, 3), 16) / 255,
      parseInt(hex.slice(3, 5), 16) / 255,
      parseInt(hex.slice(5, 7), 16) / 255,
    ];
    const hsl = rgbToHsl(channels);
    hsl[2] = tint < 0
      ? hsl[2] * (1 + tint)
      : hsl[2] * (1 - tint) + tint;
    const output = hslToRgb(hsl);
    return `#${output.map((channel) =>
      Math.round(channel * 255).toString(16).padStart(2, '0'),
    ).join('')}`;
  }

  function rgbToHsl([r, g, b]) {
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    let h = 0;
    let s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
      const delta = max - min;
      s = l > 0.5 ? delta / (2 - max - min) : delta / (max + min);
      if (max === r) h = (g - b) / delta + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / delta + 2;
      else h = (r - g) / delta + 4;
      h /= 6;
    }
    return [h, s, l];
  }

  function hslToRgb([h, s, l]) {
    if (s === 0) {
      return [l, l, l];
    }
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    const hue = (channel) => {
      let value = channel;
      if (value < 0) value += 1;
      if (value > 1) value -= 1;
      if (value < 1 / 6) return p + (q - p) * 6 * value;
      if (value < 1 / 2) return q;
      if (value < 2 / 3) return p + (q - p) * (2 / 3 - value) * 6;
      return p;
    };
    return [hue(h + 1 / 3), hue(h), hue(h - 1 / 3)];
  }

  function buildMergeMap(ranges) {
    const map = new Map();
    ranges.forEach((range) => {
      for (let row = range.startRow; row <= range.endRow; row += 1) {
        for (let col = range.startCol; col <= range.endCol; col += 1) {
          map.set(`${row}:${col}`, range);
        }
      }
    });
    return map;
  }

  function getOutlineGroups(sheet) {
    const groups = [];
    const maxLevel = Math.max(
      0,
      ...sheet.rows.map((row) => row.outlineLevel),
      ...sheet.cols.map((col) => col.outlineLevel),
    );
    for (let level = 1; level <= maxLevel; level += 1) {
      groups.push(...getAxisGroups(sheet.rows, level, 'row', sheet.summaryBelow));
      groups.push(...getAxisGroups(sheet.cols, level, 'col', sheet.summaryRight));
    }
    return groups;
  }

  function getAxisGroups(items, level, kind, summaryAtEnd) {
    const groups = [];
    let start = null;
    for (let index = 0; index <= items.length; index += 1) {
      const item = items[index];
      const outlineLevel = item ? item.outlineLevel : 0;
      if (outlineLevel >= level && start === null) {
        start = item.index;
      }
      if (start !== null && (outlineLevel < level || index === items.length)) {
        const end = item ? item.index - 1 : items[items.length - 1].index;
        const summary = summaryAtEnd ? end + 1 : start - 1;
        groups.push({
          key: `${kind}:${level}:${start}:${end}`,
          kind,
          level,
          start,
          end,
          summary,
        });
        start = null;
      }
    }
    return groups;
  }

  function isRowCollapsed(index) {
    return getOutlineGroups(currentSheet()).some((group) =>
      group.kind === 'row' &&
      state.collapsedGroups.has(group.key) &&
      index >= group.start &&
      index <= group.end,
    );
  }

  function isColumnCollapsed(index) {
    return getOutlineGroups(currentSheet()).some((group) =>
      group.kind === 'col' &&
      state.collapsedGroups.has(group.key) &&
      index >= group.start &&
      index <= group.end,
    );
  }

  function drawOutlineControls(context, sheet, layout) {
    state.outlineHitTargets = [];
    const groups = getOutlineGroups(sheet);
    groups.forEach((group) => {
      const collapsed = state.collapsedGroups.has(group.key);
      if (group.kind === 'row') {
        const row = layout.rowMap.get(group.summary);
        if (!row) return;
        const x = 4 + (group.level - 1) * 10;
        const y = row.y + Math.max(0, (row.height - 14) / 2);
        drawOutlineButton(context, x, y, collapsed);
        state.outlineHitTargets.push({ key: group.key, x, y, w: 14, h: 14 });
      } else {
        const col = layout.columnMap.get(group.summary);
        if (!col) return;
        const x = col.x + Math.max(0, (col.width - 14) / 2);
        const y = 4 + (group.level - 1) * 10;
        drawOutlineButton(context, x, y, collapsed);
        state.outlineHitTargets.push({ key: group.key, x, y, w: 14, h: 14 });
      }
    });
  }

  function drawOutlineButton(context, x, y, collapsed) {
    context.fillStyle = '#FFFFFF';
    context.fillRect(x, y, 14, 14);
    context.strokeStyle = '#777777';
    context.strokeRect(x, y, 14, 14);
    context.fillStyle = '#333333';
    context.font = '12px Arial';
    context.textAlign = 'center';
    context.textBaseline = 'middle';
    context.fillText(collapsed ? '+' : '-', x + 7, y + 7);
  }

  function updateOutlineButton(sheet) {
    const groups = getOutlineGroups(sheet);
    const allCollapsed = groups.length > 0 && groups.every((group) => state.collapsedGroups.has(group.key));
    elements.outlineToggle.textContent = allCollapsed ? 'アウトラインを展開' : 'アウトラインを折りたたむ';
    elements.outlineToggle.disabled = groups.length === 0;
  }

  function columnLetters(index) {
    let value = index;
    let letters = '';
    while (value > 0) {
      const remainder = (value - 1) % 26;
      letters = String.fromCharCode(65 + remainder) + letters;
      value = Math.floor((value - 1) / 26);
    }
    return letters;
  }
})();
