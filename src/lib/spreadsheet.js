const BLANK_HEADER_PREFIX = '未命名列';
const EXCEL_THEME = {
  header: '0B6F69',
  headerBorder: '075B56',
  bandedRow: 'EFF7F5',
  totalColumn: 'D9EEEA',
  bodyBorder: 'D8E3DF',
  bodyText: '24312C',
  white: 'FFFFFF',
};

export function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const XLSX = await loadXlsx();
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, {
          type: 'array',
          cellDates: true,
          raw: false,
        });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(sheet, {
          header: 1,
          defval: '',
          blankrows: false,
          raw: false,
        });
        resolve({ fileName: file.name, sheetName, rows });
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(file);
  });
}

export function rowsToObjects(rawRows, topRows = 2, bottomRows = 2) {
  if (!rawRows?.length) {
    return { headers: [], records: [], trimmedRows: [], removedTop: 0, removedBottom: 0 };
  }

  const safeTop = clampInteger(topRows, 0, rawRows.length);
  const bottomLimit = Math.max(0, rawRows.length - safeTop);
  const safeBottom = clampInteger(bottomRows, 0, bottomLimit);
  const end = rawRows.length - safeBottom;
  const trimmedRows = rawRows.slice(safeTop, end).filter((row) => !isBlankRow(row));

  if (!trimmedRows.length) {
    return { headers: [], records: [], trimmedRows: [], removedTop: safeTop, removedBottom: safeBottom };
  }

  const width = trimmedRows.reduce((max, row) => Math.max(max, row.length), 0);
  const headers = makeUniqueHeaders(trimmedRows[0], width);
  const records = trimmedRows.slice(1).map((row, index) => {
    const record = { __rowId: index + 1 };
    headers.forEach((header, colIndex) => {
      record[header] = row[colIndex] ?? '';
    });
    return record;
  });

  return { headers, records, trimmedRows, removedTop: safeTop, removedBottom: safeBottom };
}

export function convertNumericColumns(records, columns) {
  const numericSet = new Set(columns);
  const stats = Object.fromEntries(columns.map((column) => [column, { converted: 0, skipped: 0 }]));

  const nextRecords = records.map((record) => {
    const next = { ...record };
    for (const column of numericSet) {
      const result = toNumberValue(next[column]);
      if (result.converted) {
        next[column] = result.value;
        stats[column].converted += 1;
      } else if (String(next[column] ?? '').trim() !== '') {
        stats[column].skipped += 1;
      }
    }
    return next;
  });

  return { records: nextRecords, stats };
}

export function parseLookupText(text) {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  return lines.map((line) => {
    const parts = line.includes('\t') ? line.split('\t') : line.split(',');
    return {
      name: String(parts[0] ?? '').trim(),
      group: String(parts[1] ?? '').trim(),
    };
  }).filter((item) => item.name && item.group);
}

export function mappingRowsToRecords(rawRows) {
  const parsed = rowsToObjects(rawRows, 0, 0);
  return parsed;
}

export function applyGroupMapping(records, options) {
  const {
    nameColumn,
    mappingRecords,
    mappingNameColumn,
    mappingGroupColumn,
    groupColumnName = '分组',
    unmatchedLabel = '未分组',
  } = options;

  const lookup = new Map();
  for (const row of mappingRecords) {
    const name = normalizeLookupKey(row[mappingNameColumn]);
    const group = String(row[mappingGroupColumn] ?? '').trim();
    if (name && group) lookup.set(name, group);
  }

  const unmatched = [];
  const nextRecords = records.map((record) => {
    const key = normalizeLookupKey(record[nameColumn]);
    const group = lookup.get(key) || unmatchedLabel;
    if (!lookup.has(key) && key) unmatched.push(record[nameColumn]);
    return { ...record, [groupColumnName]: group };
  });

  return {
    records: nextRecords,
    lookupSize: lookup.size,
    unmatched: Array.from(new Set(unmatched)),
  };
}

export function buildPivot(records, config) {
  const rowFields = normalizeFieldList(config.rowFields);
  const columnFields = normalizeFieldList(config.columnFields || config.columnField);
  const valueFields = normalizeFieldList(config.valueFields || config.valueField);
  const { aggregation } = config;

  if (!records.length || !rowFields.length || !columnFields.length || !valueFields.length) {
    return { columns: [], rows: [], columnKeys: [], grandTotal: 0 };
  }

  const columnDescriptors = Array.from(
    new Map(
      records
        .map((record) => {
          const values = columnFields.map((field) => displayValue(record[field]));
          const label = values.filter(Boolean).join(' / ');
          return [JSON.stringify(values), { key: JSON.stringify(values), label }];
        })
        .filter(([, descriptor]) => descriptor.label !== ''),
    ).values(),
  ).sort((a, b) => naturalCompare(a.label, b.label));

  const hasMultipleValueFields = valueFields.length > 1;
  const valueColumnNames = columnDescriptors.flatMap((descriptor) =>
    valueFields.map((valueField) => makeValueColumnName(descriptor.label, valueField, hasMultipleValueFields)),
  );
  const totalColumnNames = valueFields.map((valueField) => makeTotalColumnName(valueField, hasMultipleValueFields));

  const groups = new Map();
  const grandCells = new Map();
  const grandTotalAccumulators = new Map();
  for (const record of records) {
    const rowKeyValues = rowFields.map((field) => displayValue(record[field]));
    const rowKey = JSON.stringify(rowKeyValues);
    const columnKeyValues = columnFields.map((field) => displayValue(record[field]));
    const columnKey = JSON.stringify(columnKeyValues);

    if (!groups.has(rowKey)) {
      groups.set(rowKey, {
        rowKeyValues,
        cells: new Map(),
        totalAccumulators: new Map(),
      });
    }

    const group = groups.get(rowKey);
    if (!group.cells.has(columnKey)) group.cells.set(columnKey, new Map());
    const cellAccumulators = group.cells.get(columnKey);
    if (!grandCells.has(columnKey)) grandCells.set(columnKey, new Map());
    const grandCellAccumulators = grandCells.get(columnKey);

    for (const valueField of valueFields) {
      const rawValue = record[valueField];
      const numericValue = Number(rawValue);
      const value = Number.isFinite(numericValue) ? numericValue : 0;
      addToAccumulator(getAccumulator(cellAccumulators, valueField), value, rawValue);
      addToAccumulator(getAccumulator(group.totalAccumulators, valueField), value, rawValue);
      addToAccumulator(getAccumulator(grandCellAccumulators, valueField), value, rawValue);
      addToAccumulator(getAccumulator(grandTotalAccumulators, valueField), value, rawValue);
    }
  }

  const pivotRows = Array.from(groups.values()).map((group) => {
    const row = {};
    rowFields.forEach((field, index) => {
      row[field] = group.rowKeyValues[index];
    });
    columnDescriptors.forEach((descriptor) => {
      const cellAccumulators = group.cells.get(descriptor.key);
      valueFields.forEach((valueField) => {
        row[makeValueColumnName(descriptor.label, valueField, hasMultipleValueFields)] = finalizeAccumulator(
          cellAccumulators?.get(valueField),
          aggregation,
        );
      });
    });
    valueFields.forEach((valueField) => {
      row[makeTotalColumnName(valueField, hasMultipleValueFields)] = finalizeAccumulator(
        group.totalAccumulators.get(valueField),
        aggregation,
      );
    });
    return row;
  });

  pivotRows.sort((a, b) => {
    for (const field of rowFields) {
      const result = naturalCompare(String(a[field] ?? ''), String(b[field] ?? ''));
      if (result !== 0) return result;
    }
    return 0;
  });

  const grandTotalRow = { __isGrandTotal: true };
  rowFields.forEach((field, index) => {
    grandTotalRow[field] = index === 0 ? '总计' : '';
  });
  columnDescriptors.forEach((descriptor) => {
    const cellAccumulators = grandCells.get(descriptor.key);
    valueFields.forEach((valueField) => {
      grandTotalRow[makeValueColumnName(descriptor.label, valueField, hasMultipleValueFields)] = finalizeAccumulator(
        cellAccumulators?.get(valueField),
        aggregation,
      );
    });
  });
  valueFields.forEach((valueField) => {
    grandTotalRow[makeTotalColumnName(valueField, hasMultipleValueFields)] = finalizeAccumulator(
      grandTotalAccumulators.get(valueField),
      aggregation,
    );
  });
  pivotRows.push(grandTotalRow);

  return {
    columns: [...rowFields, ...valueColumnNames, ...totalColumnNames],
    rows: pivotRows,
    columnKeys: columnDescriptors.map((descriptor) => descriptor.label),
    grandTotal: Number(grandTotalRow[totalColumnNames[0]] || 0),
  };
}

export async function exportWorkbook({
  sourceRows,
  mappingSourceRows,
  processedRecords,
  pivotRows,
  pivotColumns,
  unmatched,
  config,
  fileName,
}) {
  const XLSX = await loadStyledXlsx();
  const workbook = XLSX.utils.book_new();

  const grandTotalIndex = pivotRows.findIndex((row) => row.__isGrandTotal);
  const pivotExportRows = pivotRows.length
    ? stripInternalKeys(pivotRows)
    : [Object.fromEntries(pivotColumns.map((column) => [column, '']))];
  const pivotExportColumns = [...pivotColumns];
  const pivotSheet = XLSX.utils.json_to_sheet(
    pivotExportRows,
    { header: pivotExportColumns },
  );
  stylePivotSheet(XLSX, pivotSheet, {
    aggregation: config.aggregation,
    columns: pivotExportColumns,
    grandTotalIndex,
    rowFieldCount: normalizeFieldList(config.rowFields).length,
    rows: pivotExportRows,
    totalColumnCount: normalizeFieldList(config.valueFields || config.valueField).length,
  });
  XLSX.utils.book_append_sheet(workbook, pivotSheet, '透视表');

  const uploadedDataSheet = createSourceSheet(XLSX, sourceRows, {
    bottomRows: config.bottomRows,
    fallbackRows: [['暂无上传数据']],
    headerRow: config.topRows,
  });
  XLSX.utils.book_append_sheet(workbook, uploadedDataSheet, '上传数据');

  const mappingSheet = createSourceSheet(XLSX, mappingSourceRows, {
    fallbackRows: [['姓名', '分组']],
    headerRow: 0,
  });
  XLSX.utils.book_append_sheet(workbook, mappingSheet, '分组映射');

  const cleanRows = stripInternalKeys(processedRecords);
  const cleanSheet = XLSX.utils.json_to_sheet(cleanRows.length ? cleanRows : [{}]);
  styleStandardSheet(XLSX, cleanSheet, {
    columns: Object.keys(cleanRows[0] || {}),
    rows: cleanRows,
  });
  XLSX.utils.book_append_sheet(workbook, cleanSheet, '清理后数据');

  const unmatchedRows = (unmatched || []).map((name) => ({ 未匹配姓名: name }));
  const unmatchedSheet = XLSX.utils.json_to_sheet(unmatchedRows.length ? unmatchedRows : [{ 未匹配姓名: '' }]);
  styleStandardSheet(XLSX, unmatchedSheet, {
    columns: ['未匹配姓名'],
    rows: unmatchedRows,
  });
  XLSX.utils.book_append_sheet(workbook, unmatchedSheet, '未匹配名单');

  const configRows = [
    { 参数: '原始文件', 值: fileName || '' },
    { 参数: '删除前几行', 值: config.topRows },
    { 参数: '删除后几行', 值: config.bottomRows },
    { 参数: '文本数字转数值列', 值: config.numericColumns.join(', ') },
    { 参数: '主表姓名列', 值: config.nameColumn || '' },
    { 参数: '新分组列名', 值: config.groupColumnName || '' },
    { 参数: '透视表行字段', 值: config.rowFields.join(', ') },
    { 参数: '透视表列字段', 值: normalizeFieldList(config.columnFields || config.columnField).join(', ') },
    { 参数: '透视表值字段', 值: normalizeFieldList(config.valueFields || config.valueField).join(', ') },
    { 参数: '汇总方式', 值: config.aggregation || '' },
    { 参数: '导出形式', 值: '静态透视汇总（含筛选与总计样式）' },
  ];
  const configSheet = XLSX.utils.json_to_sheet(configRows);
  styleStandardSheet(XLSX, configSheet, {
    columns: ['参数', '值'],
    rows: configRows,
  });
  XLSX.utils.book_append_sheet(workbook, configSheet, '参数说明');

  const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
  XLSX.writeFile(workbook, `表格处理结果-${stamp}.xlsx`);
}

export function getPreviewRows(rows, limit = 40) {
  return rows.slice(0, limit);
}

export function formatCell(value) {
  if (value == null) return '';
  if (typeof value === 'number') {
    return Number.isInteger(value) ? String(value) : value.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
  }
  if (value instanceof Date) return value.toLocaleDateString('zh-CN');
  return String(value);
}

function clampInteger(value, min, max) {
  const number = Number.parseInt(value, 10);
  if (!Number.isFinite(number)) return min;
  return Math.min(max, Math.max(min, number));
}

function isBlankRow(row) {
  return !row || row.every((cell) => String(cell ?? '').trim() === '');
}

function makeUniqueHeaders(row, width) {
  const used = new Map();
  return Array.from({ length: width }, (_, index) => {
    const raw = String(row?.[index] ?? '').trim() || `${BLANK_HEADER_PREFIX}${index + 1}`;
    const seen = used.get(raw) || 0;
    used.set(raw, seen + 1);
    return seen ? `${raw}_${seen + 1}` : raw;
  });
}

function toNumberValue(value) {
  if (typeof value === 'number') return { value, converted: true };
  const raw = String(value ?? '').trim();
  if (!raw) return { value: '', converted: false };

  const isNegative = /^\(.*\)$/.test(raw);
  const hasPercent = raw.includes('%');
  const normalized = raw
    .replace(/[,%\s￥¥$,]/g, '')
    .replace(/^\((.*)\)$/, '$1');

  if (!normalized || normalized === '-') return { value, converted: false };
  const number = Number(normalized);
  if (!Number.isFinite(number)) return { value, converted: false };
  const signed = isNegative ? -number : number;
  return { value: hasPercent ? signed / 100 : signed, converted: true };
}

function normalizeLookupKey(value) {
  return String(value ?? '').trim().replace(/\s+/g, '').toLowerCase();
}

function displayValue(value) {
  if (value == null) return '';
  if (value instanceof Date) return value.toLocaleDateString('zh-CN');
  return String(value).trim();
}

function normalizeFieldList(fields) {
  return (Array.isArray(fields) ? fields : fields ? [fields] : []).filter(Boolean);
}

function makeValueColumnName(columnLabel, valueField, hasMultipleValueFields) {
  return hasMultipleValueFields ? `${columnLabel} | ${valueField}` : columnLabel;
}

function makeTotalColumnName(valueField, hasMultipleValueFields) {
  return hasMultipleValueFields ? `${valueField} 合计` : '合计';
}

function getAccumulator(map, key) {
  if (!map.has(key)) map.set(key, createAccumulator());
  return map.get(key);
}

function createAccumulator() {
  return { sum: 0, count: 0, max: null, min: null };
}

function addToAccumulator(accumulator, numericValue, rawValue) {
  const rawPresent = String(rawValue ?? '').trim() !== '';
  if (!rawPresent) return;
  accumulator.count += 1;
  accumulator.sum += numericValue;
  accumulator.max = accumulator.max == null ? numericValue : Math.max(accumulator.max, numericValue);
  accumulator.min = accumulator.min == null ? numericValue : Math.min(accumulator.min, numericValue);
}

function finalizeAccumulator(accumulator, aggregation) {
  if (!accumulator || accumulator.count === 0) return '';
  switch (aggregation) {
    case 'count':
      return accumulator.count;
    case 'average':
      return roundNumber(accumulator.sum / accumulator.count);
    case 'max':
      return roundNumber(accumulator.max);
    case 'min':
      return roundNumber(accumulator.min);
    case 'sum':
    default:
      return roundNumber(accumulator.sum);
  }
}

function roundNumber(value) {
  if (!Number.isFinite(value)) return 0;
  return Math.round(value * 1000000) / 1000000;
}

function naturalCompare(a, b) {
  return a.localeCompare(b, 'zh-CN', { numeric: true, sensitivity: 'base' });
}

function stripInternalKeys(records) {
  return records.map((record) => {
    const next = {};
    Object.entries(record).forEach(([key, value]) => {
      if (!key.startsWith('__')) next[key] = value;
    });
    return next;
  });
}

function stylePivotSheet(XLSX, sheet, options) {
  const {
    aggregation,
    columns,
    grandTotalIndex,
    rowFieldCount,
    rows,
    totalColumnCount,
  } = options;
  if (!columns.length) return;

  const grandTotalSheetRow = grandTotalIndex >= 0 ? grandTotalIndex + 1 : -1;
  const lastColumnIndex = columns.length - 1;
  const totalColumnStart = Math.max(rowFieldCount, columns.length - totalColumnCount);
  const numberFormat = aggregation === 'count' ? '0' : '#,##0.00;[Red]-#,##0.00';

  for (let columnIndex = 0; columnIndex < columns.length; columnIndex += 1) {
    const cell = ensureCell(XLSX, sheet, 0, columnIndex);
    cell.s = createHeaderStyle();
  }

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const sheetRow = rowIndex + 1;
    const isGrandTotal = sheetRow === grandTotalSheetRow;
    const isBanded = rowIndex % 2 === 1;

    for (let columnIndex = 0; columnIndex < columns.length; columnIndex += 1) {
      const cell = ensureCell(XLSX, sheet, sheetRow, columnIndex);
      const isValueCell = columnIndex >= rowFieldCount;
      const isTotalColumn = columnIndex >= totalColumnStart;

      cell.s = isGrandTotal
        ? createGrandTotalStyle(columnIndex < rowFieldCount ? 'left' : 'right')
        : createBodyStyle({
            align: isValueCell ? 'right' : 'left',
            banded: isBanded,
            totalColumn: isTotalColumn,
          });
      if (isValueCell && typeof cell.v === 'number') cell.z = numberFormat;
    }
  }

  const regularRowCount = grandTotalIndex >= 0 ? grandTotalIndex : rows.length;
  if (regularRowCount > 0) {
    sheet['!autofilter'] = {
      ref: `A1:${XLSX.utils.encode_col(lastColumnIndex)}${regularRowCount + 1}`,
    };
  }
  sheet['!cols'] = calculateColumnWidths(columns, rows, rowFieldCount);
  sheet['!rows'] = [{ hpt: 25 }, ...rows.map((_, index) => ({ hpt: index === grandTotalIndex ? 23 : 21 }))];
}

function createSourceSheet(XLSX, sourceRows, options) {
  const { bottomRows = 0, fallbackRows, headerRow } = options;
  const rows = Array.isArray(sourceRows) && sourceRows.length ? sourceRows : fallbackRows;
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  const columnCount = rows.reduce((maximum, row) => Math.max(maximum, row?.length || 0), 0);
  if (!columnCount) return sheet;

  const safeHeaderRow = Math.min(Math.max(0, headerRow), rows.length - 1);
  const lastDataRow = Math.max(safeHeaderRow, rows.length - Math.max(0, bottomRows) - 1);
  for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
    ensureCell(XLSX, sheet, safeHeaderRow, columnIndex).s = createHeaderStyle();
  }
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    if (rowIndex === safeHeaderRow) continue;
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      const cell = ensureCell(XLSX, sheet, rowIndex, columnIndex);
      const isDataRow = rowIndex > safeHeaderRow && rowIndex <= lastDataRow;
      cell.s = createBodyStyle({
        align: typeof cell.v === 'number' ? 'right' : 'left',
        banded: isDataRow && (rowIndex - safeHeaderRow) % 2 === 0,
      });
    }
  }

  if (lastDataRow > safeHeaderRow) {
    sheet['!autofilter'] = {
      ref: `A${safeHeaderRow + 1}:${XLSX.utils.encode_col(columnCount - 1)}${lastDataRow + 1}`,
    };
  }
  sheet['!cols'] = calculateMatrixColumnWidths(rows, columnCount);
  sheet['!rows'] = rows.map((_, rowIndex) => ({ hpt: rowIndex === safeHeaderRow ? 24 : 20 }));
  return sheet;
}

function styleStandardSheet(XLSX, sheet, { columns, rows }) {
  if (!columns.length) return;

  columns.forEach((_, columnIndex) => {
    ensureCell(XLSX, sheet, 0, columnIndex).s = createHeaderStyle();
  });
  rows.forEach((_, rowIndex) => {
    columns.forEach((__, columnIndex) => {
      const cell = ensureCell(XLSX, sheet, rowIndex + 1, columnIndex);
      cell.s = createBodyStyle({ align: typeof cell.v === 'number' ? 'right' : 'left', banded: rowIndex % 2 === 1 });
    });
  });

  if (rows.length) {
    sheet['!autofilter'] = {
      ref: `A1:${XLSX.utils.encode_col(columns.length - 1)}${rows.length + 1}`,
    };
  }
  sheet['!cols'] = calculateColumnWidths(columns, rows, columns.length);
  sheet['!rows'] = [{ hpt: 24 }, ...rows.map(() => ({ hpt: 20 }))];
}

function createHeaderStyle() {
  return {
    font: { name: 'Microsoft YaHei', sz: 11, bold: true, color: { rgb: EXCEL_THEME.white } },
    fill: { patternType: 'solid', fgColor: { rgb: EXCEL_THEME.header } },
    alignment: { horizontal: 'center', vertical: 'center' },
    border: createBorder(EXCEL_THEME.headerBorder),
  };
}

function createGrandTotalStyle(horizontal) {
  return {
    font: { name: 'Microsoft YaHei', sz: 11, bold: true, color: { rgb: EXCEL_THEME.white } },
    fill: { patternType: 'solid', fgColor: { rgb: EXCEL_THEME.header } },
    alignment: { horizontal, vertical: 'center' },
    border: createBorder(EXCEL_THEME.headerBorder),
  };
}

function createBodyStyle({ align, banded = false, totalColumn = false }) {
  const fillColor = totalColumn ? EXCEL_THEME.totalColumn : banded ? EXCEL_THEME.bandedRow : EXCEL_THEME.white;
  return {
    font: {
      name: 'Microsoft YaHei',
      sz: 10,
      bold: totalColumn,
      color: { rgb: EXCEL_THEME.bodyText },
    },
    fill: { patternType: 'solid', fgColor: { rgb: fillColor } },
    alignment: { horizontal: align, vertical: 'center' },
    border: createBorder(EXCEL_THEME.bodyBorder),
  };
}

function createBorder(color) {
  const edge = { style: 'thin', color: { rgb: color } };
  return { top: edge, right: edge, bottom: edge, left: edge };
}

function ensureCell(XLSX, sheet, row, column) {
  const address = XLSX.utils.encode_cell({ r: row, c: column });
  if (!sheet[address]) sheet[address] = { t: 's', v: '' };
  return sheet[address];
}

function calculateColumnWidths(columns, rows, rowFieldCount) {
  return columns.map((column, columnIndex) => {
    let width = displayWidth(column);
    rows.slice(0, 200).forEach((row) => {
      width = Math.max(width, displayWidth(row[column]));
    });
    const minimum = columnIndex < rowFieldCount ? 12 : 13;
    const maximum = columnIndex < rowFieldCount ? 24 : 18;
    return { wch: Math.min(maximum, Math.max(minimum, width + 2)) };
  });
}

function calculateMatrixColumnWidths(rows, columnCount) {
  return Array.from({ length: columnCount }, (_, columnIndex) => {
    let width = 0;
    rows.slice(0, 200).forEach((row) => {
      width = Math.max(width, displayWidth(row?.[columnIndex]));
    });
    return { wch: Math.min(28, Math.max(12, width + 2)) };
  });
}

function displayWidth(value) {
  return Array.from(String(value ?? '')).reduce((width, character) => width + (/[^\x00-\xff]/.test(character) ? 2 : 1), 0);
}

async function loadXlsx() {
  const module = await import('xlsx');
  return module.default || module;
}

async function loadStyledXlsx() {
  const module = await import('xlsx-js-style');
  return module.default || module;
}
