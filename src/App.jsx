import { useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  Bookmark,
  Check,
  CheckCircle2,
  CircleHelp,
  Clock3,
  Cog,
  Download,
  FileSpreadsheet,
  Info,
  Link2,
  Maximize2,
  Play,
  RefreshCw,
  RotateCcw,
  Settings2,
  Table2,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import {
  applyGroupMapping,
  buildPivot,
  convertNumericColumns,
  exportWorkbook,
  formatCell,
  getPreviewRows,
  mappingRowsToRecords,
  parseLookupText,
  readWorkbook,
  rowsToObjects,
} from './lib/spreadsheet.js';

const STEPS = [
  { key: 'upload', label: '上传数据', icon: Upload },
  { key: 'columns', label: '字段处理', icon: Settings2 },
  { key: 'mapping', label: '分组映射', icon: Link2 },
  { key: 'pivot', label: '透视表', icon: Table2 },
];

const AGGREGATIONS = [
  { value: 'sum', label: '求和' },
  { value: 'count', label: '计数' },
  { value: 'average', label: '平均值' },
  { value: 'max', label: '最大值' },
  { value: 'min', label: '最小值' },
];

const HISTORY_STORAGE_KEY = 'table-workbench-history-v1';
const PRESET_STORAGE_KEY = 'table-workbench-presets-v1';

const INITIAL_CONFIG = {
  topRows: 2,
  bottomRows: 2,
  numericColumns: [],
  nameColumn: '',
  groupColumnName: '分组',
  unmatchedLabel: '未分组',
  rowFields: [],
  columnFields: [],
  valueFields: [],
  aggregation: 'sum',
};

function App() {
  const [mainBook, setMainBook] = useState(null);
  const [mappingBook, setMappingBook] = useState(null);
  const [mappingText, setMappingText] = useState('');
  const [mappingMode, setMappingMode] = useState('upload');
  const [config, setConfig] = useState(INITIAL_CONFIG);
  const [mappingConfig, setMappingConfig] = useState({ nameColumn: '', groupColumn: '' });
  const [previewMode, setPreviewMode] = useState('pivot');
  const [activeStep, setActiveStep] = useState('upload');
  const [activeUtility, setActiveUtility] = useState('');
  const [historyItems, setHistoryItems] = useState(() => readHistoryItems());
  const [presets, setPresets] = useState(() => readPresetItems());
  const [presetName, setPresetName] = useState('');
  const [error, setError] = useState('');
  const [busyLabel, setBusyLabel] = useState('');

  const mainInputRef = useRef(null);
  const mappingInputRef = useRef(null);

  const parsedMain = useMemo(
    () => rowsToObjects(mainBook?.rows || [], config.topRows, config.bottomRows),
    [mainBook, config.topRows, config.bottomRows],
  );

  const numericResult = useMemo(
    () => convertNumericColumns(parsedMain.records, config.numericColumns),
    [parsedMain.records, config.numericColumns],
  );

  const uploadedMapping = useMemo(
    () => (mappingBook?.rows?.length ? mappingRowsToRecords(mappingBook.rows) : null),
    [mappingBook],
  );

  const pastedMappingRecords = useMemo(() => {
    return parseLookupText(mappingText).map((row) => ({
      姓名: row.name,
      分组: row.group,
    }));
  }, [mappingText]);

  const mappingRecords = mappingMode === 'upload' ? uploadedMapping?.records || [] : pastedMappingRecords;
  const effectiveMappingConfig = {
    nameColumn: mappingMode === 'upload' && uploadedMapping ? mappingConfig.nameColumn : '姓名',
    groupColumn: mappingMode === 'upload' && uploadedMapping ? mappingConfig.groupColumn : '分组',
  };

  const mappedResult = useMemo(() => {
    const canMap =
      config.nameColumn &&
      mappingRecords.length &&
      effectiveMappingConfig.nameColumn &&
      effectiveMappingConfig.groupColumn;

    if (!canMap) {
      return {
        records: numericResult.records,
        lookupSize: 0,
        unmatched: [],
        mapped: false,
      };
    }

    return {
      ...applyGroupMapping(numericResult.records, {
        nameColumn: config.nameColumn,
        mappingRecords,
        mappingNameColumn: effectiveMappingConfig.nameColumn,
        mappingGroupColumn: effectiveMappingConfig.groupColumn,
        groupColumnName: config.groupColumnName || '分组',
        unmatchedLabel: config.unmatchedLabel || '未分组',
      }),
      mapped: true,
    };
  }, [
    config.nameColumn,
    config.groupColumnName,
    config.unmatchedLabel,
    effectiveMappingConfig.groupColumn,
    effectiveMappingConfig.nameColumn,
    mappingRecords,
    numericResult.records,
  ]);

  const availableColumns = useMemo(() => {
    const columns = [...parsedMain.headers];
    if (mappedResult.mapped && config.groupColumnName && !columns.includes(config.groupColumnName)) {
      columns.unshift(config.groupColumnName);
    }
    return columns;
  }, [config.groupColumnName, mappedResult.mapped, parsedMain.headers]);

  const selectedColumnFields = useMemo(
    () => (Array.isArray(config.columnFields) ? config.columnFields : config.columnField ? [config.columnField] : []),
    [config.columnField, config.columnFields],
  );
  const selectedValueFields = useMemo(
    () => (Array.isArray(config.valueFields) ? config.valueFields : config.valueField ? [config.valueField] : []),
    [config.valueField, config.valueFields],
  );

  const pivot = useMemo(
    () =>
      buildPivot(mappedResult.records, {
        rowFields: config.rowFields,
        columnFields: selectedColumnFields,
        valueFields: selectedValueFields,
        aggregation: config.aggregation,
      }),
    [config.aggregation, config.rowFields, mappedResult.records, selectedColumnFields, selectedValueFields],
  );

  const processedPreview = useMemo(() => getPreviewRows(mappedResult.records, 36), [mappedResult.records]);
  const pivotPreview = useMemo(() => getPreviewRows(pivot.rows, 36), [pivot.rows]);
  const readyForPivot = Boolean(config.rowFields.length && selectedColumnFields.length && selectedValueFields.length);
  const activeRows = previewMode === 'pivot' ? pivotPreview : processedPreview;
  const activeColumns = previewMode === 'pivot' ? pivot.columns : availableColumns;
  const previewReady = readyForPivot && pivot.rows.length > 0;
  const summaryStatus = previewReady ? '可导出' : mainBook ? '配置中' : '未就绪';
  const footerStatusText = busyLabel || (previewReady ? '预览已生成，可导出结果' : mainBook ? '请完成字段配置并生成预览' : '请先上传主表数据');
  const mappingPreview = getPreviewRows(mappingRecords, 5);

  useEffect(() => {
    if (!parsedMain.headers.length) return;
    setConfig((current) => {
      const guessedName = current.nameColumn && parsedMain.headers.includes(current.nameColumn)
        ? current.nameColumn
        : guessColumn(parsedMain.headers, ['姓名', '人员', '员工', 'name']);

      const currentColumnFields = Array.isArray(current.columnFields)
        ? current.columnFields
        : current.columnField
          ? [current.columnField]
          : [];
      const currentValueFields = Array.isArray(current.valueFields)
        ? current.valueFields
        : current.valueField
          ? [current.valueField]
          : [];

      return {
        ...current,
        nameColumn: guessedName,
        numericColumns: current.numericColumns.filter((column) => parsedMain.headers.includes(column)),
        rowFields: current.rowFields.filter((column) => availableColumns.includes(column)),
        columnFields: currentColumnFields.filter((column) => availableColumns.includes(column)),
        valueFields: currentValueFields.filter((column) => availableColumns.includes(column)),
      };
    });
  }, [availableColumns, parsedMain.headers]);

  useEffect(() => {
    if (!uploadedMapping?.headers?.length) return;
    setMappingConfig((current) => ({
      nameColumn:
        current.nameColumn && uploadedMapping.headers.includes(current.nameColumn)
          ? current.nameColumn
          : guessColumn(uploadedMapping.headers, ['姓名', '人员', '员工', 'name']),
      groupColumn:
        current.groupColumn && uploadedMapping.headers.includes(current.groupColumn)
          ? current.groupColumn
          : guessColumn(uploadedMapping.headers, ['分组', '组别', '部门', '团队', 'group'], uploadedMapping.headers[1]),
    }));
  }, [uploadedMapping]);

  useEffect(() => {
    if (!mappedResult.mapped) return;
    setConfig((current) => {
      if (current.rowFields.includes(current.groupColumnName)) return current;
      return { ...current, rowFields: [current.groupColumnName, ...current.rowFields].filter(Boolean) };
    });
  }, [mappedResult.mapped]);

  useEffect(() => {
    saveHistoryItems(historyItems);
  }, [historyItems]);

  useEffect(() => {
    savePresetItems(presets);
  }, [presets]);

  async function handleWorkbookUpload(event, type) {
    const file = event.target.files?.[0];
    if (!file) return;
    setError('');
    setBusyLabel(type === 'main' ? '读取主表中' : '读取映射表中');
    try {
      const workbook = await readWorkbook(file);
      if (type === 'main') {
        setMainBook(workbook);
        setActiveStep('columns');
        addHistoryItem({
          type: '主表上传',
          title: workbook.fileName,
          detail: `读取 ${workbook.rows.length} 行原始数据`,
        });
      } else {
        setMappingBook(workbook);
        setMappingMode('upload');
        setActiveStep('mapping');
        addHistoryItem({
          type: '映射表上传',
          title: workbook.fileName,
          detail: `读取 ${workbook.rows.length} 行映射数据`,
        });
      }
    } catch (uploadError) {
      setError(`读取失败：${uploadError.message || '请确认文件格式为 xlsx、xls 或 csv'}`);
    } finally {
      setBusyLabel('');
      event.target.value = '';
    }
  }

  function updateConfig(patch) {
    setConfig((current) => ({ ...current, ...patch }));
  }

  function handleGeneratePreview() {
    if (!mainBook) {
      setError('请先上传主表，再生成预览。');
      return;
    }
    setPreviewMode('pivot');
    setActiveStep('pivot');
    addHistoryItem({
      type: '生成预览',
      title: config.rowFields.length ? config.rowFields.join(' / ') : '未设置行字段',
      detail: `${pivot.rows.length} 行透视结果，值字段：${selectedValueFields.join(' / ') || '未设置'}`,
    });
  }

  async function handleExport() {
    if (!mappedResult.records.length) {
      setError('没有可导出的数据。');
      return;
    }
    setBusyLabel('导出 Excel 中');
    try {
      const mappingSourceRows = mappingMode === 'upload' && mappingBook?.rows?.length
        ? mappingBook.rows
        : [
            ['姓名', '分组'],
            ...mappingRecords.map((row) => [
              row[effectiveMappingConfig.nameColumn] ?? '',
              row[effectiveMappingConfig.groupColumn] ?? '',
            ]),
          ];
      await exportWorkbook({
        sourceRows: mainBook?.rows || [],
        mappingSourceRows,
        processedRecords: mappedResult.records,
        pivotRows: pivot.rows,
        pivotColumns: pivot.columns,
        unmatched: mappedResult.unmatched,
        config,
        fileName: mainBook?.fileName,
      });
      addHistoryItem({
        type: '导出成功',
        title: mainBook?.fileName || '处理结果',
        detail: `${mappedResult.records.length} 行清理数据，${pivot.rows.length} 行透视结果`,
      });
    } catch (exportError) {
      setError(`导出失败：${exportError.message || '请稍后重试'}`);
    } finally {
      setBusyLabel('');
    }
  }

  function resetAll() {
    setMainBook(null);
    setMappingBook(null);
    setMappingText('');
    setMappingMode('upload');
    setConfig(INITIAL_CONFIG);
    setMappingConfig({ nameColumn: '', groupColumn: '' });
    setPreviewMode('pivot');
    setActiveStep('upload');
    setError('');
  }

  function addHistoryItem(item) {
    const createdAt = new Date().toISOString();
    setHistoryItems((current) => [
      {
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        createdAt,
        ...item,
      },
      ...current,
    ].slice(0, 30));
  }

  function handleSavePreset() {
    const existingPreset = presets.find((preset) => normalizePresetName(preset.name) === normalizePresetName(presetName));
    const result = createPresetFromCurrentState({
      config,
      createdAt: existingPreset?.createdAt,
      effectiveMappingConfig,
      id: existingPreset?.id,
      mappingRecords,
      name: presetName,
      selectedColumnFields,
      selectedValueFields,
    });

    if (result.error) {
      setError(result.error);
      return;
    }

    setPresets((current) => upsertPreset(current, result.preset));
    setPresetName('');
    setError('');
    addHistoryItem({
      type: existingPreset ? '更新预设' : '保存预设',
      title: result.preset.name,
      detail: `${result.preset.config.rowFields.length} 个行字段，${result.preset.mappingPairs.length} 条映射`,
    });
  }

  function handleApplyPreset(preset) {
    const validation = validatePresetAgainstMainHeaders(preset, parsedMain.headers);
    if (!validation.ok) {
      setError(validation.message);
      return;
    }

    setConfig(normalizePresetConfig(preset.config));
    setMappingBook(null);
    setMappingMode('paste');
    setMappingText(mappingPairsToText(preset.mappingPairs));
    setPreviewMode('pivot');
    setActiveStep('pivot');
    setActiveUtility('');
    setError('');
    addHistoryItem({
      type: '套用预设',
      title: preset.name,
      detail: '已套用字段配置并生成预览',
    });
  }

  function handleDeletePreset(presetId) {
    setPresets((current) => current.filter((preset) => preset.id !== presetId));
  }

  return (
    <div className="app-shell">
      <header className="app-header">
        <div className="brand">
          <div className="brand-mark">
            <FileSpreadsheet size={22} aria-hidden="true" />
          </div>
          <h1>表格自动处理台</h1>
        </div>

        <div className="header-tools" aria-label="工具">
          <button
            aria-controls="utility-drawer"
            aria-expanded={activeUtility === 'presets'}
            className={`icon-text-button ${activeUtility === 'presets' ? 'is-active' : ''}`}
            onClick={() => setActiveUtility('presets')}
            type="button"
            title="预设"
          >
            <Bookmark size={17} aria-hidden="true" />
            预设
          </button>
          <button
            aria-controls="utility-drawer"
            aria-expanded={activeUtility === 'help'}
            className={`icon-text-button ${activeUtility === 'help' ? 'is-active' : ''}`}
            onClick={() => setActiveUtility('help')}
            type="button"
            title="帮助"
          >
            <CircleHelp size={17} aria-hidden="true" />
            帮助
          </button>
          <button
            aria-controls="utility-drawer"
            aria-expanded={activeUtility === 'history'}
            className={`icon-text-button ${activeUtility === 'history' ? 'is-active' : ''}`}
            onClick={() => setActiveUtility('history')}
            type="button"
            title="历史记录"
          >
            <Clock3 size={17} aria-hidden="true" />
            历史记录
          </button>
          <button
            aria-controls="utility-drawer"
            aria-expanded={activeUtility === 'settings'}
            className={`icon-text-button ${activeUtility === 'settings' ? 'is-active' : ''}`}
            onClick={() => setActiveUtility('settings')}
            type="button"
            title="设置"
          >
            <Cog size={17} aria-hidden="true" />
            设置
          </button>
        </div>
      </header>

      <div className="app-body">
        <aside className="sidebar" aria-label="处理步骤">
          <nav className="stepper">
            {STEPS.map((step, index) => {
              const isActive = activeStep === step.key;
              const isDone =
                (step.key === 'upload' && Boolean(mainBook)) ||
                (step.key === 'columns' && Boolean(parsedMain.records.length)) ||
                (step.key === 'mapping' && mappedResult.mapped) ||
                (step.key === 'pivot' && Boolean(pivot.rows.length));
              const helperText = ['上传主表文件', '选择字段与类型', '姓名到分组的映射', '配置并预览结果'][index];

              return (
                <button
                  className={`step ${isActive ? 'is-active' : ''} ${isDone ? 'is-done' : ''}`}
                  key={step.key}
                  onClick={() => setActiveStep(step.key)}
                  type="button"
                >
                  <span className="step-index">{isDone ? <Check size={15} /> : index + 1}</span>
                  <span className="step-copy">
                    <strong>{step.label}</strong>
                    <small>{helperText}</small>
                  </span>
                </button>
              );
            })}
          </nav>

          <div className="summary-card">
            <h2>处理摘要</h2>
            <dl>
              <div>
                <dt>源文件：</dt>
                <dd>{mainBook?.fileName || '未上传'}</dd>
              </div>
              <div>
                <dt>数据行：</dt>
                <dd>{parsedMain.records.length || '-'}</dd>
              </div>
              <div>
                <dt>列数：</dt>
                <dd>{parsedMain.headers.length || '-'}</dd>
              </div>
              <div>
                <dt>删除规则：</dt>
                <dd>前 {config.topRows} 行 / 后 {config.bottomRows} 行</dd>
              </div>
              <div>
                <dt>状态：</dt>
                <dd className={previewReady ? 'summary-ok' : 'summary-warn'}>{summaryStatus}</dd>
              </div>
            </dl>
          </div>
        </aside>

        <main className="workspace">
          {error ? (
            <div className="alert" role="alert">
              <AlertTriangle size={18} aria-hidden="true" />
              {error}
              <button onClick={() => setError('')} type="button" title="关闭">
                <X size={16} />
              </button>
            </div>
          ) : null}

          <section className="top-grid">
            <div className="surface upload-band">
              <h2>上传主表</h2>
              <button className="dropzone hero-dropzone" onClick={() => mainInputRef.current?.click()} type="button">
                <Upload size={34} aria-hidden="true" />
                <span>{mainBook?.fileName || '将 Excel/CSV 文件拖拽到此处，或'}</span>
                <b>选择文件</b>
                <small>{mainBook ? `${mainBook.rows.length} 行原始数据` : '支持 .xlsx、.xls、.csv，最大 100MB'}</small>
              </button>
              <input
                accept=".xlsx,.xls,.csv"
                className="sr-only"
                onChange={(event) => handleWorkbookUpload(event, 'main')}
                ref={mainInputRef}
                type="file"
              />
            </div>

            <div className="surface trim-panel">
              <h2>删除前后行</h2>
              <label className="trim-check">
                <input checked readOnly type="checkbox" />
                <span>删除前 {config.topRows} 行 / 后 {config.bottomRows} 行</span>
              </label>
              <div className="trim-inline">
                <NumberField
                  label="前"
                  min={0}
                  value={config.topRows}
                  onChange={(topRows) => updateConfig({ topRows })}
                />
                <span>行</span>
                <NumberField
                  label="后"
                  min={0}
                  value={config.bottomRows}
                  onChange={(bottomRows) => updateConfig({ bottomRows })}
                />
                <span>行</span>
              </div>
            </div>
          </section>

          <section className="config-grid">
            <div className="surface field-panel">
              <div className="surface-title">
                <h2>字段处理</h2>
                <div className="micro-actions">
                  <button type="button" onClick={() => updateConfig({ numericColumns: parsedMain.headers })}>全选</button>
                  <button type="button" onClick={() => updateConfig({ numericColumns: [] })}>清空</button>
                </div>
              </div>
              <FieldLabelWithHelp
                label="文本数字转数值列"
                helpText="选择以文本格式保存的数字列，处理时会转换为可计算的数值。"
              />
              <ColumnPicker
                columns={parsedMain.headers}
                selected={config.numericColumns}
                onChange={(numericColumns) => updateConfig({ numericColumns })}
                emptyLabel="上传主表后显示字段"
              />
              <SelectField
                label="姓名列（用于分组映射）"
                helpText="选择主表中的姓名列，用于匹配姓名与分组映射关系。"
                value={config.nameColumn}
                options={parsedMain.headers}
                onChange={(nameColumn) => updateConfig({ nameColumn })}
              />
              <div className="status-line">
                <CheckCircle2 size={15} aria-hidden="true" />
                已识别 {config.nameColumn ? 1 : 0} 列姓名，已选择 {config.numericColumns.length} 列转数值，共 {parsedMain.headers.length} 列
              </div>
              <button className="secondary-button compact-button" onClick={() => setPreviewMode('processed')} type="button">
                <RefreshCw size={15} aria-hidden="true" />
                刷新预览
              </button>
            </div>

            <div className="surface mapping-panel">
              <div aria-label="映射方式" className="tab-strip" role="tablist">
                <button
                  aria-selected={mappingMode === 'upload'}
                  className={mappingMode === 'upload' ? 'is-active' : ''}
                  onClick={() => setMappingMode('upload')}
                  role="tab"
                  type="button"
                >
                  上传映射表
                </button>
                <button
                  aria-selected={mappingMode === 'paste'}
                  className={mappingMode === 'paste' ? 'is-active' : ''}
                  onClick={() => setMappingMode('paste')}
                  role="tab"
                  type="button"
                >
                  粘贴映射
                </button>
              </div>
              {mappingMode === 'upload' ? (
                <>
                  <button className="dropzone mapping-dropzone" onClick={() => mappingInputRef.current?.click()} type="button">
                    <Upload size={30} aria-hidden="true" />
                    <span>{mappingBook?.fileName || '上传映射表（Excel/CSV）'}</span>
                    <b>选择文件</b>
                    <small>或拖拽文件到此处</small>
                  </button>
                  <input
                    accept=".xlsx,.xls,.csv"
                    className="sr-only"
                    onChange={(event) => handleWorkbookUpload(event, 'mapping')}
                    ref={mappingInputRef}
                    type="file"
                  />
                </>
              ) : (
                <textarea
                  aria-label="粘贴映射"
                  className="mapping-textarea"
                  onChange={(event) => setMappingText(event.target.value)}
                  placeholder="每行一条映射，格式：姓名,分组"
                  value={mappingText}
                />
              )}
              <MappingPreview rows={mappingPreview} nameColumn={effectiveMappingConfig.nameColumn} groupColumn={effectiveMappingConfig.groupColumn} />
              <div className="status-line strong">
                <CheckCircle2 size={15} aria-hidden="true" />
                有效映射：{mappingRecords.length} 行
              </div>
            </div>

            <div className="surface pivot-panel">
              <h2>透视表字段</h2>
              <div className="pivot-selects">
                <div className="row-field-picker">
                  <span className="field-label">行字段</span>
                  <SelectedFieldBox
                    columns={availableColumns}
                    selected={config.rowFields}
                    onChange={(rowFields) => updateConfig({ rowFields })}
                  />
                </div>
                <div className="row-field-picker">
                  <span className="field-label">列字段</span>
                  <SelectedFieldBox
                    columns={availableColumns}
                    emptyLabel="尚未选择列字段"
                    selected={selectedColumnFields}
                    onChange={(columnFields) => updateConfig({ columnFields })}
                  />
                </div>
                <div className="row-field-picker">
                  <span className="field-label">值字段</span>
                  <SelectedFieldBox
                    columns={availableColumns}
                    emptyLabel="尚未选择值字段"
                    selected={selectedValueFields}
                    onChange={(valueFields) => updateConfig({ valueFields })}
                  />
                </div>
                <SelectField
                  label="聚合方式"
                  value={config.aggregation}
                  options={AGGREGATIONS}
                  onChange={(aggregation) => updateConfig({ aggregation })}
                />
              </div>
              <button className="primary-button wide-action" onClick={handleGeneratePreview} type="button">
                <Play size={16} aria-hidden="true" />
                生成预览
              </button>
            </div>
          </section>

          <section className="preview-section">
            <div className="preview-header">
              <h2>{previewMode === 'pivot' ? '透视预览（前 100 行）' : '清理后数据预览'}</h2>
              <div className="preview-actions">
                <button className="secondary-button" onClick={handleExport} type="button">
                  <Download size={15} aria-hidden="true" />
                  导出预览
                </button>
                <button className="secondary-button" type="button">
                  <Maximize2 size={15} aria-hidden="true" />
                  全屏查看
                </button>
              </div>
            </div>
            <DataPreview
              columns={activeColumns}
              emptyLabel={previewMode === 'pivot' ? '暂无透视预览，请上传主表并配置字段后生成。' : '暂无清理后数据，请先上传主表。'}
              rows={activeRows}
            />
          </section>
        </main>
      </div>

      <footer className="export-footer">
        <div className={`footer-status ${previewReady ? 'is-ready' : ''}`}>
          <CheckCircle2 size={22} aria-hidden="true" />
          <span>{footerStatusText}</span>
        </div>
        <div className="footer-actions">
          <button className="outline-button" onClick={() => setActiveStep('mapping')} type="button">
            <ArrowLeft size={18} aria-hidden="true" />
            上一步
          </button>
          <button className="export-button large-export" onClick={handleExport} type="button">
            <FileSpreadsheet size={20} aria-hidden="true" />
            导出 Excel
          </button>
        </div>
      </footer>

      {activeUtility ? (
        <UtilityDrawer
          activeUtility={activeUtility}
          config={config}
          historyItems={historyItems}
          mappingCount={mappingRecords.length}
          mainBook={mainBook}
          mappedCount={mappedResult.records.length}
          onApplyPreset={handleApplyPreset}
          onClearHistory={() => setHistoryItems([])}
          onClose={() => setActiveUtility('')}
          onDeletePreset={handleDeletePreset}
          onResetAll={resetAll}
          onResetConfig={() => setConfig(INITIAL_CONFIG)}
          onSavePreset={handleSavePreset}
          presetName={presetName}
          presets={presets}
          parsedCount={parsedMain.records.length}
          setPresetName={setPresetName}
          updateConfig={updateConfig}
        />
      ) : null}
    </div>
  );
}

function UtilityDrawer({
  activeUtility,
  config,
  historyItems,
  mappingCount,
  mainBook,
  mappedCount,
  onApplyPreset,
  onClearHistory,
  onClose,
  onDeletePreset,
  onResetAll,
  onResetConfig,
  onSavePreset,
  presetName,
  presets,
  parsedCount,
  setPresetName,
  updateConfig,
}) {
  const drawerTitle = {
    help: '帮助',
    history: '历史记录',
    presets: '预设',
    settings: '设置',
  }[activeUtility];

  return (
    <div className="utility-layer">
      <button aria-label="关闭工具面板" className="utility-backdrop" onClick={onClose} type="button" />
      <aside aria-labelledby="utility-title" aria-modal="true" className="utility-drawer" id="utility-drawer" role="dialog">
        <div className="utility-header">
          <div>
            <span>工具面板</span>
            <h2 id="utility-title">{drawerTitle}</h2>
          </div>
          <button aria-label="关闭" className="utility-close" onClick={onClose} type="button">
            <X size={18} aria-hidden="true" />
          </button>
        </div>

        {activeUtility === 'help' ? <HelpContent /> : null}
        {activeUtility === 'history' ? (
          <HistoryContent historyItems={historyItems} onClearHistory={onClearHistory} />
        ) : null}
        {activeUtility === 'presets' ? (
          <PresetContent
            mainBook={mainBook}
            onApplyPreset={onApplyPreset}
            onDeletePreset={onDeletePreset}
            onSavePreset={onSavePreset}
            presetName={presetName}
            presets={presets}
            setPresetName={setPresetName}
          />
        ) : null}
        {activeUtility === 'settings' ? (
          <SettingsContent
            config={config}
            mappingCount={mappingCount}
            mainBook={mainBook}
            mappedCount={mappedCount}
            onResetAll={onResetAll}
            onResetConfig={onResetConfig}
            parsedCount={parsedCount}
            updateConfig={updateConfig}
          />
        ) : null}
      </aside>
    </div>
  );
}

function HelpContent() {
  return (
    <div className="utility-content">
      <section className="utility-card">
        <h3>推荐流程</h3>
        <ol className="help-steps">
          <li>
            <strong>上传主表</strong>
            <span>保留默认删除前 2 行、后 2 行，或按源表格式调整。</span>
          </li>
          <li>
            <strong>选择字段</strong>
            <span>勾选需要转成数字的列，并选择姓名列。</span>
          </li>
          <li>
            <strong>建立分组</strong>
            <span>上传映射表，或粘贴“姓名,分组”的两列文本。</span>
          </li>
          <li>
            <strong>生成透视表</strong>
            <span>设置行字段、列字段、值字段和聚合方式后预览导出。</span>
          </li>
        </ol>
      </section>

      <section className="utility-card">
        <h3>字段选择建议</h3>
        <div className="hint-list">
          <p>行字段通常选择“分组 + 品类/部门/月份”等维度。</p>
          <p>列字段适合选择月份、状态、区域等会展开成多列的字段。</p>
          <p>值字段建议使用已转数字的金额、数量、件数、成本等字段。</p>
        </div>
      </section>
    </div>
  );
}

function HistoryContent({ historyItems, onClearHistory }) {
  return (
    <div className="utility-content">
      <section className="utility-card">
        <div className="utility-card-title">
          <h3>最近操作</h3>
          <button disabled={!historyItems.length} onClick={onClearHistory} type="button">
            清空
          </button>
        </div>
        {historyItems.length ? (
          <ol className="history-list">
            {historyItems.map((item) => (
              <li key={item.id}>
                <div>
                  <strong>{item.title}</strong>
                  <span>{item.detail}</span>
                </div>
                <time dateTime={item.createdAt}>{formatHistoryTime(item.createdAt)}</time>
                <b>{item.type}</b>
              </li>
            ))}
          </ol>
        ) : (
          <div className="drawer-empty">
            <Clock3 size={28} aria-hidden="true" />
            <span>暂无历史记录</span>
          </div>
        )}
      </section>
    </div>
  );
}

function PresetContent({
  mainBook,
  onApplyPreset,
  onDeletePreset,
  onSavePreset,
  presetName,
  presets,
  setPresetName,
}) {
  return (
    <div className="utility-content">
      <section className="utility-card">
        <h3>保存当前配置</h3>
        <div className="preset-form">
          <TextField label="预设名称" value={presetName} onChange={setPresetName} />
          <button className="primary-button" onClick={onSavePreset} type="button">
            <Bookmark size={15} aria-hidden="true" />
            保存为预设
          </button>
        </div>
      </section>

      <section className="utility-card">
        <div className="utility-card-title">
          <h3>本地预设</h3>
          <span className="utility-count">{presets.length} 个</span>
        </div>
        {presets.length ? (
          <ol className="preset-list">
            {presets.map((preset) => (
              <li key={preset.id}>
                <div className="preset-main">
                  <strong>{preset.name}</strong>
                  <span>{formatPresetSummary(preset)}</span>
                  <time dateTime={preset.updatedAt}>更新于 {formatHistoryTime(preset.updatedAt)}</time>
                </div>
                <div className="preset-actions">
                  <button className="secondary-button" onClick={() => onApplyPreset(preset)} type="button">
                    <Play size={14} aria-hidden="true" />
                    套用并预览
                  </button>
                  <button aria-label={`删除预设 ${preset.name}`} className="icon-danger-button" onClick={() => onDeletePreset(preset.id)} type="button">
                    <Trash2 size={15} aria-hidden="true" />
                  </button>
                </div>
              </li>
            ))}
          </ol>
        ) : (
          <div className="drawer-empty">
            <Bookmark size={28} aria-hidden="true" />
            <span>暂无预设</span>
          </div>
        )}
        {!mainBook ? <p className="preset-note">套用预设前请先上传主表。</p> : null}
      </section>
    </div>
  );
}

function SettingsContent({
  config,
  mappingCount,
  mainBook,
  mappedCount,
  onResetAll,
  onResetConfig,
  parsedCount,
  updateConfig,
}) {
  return (
    <div className="utility-content">
      <section className="utility-card">
        <h3>当前参数</h3>
        <div className="settings-grid">
          <NumberField
            label="删除前"
            min={0}
            value={config.topRows}
            onChange={(topRows) => updateConfig({ topRows })}
          />
          <NumberField
            label="删除后"
            min={0}
            value={config.bottomRows}
            onChange={(bottomRows) => updateConfig({ bottomRows })}
          />
          <TextField
            label="分组列名"
            value={config.groupColumnName}
            onChange={(groupColumnName) => updateConfig({ groupColumnName })}
          />
          <TextField
            label="未匹配名称"
            value={config.unmatchedLabel}
            onChange={(unmatchedLabel) => updateConfig({ unmatchedLabel })}
          />
        </div>
      </section>

      <section className="utility-card">
        <h3>工作台状态</h3>
        <dl className="settings-stats">
          <div>
            <dt>主表</dt>
            <dd>{mainBook?.fileName || '未上传'}</dd>
          </div>
          <div>
            <dt>清理后</dt>
            <dd>{parsedCount || 0} 行</dd>
          </div>
          <div>
            <dt>映射</dt>
            <dd>{mappingCount || 0} 行</dd>
          </div>
          <div>
            <dt>输出</dt>
            <dd>{mappedCount || 0} 行</dd>
          </div>
        </dl>
      </section>

      <section className="utility-card">
        <h3>重置</h3>
        <div className="drawer-actions">
          <button className="secondary-button" onClick={onResetConfig} type="button">
            <RotateCcw size={15} aria-hidden="true" />
            恢复默认参数
          </button>
          <button className="outline-button danger-lite" onClick={onResetAll} type="button">
            清空工作台
          </button>
        </div>
      </section>
    </div>
  );
}

function PanelHeader({ title, icon: Icon, meta }) {
  return (
    <div className="panel-header">
      <div>
        <Icon size={18} aria-hidden="true" />
        <h3>{title}</h3>
      </div>
      <span>{meta}</span>
    </div>
  );
}

function Metric({ label, value, tone = 'neutral' }) {
  return (
    <div className={`metric metric-${tone}`}>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  );
}

function NumberField({ label, value, min = 0, onChange }) {
  return (
    <label className="input-field">
      <span>{label}</span>
      <input
        min={min}
        onChange={(event) => onChange(Number(event.target.value))}
        type="number"
        value={value}
      />
    </label>
  );
}

function TextField({ label, value, onChange }) {
  return (
    <label className="input-field">
      <span>{label}</span>
      <input onChange={(event) => onChange(event.target.value)} type="text" value={value} />
    </label>
  );
}

function SelectField({ label, helpText = '', value, options, onChange }) {
  const controlId = useId();
  const normalizedOptions = options.map((option) => {
    if (typeof option === 'string') return { value: option, label: option };
    return option;
  });

  return (
    <div className="input-field">
      {helpText ? (
        <FieldLabelWithHelp htmlFor={controlId} label={label} helpText={helpText} />
      ) : (
        <label htmlFor={controlId}>{label}</label>
      )}
      <select id={controlId} onChange={(event) => onChange(event.target.value)} value={value}>
        <option value="">选择字段</option>
        {normalizedOptions.map((option) => (
          <option key={option.value} value={option.value}>
            {option.label}
          </option>
        ))}
      </select>
    </div>
  );
}

function FieldLabelWithHelp({ htmlFor, label, helpText }) {
  return (
    <span className="field-label-with-info">
      {htmlFor ? <label htmlFor={htmlFor}>{label}</label> : <span>{label}</span>}
      <span className="field-help">
        <button aria-label={`${label}说明`} className="field-help-button" type="button">
          <Info size={14} aria-hidden="true" />
        </button>
        <span className="field-help-tooltip" role="tooltip">{helpText}</span>
      </span>
    </span>
  );
}

function ColumnPicker({ columns, selected, onChange, emptyLabel, compact = false }) {
  const selectedSet = new Set(selected);

  function toggle(column) {
    if (selectedSet.has(column)) {
      onChange(selected.filter((item) => item !== column));
    } else {
      onChange([...selected, column]);
    }
  }

  if (!columns.length) {
    return (
      <div className="empty-state field-empty" aria-label={emptyLabel}>
        <span>{emptyLabel}</span>
      </div>
    );
  }

  return (
    <div className={`column-picker ${compact ? 'is-compact' : ''}`}>
      {columns.map((column) => (
        <label className="check-row" key={column} title={column}>
          <input checked={selectedSet.has(column)} onChange={() => toggle(column)} type="checkbox" />
          <span>{column}</span>
        </label>
      ))}
    </div>
  );
}

function SelectedFieldBox({ columns, selected, onChange, emptyLabel = '尚未选择行字段' }) {
  const selectedSet = new Set(selected);

  function removeField(field) {
    onChange(selected.filter((item) => item !== field));
  }

  return (
    <div className="selected-field-box">
      <div className="selected-tags">
        {selected.length ? (
          selected.map((field) => (
            <button key={field} onClick={() => removeField(field)} type="button">
              {field}
              <X size={13} aria-hidden="true" />
            </button>
          ))
        ) : (
          <span>{emptyLabel}</span>
        )}
      </div>
      <select
        onChange={(event) => {
          const value = event.target.value;
          if (value && !selectedSet.has(value)) onChange([...selected, value]);
          event.target.value = '';
        }}
        value=""
      >
        <option value="">添加字段</option>
        {columns.map((column) => (
          <option key={column} value={column}>
            {column}
          </option>
        ))}
      </select>
    </div>
  );
}

function MappingPreview({ rows, nameColumn, groupColumn }) {
  return (
    <div className="mapping-preview">
      <div className="mapping-preview-header">
        <strong>映射预览（前 5 行）</strong>
        <span>共 {rows.length} 行</span>
      </div>
      {rows.length ? (
        <table>
          <thead>
            <tr>
              <th>姓名</th>
              <th>分组</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((row, index) => (
              <tr key={`${row[nameColumn]}-${index}`}>
                <td>{formatCell(row[nameColumn])}</td>
                <td>{formatCell(row[groupColumn])}</td>
              </tr>
            ))}
          </tbody>
        </table>
      ) : (
        <div className="empty-state mapping-empty">暂无映射数据</div>
      )}
    </div>
  );
}

function DataPreview({ columns, rows, emptyLabel }) {
  if (!columns.length || !rows.length) {
    return (
      <div className="preview-empty">
        <span>{emptyLabel}</span>
      </div>
    );
  }

  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            {columns.map((column) => (
              <th key={column}>{column}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={row.__rowId || rowIndex}>
              {columns.map((column) => (
                <td key={column}>{formatCell(row[column])}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function guessColumn(headers, keywords, fallback = '') {
  const found = headers.find((header) => {
    const normalized = String(header).toLowerCase();
    return keywords.some((keyword) => normalized.includes(String(keyword).toLowerCase()));
  });
  return found || fallback || headers[0] || '';
}

function sumNumericConversions(stats) {
  return Object.values(stats || {}).reduce((sum, item) => sum + item.converted, 0);
}

function createPresetFromCurrentState({
  config,
  createdAt,
  effectiveMappingConfig,
  id,
  mappingRecords,
  name,
  selectedColumnFields,
  selectedValueFields,
}) {
  const presetName = String(name || '').trim();
  const presetConfig = {
    topRows: config.topRows,
    bottomRows: config.bottomRows,
    numericColumns: [...config.numericColumns],
    nameColumn: config.nameColumn || '',
    groupColumnName: config.groupColumnName || '分组',
    unmatchedLabel: config.unmatchedLabel || '未分组',
    rowFields: [...config.rowFields],
    columnFields: [...selectedColumnFields],
    valueFields: [...selectedValueFields],
    aggregation: config.aggregation || 'sum',
  };
  const mappingPairs = extractMappingPairs(mappingRecords, effectiveMappingConfig);
  const missing = [];

  if (!presetName) missing.push('预设名称');
  if (!presetConfig.nameColumn) missing.push('姓名列');
  if (!presetConfig.rowFields.length) missing.push('行字段');
  if (!presetConfig.columnFields.length) missing.push('列字段');
  if (!presetConfig.valueFields.length) missing.push('值字段');
  if (!presetConfig.aggregation) missing.push('聚合方式');
  if (!mappingPairs.length) missing.push('映射数据');

  if (missing.length) {
    return { error: `保存预设前请补齐：${missing.join('、')}。` };
  }

  const now = new Date().toISOString();
  return {
    preset: {
      id: id || `preset-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      name: presetName,
      createdAt: createdAt || now,
      updatedAt: now,
      config: presetConfig,
      mappingPairs,
    },
  };
}

function extractMappingPairs(mappingRecords, effectiveMappingConfig) {
  const nameColumn = effectiveMappingConfig.nameColumn;
  const groupColumn = effectiveMappingConfig.groupColumn;

  return mappingRecords
    .map((row) => ({
      name: String(row[nameColumn] ?? '').trim(),
      group: String(row[groupColumn] ?? '').trim(),
    }))
    .filter((item) => item.name && item.group);
}

function validatePresetAgainstMainHeaders(preset, headers) {
  if (!headers.length) {
    return { ok: false, message: '请先上传主表后再套用预设。' };
  }

  if (!preset.mappingPairs?.length) {
    return { ok: false, message: `预设“${preset.name}”没有保存映射数据。` };
  }

  const config = normalizePresetConfig(preset.config);
  const headerSet = new Set(headers);
  const generatedGroupColumn = config.groupColumnName || '分组';
  const requiredFields = uniqueStrings([
    ...config.numericColumns,
    config.nameColumn,
    ...config.rowFields.filter((field) => field !== generatedGroupColumn),
    ...config.columnFields.filter((field) => field !== generatedGroupColumn),
    ...config.valueFields.filter((field) => field !== generatedGroupColumn),
  ]);
  const missingFields = requiredFields.filter((field) => !headerSet.has(field));

  if (missingFields.length) {
    return { ok: false, message: `预设字段缺失：${missingFields.join('、')}` };
  }

  return { ok: true };
}

function mappingPairsToText(mappingPairs) {
  return mappingPairs.map((item) => `${item.name},${item.group}`).join('\n');
}

function upsertPreset(presets, preset) {
  const normalizedName = normalizePresetName(preset.name);
  const next = presets.filter((item) => item.id !== preset.id && normalizePresetName(item.name) !== normalizedName);
  return [preset, ...next].slice(0, 50);
}

function formatPresetSummary(preset) {
  const config = normalizePresetConfig(preset.config);
  return `${config.rowFields.join(' / ')} · ${config.columnFields.join(' / ')} · ${config.valueFields.join(' / ')} · 映射 ${preset.mappingPairs?.length || 0} 条`;
}

function normalizePresetConfig(config = {}) {
  return {
    ...INITIAL_CONFIG,
    ...config,
    numericColumns: normalizeStringArray(config.numericColumns),
    rowFields: normalizeStringArray(config.rowFields),
    columnFields: normalizeStringArray(config.columnFields || config.columnField),
    valueFields: normalizeStringArray(config.valueFields || config.valueField),
  };
}

function normalizeStringArray(value) {
  return (Array.isArray(value) ? value : value ? [value] : [])
    .map((item) => String(item || '').trim())
    .filter(Boolean);
}

function normalizePresetName(value) {
  return String(value || '').trim().toLowerCase();
}

function uniqueStrings(values) {
  return Array.from(new Set(values.map((value) => String(value || '').trim()).filter(Boolean)));
}

function readHistoryItems() {
  if (typeof window === 'undefined') return [];

  try {
    const stored = window.localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!stored) return [];
    const parsed = JSON.parse(stored);
    return Array.isArray(parsed) ? parsed.slice(0, 30) : [];
  } catch {
    return [];
  }
}

function saveHistoryItems(items) {
  if (typeof window === 'undefined') return;

  try {
    window.localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(items));
  } catch {
    // Local storage may be unavailable in privacy-restricted browser contexts.
  }
}

function readPresetItems() {
  if (typeof window === 'undefined') return [];

  try {
    const stored = window.localStorage.getItem(PRESET_STORAGE_KEY);
    if (!stored) return [];
    const parsed = JSON.parse(stored);
    if (!Array.isArray(parsed)) return [];

    return parsed
      .map((preset) => ({
        id: preset.id || `preset-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        name: String(preset.name || '').trim(),
        createdAt: preset.createdAt || new Date().toISOString(),
        updatedAt: preset.updatedAt || preset.createdAt || new Date().toISOString(),
        config: normalizePresetConfig(preset.config),
        mappingPairs: Array.isArray(preset.mappingPairs)
          ? preset.mappingPairs
              .map((item) => ({
                name: String(item.name || '').trim(),
                group: String(item.group || '').trim(),
              }))
              .filter((item) => item.name && item.group)
          : [],
      }))
      .filter((preset) => preset.name)
      .slice(0, 50);
  } catch {
    return [];
  }
}

function savePresetItems(items) {
  if (typeof window === 'undefined') return;

  try {
    window.localStorage.setItem(PRESET_STORAGE_KEY, JSON.stringify(items));
  } catch {
    // Local storage may be unavailable in privacy-restricted browser contexts.
  }
}

function formatHistoryTime(value) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return '-';

  return new Intl.DateTimeFormat('zh-CN', {
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date);
}

export default App;
