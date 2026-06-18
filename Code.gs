/**
 * CONFIGURATION & CONSTANTS
 */
const PERFORMANCE_PACK_CONFIG = Object.freeze({
  appTitle: 'Supply Performance Pack',
  spreadsheetIdProperty: 'PERFORMANCE_PACK_SHEET_ID',
  defaultSpreadsheetId: '18CX6V9B0-dGi9Y1YmVVU_klJy6HOZHKzNfvIeq-kbUE',
  sheets: {
    otif: 'OTIF',
    backlogsStockouts: 'BL_SO',
    forecastAccuracyBias: 'FA_Bias',
    adherenceToPlan: 'Aderence_To_Plan',
    leadTime: 'E2E_Lead_Time',
    constraints: 'Constraints_L3_L4',
    demandChanges: 'Demand_Changes_GRAPI',
    operationalBias: ['Operational_Bias', 'Operacional_Bias'],
    networkCapacity: 'Network_Capacity',
  },
  monthOrder: {
    january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
    july: 7, august: 8, september: 9, october: 10, november: 11, december: 12,
    enero: 1, febrero: 2, marzo: 3, abril: 4, mayo: 5, junio: 6,
    julio: 7, agosto: 8, septiembre: 9, setiembre: 9, octubre: 10, noviembre: 11, diciembre: 12,
  },
  monthNames: ['', 'January', 'February', 'March', 'April', 'May', 'June',
               'July', 'August', 'September', 'October', 'November', 'December'],
  monthShortNames: ['', 'Jan.', 'Feb.', 'Mar.', 'Apr.', 'May.', 'Jun.',
                    'Jul.', 'Aug.', 'Sep.', 'Oct.', 'Nov.', 'Dec.'],
  sectionOrder: ['US', 'I8', 'I7'],
  historyMonths: 12,
});

/**
 * Field names mapping for flexible data extraction
 */
const FIELD_NAMES = Object.freeze({
  YEAR: ['Year'],
  MONTH: ['Month'],
  METRIC: ['Metric'],
  VALUE: ['Value'],
  REGION: ['Region'],
  PRODUCT: ['Product', 'Producto'],
  LEVEL: ['Level'],
  QUANTITY: ['Cantidad'],
  MOLECULE: ['Molecule'],
  LIFECYCLE: ['Lifecycle'],
  VARIATION: ['Variacion'],
  DELTA_GRAPI_K: ['Delta_GRAPI_K'],
  DRIVER: ['Driver'],
  MOLECULE_TYPE: ['Tipo_Molecula', 'Molecule Type'],
  REFERENCE_YEAR: ['Reference Year'],
  REFERENCE_MONTH: ['Reference Month'],
  BIAS: ['Bias'],
  SITE: ['Site'],
  LINE: ['Line'],
  PROCESS_TYPE: ['Process type'],
  USAGE_2026: ['Usage_2026'],
  USAGE_2027: ['Usage_2027'],
  MOM_VAR_2026: ['MoM_Var_2026'],
  MOM_VAR_2027: ['MoM_Var_2027'],
});

/**
 * Metric aliases for flexible metric detection
 */
const METRIC_ALIASES = Object.freeze({
  otif_global: { exact: ['OTIF Global', 'OTIF_Global'], tokens: ['global'] },
  stockouts: { exact: ['Stockouts', 'SO'], tokens: ['stockouts', 'so'] },
  backlogs: { exact: ['Backlogs', 'BL'], tokens: ['backlogs', 'backlog', 'bl'] },
  forecast_accuracy: { exact: ['MT FA', 'MT_FA', 'Forecast Accuracy'], tokens: ['fa', 'forecast'] },
  bias_mt: { exact: ['Bias MT', 'Bias_MT'], tokens: ['bias'] },
  ds: { tokens: ['ds'] },
  dp: { tokens: ['dp'] },
  fg: { tokens: ['fg'] },
});

/**
 * Process group patterns for normalization
 */
const PROCESS_PATTERNS = Object.freeze({
  DS: /ds/i,
  DP: /dp/i,
});

/**
 * Molecule type patterns for normalization
 */
const MOLECULE_PATTERNS = Object.freeze({
  'Non-Bio': /non[\s-]*biolog/i,
  'Bio': /biolog/i,
});

/**
 * Capacity level thresholds
 */
const CAPACITY_THRESHOLDS = Object.freeze({
  Risk: 0.95,
  Caution: 0.86,
  Acceptable: 0.65,
});

/**
 * Capacity level severity order (for merging)
 */
const CAPACITY_SEVERITY = Object.freeze({
  Risk: 4,
  Caution: 3,
  Acceptable: 2,
  OK: 1,
});

/**
 * UI ENTRY POINTS
 */

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  template.appTitle = PERFORMANCE_PACK_CONFIG.appTitle;
  template.initialMonthKey = e && e.parameter ? e.parameter.month || '' : '';

  return template
    .evaluate()
    .setTitle(PERFORMANCE_PACK_CONFIG.appTitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAppBootstrap(preferredMonthKey) {
  return PerformancePackService.getBootstrap(preferredMonthKey);
}

function testBootstrap() {
  return getAppBootstrap();
}

function setPerformancePackSpreadsheetId(spreadsheetId) {
  PropertiesService.getScriptProperties().setProperty(
    PERFORMANCE_PACK_CONFIG.spreadsheetIdProperty,
    spreadsheetId
  );
  return `Spreadsheet ID updated: ${spreadsheetId}`;
}

function getPerformancePackSpreadsheetId_() {
  return (
    PropertiesService.getScriptProperties().getProperty(
      PERFORMANCE_PACK_CONFIG.spreadsheetIdProperty
    ) || PERFORMANCE_PACK_CONFIG.defaultSpreadsheetId
  );
}

/**
 * MAIN SERVICE OBJECT
 */
const PerformancePackService = {
  /**
   * Main entry point: generates complete bootstrap data for the app
   * @param {string} preferredMonthKey - Preferred month in format YYYY-MM
   * @returns {Object} Bootstrap object with months, reports, and metadata
   */
  getBootstrap(preferredMonthKey) {
    const spreadsheet = SpreadsheetApp.openById(
      getPerformancePackSpreadsheetId_()
    );
    const datasets = this.loadDatasets_(spreadsheet);
    const monthKeys = this.collectMonthKeys_(datasets);
    const months = monthKeys.map((monthKey) => this.buildMonthMeta_(monthKey));
    const activeMonthKey =
      preferredMonthKey && monthKeys.indexOf(preferredMonthKey) !== -1
        ? preferredMonthKey
        : months.length
        ? months[0].key
        : '';

    const reportsByMonth = {};
    monthKeys.forEach((monthKey) => {
      reportsByMonth[monthKey] = this.buildReport_(datasets, monthKey, monthKeys);
    });

    return {
      appTitle: PERFORMANCE_PACK_CONFIG.appTitle,
      generatedAt: new Date().toISOString(),
      months,
      activeMonthKey,
      reportsByMonth,
    };
  },

  /**
   * Load all datasets from spreadsheet sheets
   * @param {Spreadsheet} spreadsheet - Google Sheets spreadsheet object
   * @returns {Object} Object containing all datasets keyed by dataset name
   */
  loadDatasets_(spreadsheet) {
    return {
      otif: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.otif),
      backlogsStockouts: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.backlogsStockouts),
      forecastAccuracyBias: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.forecastAccuracyBias),
      adherenceToPlan: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.adherenceToPlan),
      leadTime: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.leadTime),
      constraints: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.constraints),
      demandChanges: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.demandChanges),
      operationalBias: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.operationalBias),
      networkCapacity: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.networkCapacity),
    };
  },

  /**
   * Read a sheet and convert to array of objects
   * @param {Spreadsheet} spreadsheet - Google Sheets spreadsheet
   * @param {string|Array} sheetName - Sheet name or array of alternative names
   * @returns {Array} Array of row objects with headers as keys
   */
  readSheet_(spreadsheet, sheetName) {
    const candidateNames = Array.isArray(sheetName) ? sheetName : [sheetName];
    const sheet = candidateNames
      .map((name) => spreadsheet.getSheetByName(name))
      .find((candidate) => !!candidate);
    if (!sheet) {
      return [];
    }

    const values = sheet.getDataRange().getValues();
    if (!values.length) {
      return [];
    }

    const headers = values[0].map((header) => String(header || '').trim());
    return values
      .slice(1)
      .filter((row) => row.some((cell) => cell !== '' && cell !== null))
      .map((row) => {
        const record = {};
        headers.forEach((header, index) => {
          record[header] = row[index];
        });
        return record;
      });
  },

  /**
   * Collect all month keys from datasets and sort chronologically
   * @param {Object} datasets - Object containing all datasets
   * @returns {Array} Sorted array of month keys (YYYY-MM format)
   */
  collectMonthKeys_(datasets) {
    const keyMap = {};

    Object.keys(datasets).forEach((datasetName) => {
      datasets[datasetName].forEach((row) => {
        const monthKey = this.getMonthKeyFromRow_(row);
        if (monthKey) {
          keyMap[monthKey] = true;
        }
      });
    });

    return Object.keys(keyMap).sort((left, right) =>
      this.compareMonthKeys_(right, left)
    );
  },

  /**
   * Build month metadata object
   * @param {string} monthKey - Month key in format YYYY-MM
   * @returns {Object} Month metadata with display labels
   */
  buildMonthMeta_(monthKey) {
    const [year, month] = monthKey.split('-').map(Number);
    return {
      key: monthKey,
      year,
      monthNumber: month,
      label: `${PERFORMANCE_PACK_CONFIG.monthNames[month]} ${year}`,
      shortLabel: `${PERFORMANCE_PACK_CONFIG.monthShortNames[month]}${String(year).slice(-2)}`,
    };
  },

  /**
   * Build complete report for a specific month
   * @param {Object} datasets - All datasets
   * @param {string} monthKey - Target month key
   * @param {Array} monthKeys - All available month keys
   * @returns {Object} Report object with all sections
   */
  buildReport_(datasets, monthKey, monthKeys) {
    const serviceOverview = this.buildServiceOverview_(datasets, monthKey, monthKeys);
    const constraints = this.buildConstraints_(datasets.constraints, monthKey, monthKeys);
    const demand = this.buildDemand_(this.rowsForMonth_(datasets.demandChanges, monthKey));
    const operationalBias = this.buildOperationalBias_(this.rowsForMonth_(datasets.operationalBias, monthKey));
    const networkCapacity = this.buildNetworkCapacity_(this.rowsForMonth_(datasets.networkCapacity, monthKey));

    return {
      key: monthKey,
      label: this.buildMonthMeta_(monthKey).label,
      summaryCards: this.buildSummaryCards_(serviceOverview, constraints),
      serviceOverview,
      constraints,
      demand,
      operationalBias,
      networkCapacity,
    };
  },

  /**
   * Build service overview section with all KPIs and history
   * @param {Object} datasets - All datasets
   * @param {string} monthKey - Target month
   * @param {Array} monthKeys - All months for history
   * @returns {Object} Service overview data
   */
  buildServiceOverview_(datasets, monthKey, monthKeys) {
    const historyMonthKeys = this.getHistoryMonthKeys_(monthKeys, monthKey, PERFORMANCE_PACK_CONFIG.historyMonths);
    const otifRows = this.rowsForMonth_(datasets.otif, monthKey);
    const backlogRows = this.rowsForMonth_(datasets.backlogsStockouts, monthKey);
    const faBiasRows = this.rowsForMonth_(datasets.forecastAccuracyBias, monthKey);
    const atpRows = this.rowsForMonth_(datasets.adherenceToPlan, monthKey);
    const leadTimeRows = this.rowsForMonth_(datasets.leadTime, monthKey);

    // Helper to find metric values with fallback
    const findMetric = (rows, aliasKey) => {
      const alias = METRIC_ALIASES[aliasKey];
      return this.findMetricValueByExact_(rows, alias.exact) ?? 
             this.findMetricValueByToken_(rows, alias.tokens);
    };

    const otifGlobal = findMetric(otifRows, 'otif_global');
    const regionalOtif = PERFORMANCE_PACK_CONFIG.sectionOrder.map((region) => ({
      region,
      value: this.findRegionalOtifValue_(otifRows, region),
    }));

    const stockouts = findMetric(backlogRows, 'stockouts');
    const backlogs = findMetric(backlogRows, 'backlogs');
    const forecastAccuracy = findMetric(faBiasRows, 'forecast_accuracy');
    const biasMt = findMetric(faBiasRows, 'bias_mt');

    const atpCurrent = [
      { label: 'DS', value: this.findMetricValueByToken_(atpRows, METRIC_ALIASES.ds.tokens) },
      { label: 'DP', value: this.findMetricValueByToken_(atpRows, METRIC_ALIASES.dp.tokens) },
      { label: 'FG', value: this.findMetricValueByToken_(atpRows, METRIC_ALIASES.fg.tokens) },
    ];

    const leadTimeDs = this.findMetricValueByToken_(leadTimeRows, METRIC_ALIASES.ds.tokens);
    const leadTimeDp = this.findMetricValueByToken_(leadTimeRows, METRIC_ALIASES.dp.tokens);
    const leadTimeFg = this.findMetricValueByToken_(leadTimeRows, METRIC_ALIASES.fg.tokens);
    const leadTimeValues = [leadTimeDs, leadTimeDp, leadTimeFg].filter((value) => typeof value === 'number');
    const leadTimeTotal = leadTimeValues.length
      ? leadTimeValues.reduce((sum, value) => sum + value, 0)
      : null;

    return {
      otifGlobal,
      otifReferenceLabel: this.getPreviousMonthLabel_(monthKey),
      regionalOtif,
      otifHistory: this.buildOffsetHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) => findMetric(this.rowsForMonth_(datasets.otif, historyMonthKey), 'otif_global'),
        -1
      ),
      stockouts,
      backlogs,
      stockoutHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) => findMetric(this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey), 'stockouts')
      ),
      backlogHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) => findMetric(this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey), 'backlogs')
      ),
      forecastAccuracy,
      biasMt,
      faHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) => findMetric(this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey), 'forecast_accuracy')
      ),
      biasHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) => findMetric(this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey), 'bias_mt')
      ),
      atpCurrent,
      atpHistory: [
        { name: 'DS', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey), METRIC_ALIASES.ds.tokens)
          ),
        },
        { name: 'DP', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey), METRIC_ALIASES.dp.tokens)
          ),
        },
        { name: 'FG', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey), METRIC_ALIASES.fg.tokens)
          ),
        },
      ],
      leadTimeCurrent: [
        { label: 'DS', value: leadTimeDs },
        { label: 'DP', value: leadTimeDp },
        { label: 'FG', value: leadTimeFg },
      ],
      leadTimeTotal,
      leadTimeHistory: [
        { name: 'Total', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) => {
            const rows = this.rowsForMonth_(datasets.leadTime, historyMonthKey);
            const ds = this.findMetricValueByToken_(rows, METRIC_ALIASES.ds.tokens);
            const dp = this.findMetricValueByToken_(rows, METRIC_ALIASES.dp.tokens);
            const fg = this.findMetricValueByToken_(rows, METRIC_ALIASES.fg.tokens);
            const values = [ds, dp, fg].filter((value) => typeof value === 'number');
            return values.length ? values.reduce((sum, value) => sum + value, 0) : null;
          }),
        },
        { name: 'DS', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.leadTime, historyMonthKey), METRIC_ALIASES.ds.tokens)
          ),
        },
        { name: 'DP', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.leadTime, historyMonthKey), METRIC_ALIASES.dp.tokens)
          ),
        },
        { name: 'FG', points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(this.rowsForMonth_(datasets.leadTime, historyMonthKey), METRIC_ALIASES.fg.tokens)
          ),
        },
      ],
    };
  },

  /**
   * Build constraints section
   * @param {Array} rows - Constraint rows
   * @param {string} monthKey - Target month
   * @param {Array} monthKeys - All months
   * @returns {Object} Constraints data
   */
  buildConstraints_(rows, monthKey, monthKeys) {
    const currentRows = this.rowsForMonth_(rows, monthKey);
    const levels = { CL3: [], CL4: [] };

    currentRows.forEach((row) => {
      const level = String(this.getRowField_(row, FIELD_NAMES.LEVEL) || '').toUpperCase();
      const quantity = this.toNumber_(this.getRowField_(row, FIELD_NAMES.QUANTITY)) || 1;
      if (!levels[level]) {
        levels[level] = [];
      }
      levels[level].push({
        product: this.getRowField_(row, FIELD_NAMES.PRODUCT) || '',
        quantity,
      });
    });

    const cl3Count = levels.CL3.reduce((sum, item) => sum + item.quantity, 0);
    const cl4Count = levels.CL4.reduce((sum, item) => sum + item.quantity, 0);
    const historyMonthKeys = this.getHistoryMonthKeys_(monthKeys, monthKey, PERFORMANCE_PACK_CONFIG.historyMonths);

    return {
      total: cl3Count + cl4Count,
      cl3Count,
      cl4Count,
      levels: ['CL4', 'CL3'].map((level) => ({
        level,
        count: levels[level].reduce((sum, item) => sum + item.quantity, 0),
        products: levels[level],
      })),
      history: [
        {
          name: 'CL4',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.sumConstraintLevel_(rows, historyMonthKey, 'CL4')
          ),
        },
        {
          name: 'CL3',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.sumConstraintLevel_(rows, historyMonthKey, 'CL3')
          ),
        },
      ],
    };
  },

  /**
   * Build demand section
   * @param {Array} rows - Demand rows
   * @returns {Object} Demand data with top changes
   */
  buildDemand_(rows) {
    const items = rows.map((row) => ({
      product: this.getRowField_(row, FIELD_NAMES.PRODUCT) || '',
      molecule: this.getRowField_(row, FIELD_NAMES.MOLECULE) || '',
      moleculeGroup: this.normalizeMoleculeGroup_(this.getRowField_(row, FIELD_NAMES.MOLECULE)),
      lifecycle: this.getRowField_(row, FIELD_NAMES.LIFECYCLE) || '',
      variation: this.toNumber_(this.getRowField_(row, FIELD_NAMES.VARIATION)),
      deltaGrapiK: this.toNumber_(this.getRowField_(row, FIELD_NAMES.DELTA_GRAPI_K)),
      driver: this.getRowField_(row, FIELD_NAMES.DRIVER) || '',
    }));

    return {
      items,
      topPositive: items
        .filter((item) => item.variation > 0)
        .sort((left, right) => right.variation - left.variation)
        .slice(0, 5),
      topNegative: items
        .filter((item) => item.variation < 0)
        .sort((left, right) => left.variation - right.variation)
        .slice(0, 5),
      biggestAbsoluteMoves: items
        .slice()
        .sort((left, right) => Math.abs(right.deltaGrapiK) - Math.abs(left.deltaGrapiK))
        .slice(0, 5),
    };
  },

  /**
   * Build operational bias section
   * @param {Array} rows - Operational bias rows
   * @returns {Object} Bias data by product
   */
  buildOperationalBias_(rows) {
    const byProduct = {};

    rows.forEach((row) => {
      const product = this.getRowField_(row, FIELD_NAMES.PRODUCT) || 'Unnamed';
      if (!byProduct[product]) {
        byProduct[product] = {
          product,
          moleculeType: this.getRowField_(row, FIELD_NAMES.MOLECULE_TYPE) || '',
          driver: this.getRowField_(row, FIELD_NAMES.DRIVER) || '',
          series: [],
        };
      }

      byProduct[product].series.push({
        key: this.getMonthKeyFromParts_(
          this.getRowField_(row, FIELD_NAMES.REFERENCE_YEAR),
          this.getRowField_(row, FIELD_NAMES.REFERENCE_MONTH)
        ),
        label: `${this.getRowField_(row, FIELD_NAMES.REFERENCE_MONTH) || ''} ${
          this.getRowField_(row, FIELD_NAMES.REFERENCE_YEAR) || ''
        }`.trim(),
        bias: this.toNumber_(this.getRowField_(row, FIELD_NAMES.BIAS)),
      });
    });

    return {
      products: Object.keys(byProduct)
        .map((product) => {
          const item = byProduct[product];
          const sortedSeries = item.series
            .slice()
            .sort((left, right) => this.compareReferenceSeries_(left, right));
          const validSeries = sortedSeries.filter((point) => typeof point.bias === 'number');
          const averageBias = validSeries.length
            ? validSeries.reduce((sum, point) => sum + point.bias, 0) / validSeries.length
            : 0;
          const maxAbsBias = validSeries.reduce(
            (maxValue, point) => Math.max(maxValue, Math.abs(point.bias)),
            0
          );

          return {
            product: item.product,
            moleculeType: item.moleculeType,
            moleculeGroup: this.normalizeMoleculeGroup_(item.moleculeType),
            driver: item.driver,
            averageBias,
            maxAbsBias,
            series: sortedSeries,
          };
        })
        .sort((left, right) => right.maxAbsBias - left.maxAbsBias),
    };
  },

  /**
   * Build network capacity section
   * @param {Array} rows - Network capacity rows
   * @returns {Object} Capacity data with risk assessment
   */
  buildNetworkCapacity_(rows) {
    const items = rows
      .map((row) => {
        const usage2026 = this.toNumber_(this.getRowField_(row, FIELD_NAMES.USAGE_2026));
        const usage2027 = this.toNumber_(this.getRowField_(row, FIELD_NAMES.USAGE_2027));
        const peakUsage = Math.max(usage2026 || 0, usage2027 || 0);
        const usage2026Level = this.getCapacityLevel_(usage2026);
        const usage2027Level = this.getCapacityLevel_(usage2027);

        return {
          site: this.getRowField_(row, FIELD_NAMES.SITE) || '',
          line: this.getRowField_(row, FIELD_NAMES.LINE) || '',
          processType: this.getRowField_(row, FIELD_NAMES.PROCESS_TYPE) || '',
          processGroup: this.normalizeProcessGroup_(this.getRowField_(row, FIELD_NAMES.PROCESS_TYPE)),
          usage2026,
          usage2026Level,
          momVar2026: this.toNumber_(this.getRowField_(row, FIELD_NAMES.MOM_VAR_2026)),
          usage2027,
          usage2027Level,
          momVar2027: this.toNumber_(this.getRowField_(row, FIELD_NAMES.MOM_VAR_2027)),
          peakUsage,
          riskLabel: this.mergeCapacityLevels_(usage2026Level, usage2027Level),
        };
      })
      .sort((left, right) => right.peakUsage - left.peakUsage);

    const riskCounts = {
      Risk: items.filter((item) => item.riskLabel === 'Risk').length,
      Caution: items.filter((item) => item.riskLabel === 'Caution').length,
      Acceptable: items.filter((item) => item.riskLabel === 'Acceptable').length,
      OK: items.filter((item) => item.riskLabel === 'OK').length,
    };

    return { items, riskCounts };
  },

  /**
   * Build summary cards for quick KPI view
   * @param {Object} serviceOverview - Service overview data
   * @param {Object} constraints - Constraints data
   * @returns {Array} Array of summary card objects
   */
  buildSummaryCards_(serviceOverview, constraints) {
    return [
      { label: 'OTIF Global', value: serviceOverview.otifGlobal, format: 'percent1' },
      { label: 'Forecast Accuracy', value: serviceOverview.forecastAccuracy, format: 'percent' },
      { label: 'Bias MT', value: serviceOverview.biasMt, format: 'percentSigned' },
      { label: 'Stockouts', value: serviceOverview.stockouts, format: 'number' },
      { label: 'Backlogs', value: serviceOverview.backlogs, format: 'number' },
      { label: 'Constraint Products', value: constraints.total, format: 'number' },
    ];
  },

  /**
   * Build history points array from month keys
   * @param {Array} historyMonthKeys - Array of month keys
   * @param {Function} valueResolver - Function to get value for each month
   * @returns {Array} Array of history points
   */
  buildHistoryPoints_(historyMonthKeys, valueResolver) {
    return historyMonthKeys.map((historyMonthKey) => ({
      key: historyMonthKey,
      label: this.buildMonthMeta_(historyMonthKey).shortLabel,
      value: valueResolver(historyMonthKey),
    }));
  },

  /**
   * Build history points with month offset (for reference comparisons)
   * @param {Array} historyMonthKeys - Array of month keys
   * @param {Function} valueResolver - Function to get value
   * @param {number} offsetMonths - Number of months to shift labels
   * @returns {Array} Array of offset history points
   */
  buildOffsetHistoryPoints_(historyMonthKeys, valueResolver, offsetMonths) {
    return historyMonthKeys.map((historyMonthKey) => {
      const shiftedMonthKey = this.shiftMonthKey_(historyMonthKey, offsetMonths);
      return {
        key: shiftedMonthKey,
        label: this.buildMonthMeta_(shiftedMonthKey).shortLabel,
        value: valueResolver(historyMonthKey),
      };
    });
  },

  /**
   * Get history month keys within a limit
   * @param {Array} monthKeys - All available month keys
   * @param {string} monthKey - Reference month
   * @param {number} limit - Maximum months to include
   * @returns {Array} Subset of month keys for history
   */
  getHistoryMonthKeys_(monthKeys, monthKey, limit) {
    const ordered = monthKeys.slice().sort((left, right) => this.compareMonthKeys_(left, right));
    const index = ordered.indexOf(monthKey);
    if (index === -1) {
      return ordered.slice(Math.max(0, ordered.length - limit));
    }
    return ordered.slice(Math.max(0, index - limit + 1), index + 1);
  },

  /**
   * Sum constraints for a specific level and month
   * @param {Array} rows - Constraint rows
   * @param {string} monthKey - Target month
   * @param {string} level - Constraint level (CL3, CL4)
   * @returns {number} Total quantity for that level
   */
  sumConstraintLevel_(rows, monthKey, level) {
    return this.rowsForMonth_(rows, monthKey)
      .filter(
        (row) =>
          String(this.getRowField_(row, FIELD_NAMES.LEVEL) || '').toUpperCase() === level
      )
      .reduce(
        (sum, row) =>
          sum + (this.toNumber_(this.getRowField_(row, FIELD_NAMES.QUANTITY)) || 1),
        0
      );
  },

  /**
   * Filter rows for a specific month
   * @param {Array} rows - All rows
   * @param {string} monthKey - Target month key
   * @returns {Array} Filtered rows
   */
  rowsForMonth_(rows, monthKey) {
    return rows.filter((row) => this.getMonthKeyFromRow_(row) === monthKey);
  },

  /**
   * Extract month key from a row
   * @param {Object} row - Row object
   * @returns {string} Month key in format YYYY-MM or empty string
   */
  getMonthKeyFromRow_(row) {
    const year = Number(this.getRowField_(row, FIELD_NAMES.YEAR) || 0);
    const monthValue = String(this.getRowField_(row, FIELD_NAMES.MONTH) || '').trim();
    return this.getMonthKeyFromParts_(year, monthValue);
  },

  /**
   * Create month key from year and month values
   * @param {number|string} yearValue - Year value
   * @param {string} monthValue - Month name or number
   * @returns {string} Month key in format YYYY-MM or empty string
   */
  getMonthKeyFromParts_(yearValue, monthValue) {
    const year = Number(yearValue || 0);
    if (!year || !monthValue) {
      return '';
    }

    const monthNumber =
      PERFORMANCE_PACK_CONFIG.monthOrder[
        this.normalizeMonthToken_(String(monthValue).trim())
      ];
    if (!monthNumber) {
      return '';
    }

    return `${year}-${this.padMonth_(monthNumber)}`;
  },

  /**
   * Get label for previous month
   * @param {string} monthKey - Current month key
   * @returns {string} Label for previous month
   */
  getPreviousMonthLabel_(monthKey) {
    const [year, month] = monthKey.split('-').map(Number);
    const previousMonth = month === 1 ? 12 : month - 1;
    const previousYear = month === 1 ? year - 1 : year;
    return `${PERFORMANCE_PACK_CONFIG.monthNames[previousMonth]} ${previousYear}`;
  },

  /**
   * NORMALIZATION & VALIDATION HELPERS
   */

  /**
   * Normalize month token (remove accents, lowercase)
   * @param {string} value - Month name or abbreviation
   * @returns {string} Normalized token
   */
  normalizeMonthToken_(value) {
    return String(value || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
  },

  /**
   * Normalize comparable string (accents, spaces, underscores)
   * @param {string} value - String to normalize
   * @returns {string} Normalized string
   */
  normalizeComparable_(value) {
    return String(value || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[_-]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  },

  /**
   * Normalize process type to standard group
   * @param {string} value - Process type value
   * @returns {string} Normalized process group (DS, DP, Other)
   */
  normalizeProcessGroup_(value) {
    const normalized = this.normalizeComparable_(value);
    if (PROCESS_PATTERNS.DS.test(normalized)) return 'DS';
    if (PROCESS_PATTERNS.DP.test(normalized)) return 'DP';
    return 'Other';
  },

  /**
   * Normalize molecule type to standard group
   * @param {string} value - Molecule type value
   * @returns {string} Normalized molecule group (Bio, Non-Bio, Other)
   */
  normalizeMoleculeGroup_(value) {
    const normalized = this.normalizeComparable_(value);
    if (!normalized) return 'Other';
    
    for (const [group, pattern] of Object.entries(MOLECULE_PATTERNS)) {
      if (pattern.test(normalized)) return group;
    }
    return 'Other';
  },

  /**
   * Compare two month keys chronologically
   * @param {string} left - First month key
   * @param {string} right - Second month key
   * @returns {number} Comparison result
   */
  compareMonthKeys_(left, right) {
    const [leftYear, leftMonth] = left.split('-').map(Number);
    const [rightYear, rightMonth] = right.split('-').map(Number);
    if (leftYear !== rightYear) {
      return leftYear - rightYear;
    }
    return leftMonth - rightMonth;
  },

  /**
   * Compare reference series objects
   * @param {Object} left - Left series point
   * @param {Object} right - Right series point
   * @returns {number} Comparison result
   */
  compareReferenceSeries_(left, right) {
    if (left.key && right.key) {
      return this.compareMonthKeys_(left.key, right.key);
    }
    if (left.key) return -1;
    if (right.key) return 1;
    return String(left.label || '').localeCompare(String(right.label || ''));
  },

  /**
   * Shift a month key by offset months
   * @param {string} monthKey - Month key to shift
   * @param {number} offsetMonths - Number of months to shift
   * @returns {string} Shifted month key
   */
  shiftMonthKey_(monthKey, offsetMonths) {
    const [year, month] = monthKey.split('-').map(Number);
    if (!year || !month) {
      return monthKey;
    }
    const date = new Date(year, month - 1 + offsetMonths, 1);
    return `${date.getFullYear()}-${this.padMonth_(date.getMonth() + 1)}`;
  },

  /**
   * FIELD & METRIC EXTRACTION
   */

  /**
   * Get row field with fallback to alternative field names
   * @param {Object} row - Row object
   * @param {Array} keys - Array of possible field names
   * @returns {any} Field value or empty string
   */
  getRowField_(row, keys) {
    for (let i = 0; i < keys.length; i += 1) {
      const key = keys[i];
      if (this.isValidValue_(row[key])) {
        return row[key];
      }
    }
    return '';
  },

  /**
   * Find metric value by exact name match
   * @param {Array} rows - Rows to search
   * @param {Array} names - Exact metric names to match
   * @returns {number|null} Metric value or null
   */
  findMetricValueByExact_(rows, names) {
    const normalizedNames = names.map((name) => this.normalizeComparable_(name));
    const match = rows.find((row) => {
      const metric = this.normalizeComparable_(this.getMetricName_(row));
      return normalizedNames.indexOf(metric) !== -1;
    });
    return match ? this.getMetricValue_(match) : null;
  },

  /**
   * Find metric value by token matching
   * @param {Array} rows - Rows to search
   * @param {Array} tokens - Tokens to find in metric name
   * @returns {number|null} Metric value or null
   */
  findMetricValueByToken_(rows, tokens) {
    const normalizedTokens = tokens.map((token) => this.normalizeComparable_(token));
    const match = rows.find((row) => {
      const metricTokens = this.normalizeComparable_(this.getMetricName_(row))
        .split(' ')
        .filter(Boolean);
      return normalizedTokens.some((token) => metricTokens.indexOf(token) !== -1);
    });
    return match ? this.getMetricValue_(match) : null;
  },

  /**
   * Find regional OTIF value by region
   * @param {Array} rows - OTIF rows
   * @param {string} region - Region code (US, I8, I7)
   * @returns {number|null} Regional OTIF value or null
   */
  findRegionalOtifValue_(rows, region) {
    const aliasMap = {
      US: ['us'],
      I8: ['i8', '18'],
      I7: ['i7', '17'],
    };
    const aliases = aliasMap[region] || [this.normalizeComparable_(region)];
    const match = rows.find((row) => {
      const metricName = this.normalizeComparable_(this.getMetricName_(row));
      const regionName = this.normalizeComparable_(this.getRowField_(row, FIELD_NAMES.REGION));
      if (metricName.indexOf('global') !== -1) {
        return false;
      }
      return aliases.indexOf(regionName) !== -1;
    });
    return match ? this.getMetricValue_(match) : null;
  },

  /**
   * Extract metric name from row
   * @param {Object} row - Row object
   * @returns {string} Metric name
   */
  getMetricName_(row) {
    return String(this.getRowField_(row, FIELD_NAMES.METRIC) || '').trim();
  },

  /**
   * Extract metric value from row
   * @param {Object} row - Row object
   * @returns {number|null} Metric value
   */
  getMetricValue_(row) {
    return this.toNumber_(this.getRowField_(row, FIELD_NAMES.VALUE));
  },

  /**
   * CAPACITY & UTILITY METHODS
   */

  /**
   * Determine capacity level from usage percentage
   * @param {number} usageValue - Usage as percentage (0-1)
   * @returns {string} Capacity level (Risk, Caution, Acceptable, OK)
   */
  getCapacityLevel_(usageValue) {
    const usage = Number(usageValue || 0);
    if (usage >= CAPACITY_THRESHOLDS.Risk) return 'Risk';
    if (usage >= CAPACITY_THRESHOLDS.Caution) return 'Caution';
    if (usage >= CAPACITY_THRESHOLDS.Acceptable) return 'Acceptable';
    return 'OK';
  },

  /**
   * Merge two capacity levels, returning the more severe
   * @param {string} leftLevel - First capacity level
   * @param {string} rightLevel - Second capacity level
   * @returns {string} Most severe level
   */
  mergeCapacityLevels_(leftLevel, rightLevel) {
    return (CAPACITY_SEVERITY[leftLevel] || 0) >= (CAPACITY_SEVERITY[rightLevel] || 0)
      ? leftLevel
      : rightLevel;
  },

  /**
   * Pad month number to two digits
   * @param {number} monthNumber - Month number
   * @returns {string} Zero-padded month string
   */
  padMonth_(monthNumber) {
    return monthNumber < 10 ? `0${monthNumber}` : String(monthNumber);
  },

  /**
   * Check if a value is valid (not empty, null, or undefined)
   * @param {any} value - Value to check
   * @returns {boolean} True if value is valid
   */
  isValidValue_(value) {
    return value !== '' && value !== null && typeof value !== 'undefined';
  },

  /**
   * Convert value to number or return null
   * @param {any} value - Value to convert
   * @returns {number|null} Number or null
   */
  toNumber_(value) {
    if (!this.isValidValue_(value)) {
      return null;
    }
    const number = Number(value);
    return isNaN(number) ? null : number;
  },
};
