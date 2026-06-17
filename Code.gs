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
    january: 1,
    february: 2,
    march: 3,
    april: 4,
    may: 5,
    june: 6,
    july: 7,
    august: 8,
    september: 9,
    october: 10,
    november: 11,
    december: 12,
    enero: 1,
    febrero: 2,
    marzo: 3,
    abril: 4,
    mayo: 5,
    junio: 6,
    julio: 7,
    agosto: 8,
    septiembre: 9,
    setiembre: 9,
    octubre: 10,
    noviembre: 11,
    diciembre: 12,
  },
  monthNames: [
    '',
    'January',
    'February',
    'March',
    'April',
    'May',
    'June',
    'July',
    'August',
    'September',
    'October',
    'November',
    'December',
  ],
  monthShortNames: [
    '',
    'Jan.',
    'Feb.',
    'Mar.',
    'Apr.',
    'May.',
    'Jun.',
    'Jul.',
    'Aug.',
    'Sep.',
    'Oct.',
    'Nov.',
    'Dec.',
  ],
  sectionOrder: ['US', 'I8', 'I7'],
});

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

const PerformancePackService = {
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

  loadDatasets_(spreadsheet) {
    return {
      otif: this.readSheet_(spreadsheet, PERFORMANCE_PACK_CONFIG.sheets.otif),
      backlogsStockouts: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.backlogsStockouts
      ),
      forecastAccuracyBias: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.forecastAccuracyBias
      ),
      adherenceToPlan: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.adherenceToPlan
      ),
      leadTime: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.leadTime
      ),
      constraints: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.constraints
      ),
      demandChanges: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.demandChanges
      ),
      operationalBias: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.operationalBias
      ),
      networkCapacity: this.readSheet_(
        spreadsheet,
        PERFORMANCE_PACK_CONFIG.sheets.networkCapacity
      ),
    };
  },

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

  buildReport_(datasets, monthKey, monthKeys) {
    const serviceOverview = this.buildServiceOverview_(datasets, monthKey, monthKeys);
    const constraints = this.buildConstraints_(
      datasets.constraints,
      monthKey,
      monthKeys
    );
    const demand = this.buildDemand_(
      this.rowsForMonth_(datasets.demandChanges, monthKey)
    );
    const operationalBias = this.buildOperationalBias_(
      this.rowsForMonth_(datasets.operationalBias, monthKey)
    );
    const networkCapacity = this.buildNetworkCapacity_(
      this.rowsForMonth_(datasets.networkCapacity, monthKey)
    );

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

  buildServiceOverview_(datasets, monthKey, monthKeys) {
    const historyMonthKeys = this.getHistoryMonthKeys_(monthKeys, monthKey, 12);
    const otifRows = this.rowsForMonth_(datasets.otif, monthKey);
    const backlogRows = this.rowsForMonth_(datasets.backlogsStockouts, monthKey);
    const faBiasRows = this.rowsForMonth_(
      datasets.forecastAccuracyBias,
      monthKey
    );
    const atpRows = this.rowsForMonth_(datasets.adherenceToPlan, monthKey);
    const leadTimeRows = this.rowsForMonth_(datasets.leadTime, monthKey);

    const otifGlobal =
      this.findMetricValueByExact_(otifRows, ['OTIF Global', 'OTIF_Global']) ??
      this.findMetricValueByToken_(otifRows, ['global']);

    const regionalOtif = PERFORMANCE_PACK_CONFIG.sectionOrder.map((region) => ({
      region,
      value: this.findRegionalOtifValue_(otifRows, region),
    }));

    const stockouts =
      this.findMetricValueByExact_(backlogRows, ['Stockouts', 'SO']) ??
      this.findMetricValueByToken_(backlogRows, ['stockouts', 'so']);
    const backlogs =
      this.findMetricValueByExact_(backlogRows, ['Backlogs', 'BL']) ??
      this.findMetricValueByToken_(backlogRows, ['backlogs', 'backlog', 'bl']);
    const forecastAccuracy =
      this.findMetricValueByExact_(faBiasRows, [
        'MT FA',
        'MT_FA',
        'Forecast Accuracy',
      ]) ?? this.findMetricValueByToken_(faBiasRows, ['fa', 'forecast']);
    const biasMt =
      this.findMetricValueByExact_(faBiasRows, ['Bias MT', 'Bias_MT']) ??
      this.findMetricValueByToken_(faBiasRows, ['bias']);

    const atpCurrent = [
      { label: 'DS', value: this.findMetricValueByToken_(atpRows, ['ds']) },
      { label: 'DP', value: this.findMetricValueByToken_(atpRows, ['dp']) },
      { label: 'FG', value: this.findMetricValueByToken_(atpRows, ['fg']) },
    ];

    const leadTimeDs = this.findMetricValueByToken_(leadTimeRows, ['ds']);
    const leadTimeDp = this.findMetricValueByToken_(leadTimeRows, ['dp']);
    const leadTimeFg = this.findMetricValueByToken_(leadTimeRows, ['fg']);
    const leadTimeValues = [leadTimeDs, leadTimeDp, leadTimeFg].filter(
      (value) => typeof value === 'number'
    );
    const leadTimeTotal = leadTimeValues.length
      ? leadTimeValues.reduce((sum, value) => sum + value, 0)
      : null;

    return {
      otifGlobal,
      otifReferenceLabel: this.getPreviousMonthLabel_(monthKey),
      regionalOtif,
      otifHistory: this.buildOffsetHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) =>
          this.findMetricValueByExact_(
            this.rowsForMonth_(datasets.otif, historyMonthKey),
            ['OTIF Global', 'OTIF_Global']
          ) ??
          this.findMetricValueByToken_(
            this.rowsForMonth_(datasets.otif, historyMonthKey),
            ['global']
          ),
        -1
      ),
      stockouts,
      backlogs,
      stockoutHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) =>
          this.findMetricValueByExact_(
            this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey),
            ['Stockouts', 'SO']
          ) ??
          this.findMetricValueByToken_(
            this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey),
            ['stockouts', 'so']
          )
      ),
      backlogHistory: this.buildHistoryPoints_(
        historyMonthKeys,
        (historyMonthKey) =>
          this.findMetricValueByExact_(
            this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey),
            ['Backlogs', 'BL']
          ) ??
          this.findMetricValueByToken_(
            this.rowsForMonth_(datasets.backlogsStockouts, historyMonthKey),
            ['backlogs', 'backlog', 'bl']
          )
      ),
      forecastAccuracy,
      biasMt,
      faHistory: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
        this.findMetricValueByExact_(
          this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey),
          ['MT FA', 'MT_FA', 'Forecast Accuracy']
        ) ??
        this.findMetricValueByToken_(
          this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey),
          ['fa', 'forecast']
        )
      ),
      biasHistory: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
        this.findMetricValueByExact_(
          this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey),
          ['Bias MT', 'Bias_MT']
        ) ??
        this.findMetricValueByToken_(
          this.rowsForMonth_(datasets.forecastAccuracyBias, historyMonthKey),
          ['bias']
        )
      ),
      atpCurrent,
      atpHistory: [
        {
          name: 'DS',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey),
              ['ds']
            )
          ),
        },
        {
          name: 'DP',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey),
              ['dp']
            )
          ),
        },
        {
          name: 'FG',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.adherenceToPlan, historyMonthKey),
              ['fg']
            )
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
        {
          name: 'Total',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) => {
            const rows = this.rowsForMonth_(datasets.leadTime, historyMonthKey);
            const ds = this.findMetricValueByToken_(rows, ['ds']);
            const dp = this.findMetricValueByToken_(rows, ['dp']);
            const fg = this.findMetricValueByToken_(rows, ['fg']);
            const values = [ds, dp, fg].filter(
              (value) => typeof value === 'number'
            );
            return values.length
              ? values.reduce((sum, value) => sum + value, 0)
              : null;
          }),
        },
        {
          name: 'DS',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.leadTime, historyMonthKey),
              ['ds']
            )
          ),
        },
        {
          name: 'DP',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.leadTime, historyMonthKey),
              ['dp']
            )
          ),
        },
        {
          name: 'FG',
          points: this.buildHistoryPoints_(historyMonthKeys, (historyMonthKey) =>
            this.findMetricValueByToken_(
              this.rowsForMonth_(datasets.leadTime, historyMonthKey),
              ['fg']
            )
          ),
        },
      ],
    };
  },

  buildConstraints_(rows, monthKey, monthKeys) {
    const currentRows = this.rowsForMonth_(rows, monthKey);
    const levels = { CL3: [], CL4: [] };

    currentRows.forEach((row) => {
      const level = String(this.getRowField_(row, ['Level']) || '').toUpperCase();
      const quantity = this.toNumber_(this.getRowField_(row, ['Cantidad'])) || 1;
      if (!levels[level]) {
        levels[level] = [];
      }
      levels[level].push({
        product: this.getRowField_(row, ['Producto', 'Product']) || '',
        quantity,
      });
    });

    const cl3Count = levels.CL3.reduce((sum, item) => sum + item.quantity, 0);
    const cl4Count = levels.CL4.reduce((sum, item) => sum + item.quantity, 0);
    const historyMonthKeys = this.getHistoryMonthKeys_(monthKeys, monthKey, 12);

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

  buildDemand_(rows) {
    const items = rows.map((row) => ({
      product: this.getRowField_(row, ['Product']) || '',
      molecule: this.getRowField_(row, ['Molecule']) || '',
      moleculeGroup: this.normalizeMoleculeGroup_(
        this.getRowField_(row, ['Molecule'])
      ),
      lifecycle: this.getRowField_(row, ['Lifecycle']) || '',
      variation: this.toNumber_(this.getRowField_(row, ['Variacion'])),
      deltaGrapiK: this.toNumber_(this.getRowField_(row, ['Delta_GRAPI_K'])),
      driver: this.getRowField_(row, ['Driver']) || '',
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
        .sort(
          (left, right) =>
            Math.abs(right.deltaGrapiK) - Math.abs(left.deltaGrapiK)
        )
        .slice(0, 5),
    };
  },

  buildOperationalBias_(rows) {
    const byProduct = {};

    rows.forEach((row) => {
      const product = this.getRowField_(row, ['Product']) || 'Unnamed';
      if (!byProduct[product]) {
        byProduct[product] = {
          product,
          moleculeType: this.getRowField_(row, [
            'Tipo_Molecula',
            'Molecule Type',
          ]) || '',
          driver: this.getRowField_(row, ['Driver']) || '',
          series: [],
        };
      }

      byProduct[product].series.push({
        key: this.getMonthKeyFromParts_(
          this.getRowField_(row, ['Reference Year']),
          this.getRowField_(row, ['Reference Month'])
        ),
        label: `${this.getRowField_(row, ['Reference Month']) || ''} ${
          this.getRowField_(row, ['Reference Year']) || ''
        }`.trim(),
        bias: this.toNumber_(this.getRowField_(row, ['Bias'])),
      });
    });

    return {
      products: Object.keys(byProduct)
        .map((product) => {
          const item = byProduct[product];
          const sortedSeries = item.series
            .slice()
            .sort((left, right) => this.compareReferenceSeries_(left, right));
          const validSeries = sortedSeries.filter(
            (point) => typeof point.bias === 'number'
          );
          const averageBias = validSeries.length
            ? validSeries.reduce((sum, point) => sum + point.bias, 0) /
              validSeries.length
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

  buildNetworkCapacity_(rows) {
    const items = rows
      .map((row) => {
        const usage2026 = this.toNumber_(this.getRowField_(row, ['Usage_2026']));
        const usage2027 = this.toNumber_(this.getRowField_(row, ['Usage_2027']));
        const peakUsage = Math.max(usage2026 || 0, usage2027 || 0);
        const usage2026Level = this.getCapacityLevel_(usage2026);
        const usage2027Level = this.getCapacityLevel_(usage2027);
        const processType =
          this.getRowField_(row, ['Process type']) || '';

        return {
          site: this.getRowField_(row, ['Site']) || '',
          line: this.getRowField_(row, ['Line']) || '',
          processType,
          processGroup: this.normalizeProcessGroup_(processType),
          usage2026,
          usage2026Level,
          momVar2026: this.toNumber_(this.getRowField_(row, ['MoM_Var_2026'])),
          usage2027,
          usage2027Level,
          momVar2027: this.toNumber_(this.getRowField_(row, ['MoM_Var_2027'])),
          peakUsage,
          riskLabel: this.mergeCapacityLevels_(
            usage2026Level,
            usage2027Level
          ),
        };
      })
      .sort(
        (left, right) =>
          right.peakUsage - left.peakUsage
      );

    const riskCounts = {
      Risk: items.filter((item) => item.riskLabel === 'Risk').length,
      Caution: items.filter((item) => item.riskLabel === 'Caution').length,
      Acceptable: items.filter((item) => item.riskLabel === 'Acceptable').length,
      OK: items.filter((item) => item.riskLabel === 'OK').length,
    };

    return {
      items,
      riskCounts,
    };
  },

  buildSummaryCards_(serviceOverview, constraints) {
    return [
      {
        label: 'OTIF Global',
        value: serviceOverview.otifGlobal,
        format: 'percent1',
      },
      {
        label: 'Forecast Accuracy',
        value: serviceOverview.forecastAccuracy,
        format: 'percent',
      },
      {
        label: 'Bias MT',
        value: serviceOverview.biasMt,
        format: 'percentSigned',
      },
      {
        label: 'Stockouts',
        value: serviceOverview.stockouts,
        format: 'number',
      },
      {
        label: 'Backlogs',
        value: serviceOverview.backlogs,
        format: 'number',
      },
      {
        label: 'Constraint Products',
        value: constraints.total,
        format: 'number',
      },
    ];
  },

  buildHistoryPoints_(historyMonthKeys, valueResolver) {
    return historyMonthKeys.map((historyMonthKey) => ({
      key: historyMonthKey,
      label: this.buildMonthMeta_(historyMonthKey).shortLabel,
      value: valueResolver(historyMonthKey),
    }));
  },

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

  getHistoryMonthKeys_(monthKeys, monthKey, limit) {
    const ordered = monthKeys
      .slice()
      .sort((left, right) => this.compareMonthKeys_(left, right));
    const index = ordered.indexOf(monthKey);
    if (index === -1) {
      return ordered.slice(Math.max(0, ordered.length - limit));
    }
    return ordered.slice(Math.max(0, index - limit + 1), index + 1);
  },

  sumConstraintLevel_(rows, monthKey, level) {
    return this.rowsForMonth_(rows, monthKey)
      .filter(
        (row) =>
          String(this.getRowField_(row, ['Level']) || '').toUpperCase() === level
      )
      .reduce(
        (sum, row) =>
          sum + (this.toNumber_(this.getRowField_(row, ['Cantidad'])) || 1),
        0
      );
  },

  rowsForMonth_(rows, monthKey) {
    return rows.filter((row) => this.getMonthKeyFromRow_(row) === monthKey);
  },

  getMonthKeyFromRow_(row) {
    const year = Number(this.getRowField_(row, ['Year']) || 0);
    const monthValue = String(this.getRowField_(row, ['Month']) || '').trim();
    return this.getMonthKeyFromParts_(year, monthValue);
  },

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

  getPreviousMonthLabel_(monthKey) {
    const [year, month] = monthKey.split('-').map(Number);
    const previousMonth = month === 1 ? 12 : month - 1;
    const previousYear = month === 1 ? year - 1 : year;
    return `${PERFORMANCE_PACK_CONFIG.monthNames[previousMonth]} ${previousYear}`;
  },

  normalizeMonthToken_(value) {
    return String(value || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
  },

  normalizeComparable_(value) {
    return String(value || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[_-]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  },

  normalizeProcessGroup_(value) {
    const normalized = this.normalizeComparable_(value);
    if (normalized.indexOf('ds') !== -1) {
      return 'DS';
    }
    if (normalized.indexOf('dp') !== -1) {
      return 'DP';
    }
    return 'Other';
  },

  normalizeMoleculeGroup_(value) {
    const normalized = this.normalizeComparable_(value);
    if (!normalized) {
      return 'Other';
    }
    if (
      normalized.indexOf('non bio') !== -1 ||
      normalized.indexOf('non biologic') !== -1 ||
      normalized.indexOf('non biologics') !== -1 ||
      normalized.indexOf('non biolog') !== -1
    ) {
      return 'Non-Bio';
    }
    if (
      normalized.indexOf('bio') !== -1 ||
      normalized.indexOf('biologic') !== -1 ||
      normalized.indexOf('biologics') !== -1
    ) {
      return 'Bio';
    }
    return 'Other';
  },

  compareMonthKeys_(left, right) {
    const [leftYear, leftMonth] = left.split('-').map(Number);
    const [rightYear, rightMonth] = right.split('-').map(Number);
    if (leftYear !== rightYear) {
      return leftYear - rightYear;
    }
    return leftMonth - rightMonth;
  },

  compareReferenceSeries_(left, right) {
    if (left.key && right.key) {
      return this.compareMonthKeys_(left.key, right.key);
    }
    if (left.key) {
      return -1;
    }
    if (right.key) {
      return 1;
    }
    return String(left.label || '').localeCompare(String(right.label || ''));
  },

  shiftMonthKey_(monthKey, offsetMonths) {
    const [year, month] = monthKey.split('-').map(Number);
    if (!year || !month) {
      return monthKey;
    }
    const date = new Date(year, month - 1 + offsetMonths, 1);
    return `${date.getFullYear()}-${this.padMonth_(date.getMonth() + 1)}`;
  },

  getMetricName_(row) {
    return String(this.getRowField_(row, ['Metric']) || '').trim();
  },

  getMetricValue_(row) {
    return this.toNumber_(this.getRowField_(row, ['Value']));
  },

  getRowField_(row, keys) {
    for (let i = 0; i < keys.length; i += 1) {
      const key = keys[i];
      if (
        Object.prototype.hasOwnProperty.call(row, key) &&
        row[key] !== '' &&
        row[key] !== null &&
        typeof row[key] !== 'undefined'
      ) {
        return row[key];
      }
    }
    return '';
  },

  findMetricValueByExact_(rows, names) {
    const normalizedNames = names.map((name) => this.normalizeComparable_(name));
    const match = rows.find((row) => {
      const metric = this.normalizeComparable_(this.getMetricName_(row));
      return normalizedNames.indexOf(metric) !== -1;
    });
    return match ? this.getMetricValue_(match) : null;
  },

  findMetricValueByToken_(rows, tokens) {
    const normalizedTokens = tokens.map((token) => this.normalizeComparable_(token));
    const match = rows.find((row) => {
      const metricTokens = this.normalizeComparable_(this.getMetricName_(row))
        .split(' ')
        .filter(Boolean);
      return normalizedTokens.some(
        (token) => metricTokens.indexOf(token) !== -1
      );
    });
    return match ? this.getMetricValue_(match) : null;
  },

  findRegionalOtifValue_(rows, region) {
    const aliasMap = {
      US: ['us'],
      I8: ['i8', '18'],
      I7: ['i7', '17'],
    };
    const aliases = aliasMap[region] || [this.normalizeComparable_(region)];
    const match = rows.find((row) => {
      const metricName = this.normalizeComparable_(this.getMetricName_(row));
      const regionName = this.normalizeComparable_(this.getRowField_(row, ['Region']));
      if (metricName.indexOf('global') !== -1) {
        return false;
      }
      return aliases.indexOf(regionName) !== -1;
    });
    return match ? this.getMetricValue_(match) : null;
  },

  getCapacityLevel_(usageValue) {
    const usage = Number(usageValue || 0);
    if (usage >= 0.95) {
      return 'Risk';
    }
    if (usage >= 0.86) {
      return 'Caution';
    }
    if (usage >= 0.65) {
      return 'Acceptable';
    }
    return 'OK';
  },

  mergeCapacityLevels_(leftLevel, rightLevel) {
    const severityOrder = {
      Risk: 4,
      Caution: 3,
      Acceptable: 2,
      OK: 1,
    };

    return (severityOrder[leftLevel] || 0) >= (severityOrder[rightLevel] || 0)
      ? leftLevel
      : rightLevel;
  },

  padMonth_(monthNumber) {
    return monthNumber < 10 ? `0${monthNumber}` : String(monthNumber);
  },

  toNumber_(value) {
    if (value === '' || value === null || typeof value === 'undefined') {
      return null;
    }
    const number = Number(value);
    return isNaN(number) ? null : number;
  },
};
