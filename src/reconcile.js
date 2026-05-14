const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const defaultRules = require('./defaultRules');

const OUTPUT_HEADERS = [
  '运单号', '包号', '账单日期', '客户名称', '主店铺', '目的地省', '目的地市',
  '结算重量', '客户运费', '加收', '总计',
  '地区加收分摊', '面单费', '分摊后合计',
  '我方核对', '地区加收', '合计',
  '店铺', '长', '宽', '高', '体积重', '重量', '计算重量',
  '重量偏差', '差额', '备注'
];

const BILLING_HEADERS = [
  '运单号', '物流单号', '包号', '账单日期', '日期', '客户名称', '主店铺',
  '目的地省', '目的地市', '省份', '城市', '结算重量', '客户运费', '加收', '总计', '合计'
];

const PRICE_HEADERS = [
  '网点', '地区', '省份', '续重', '续重（向下取整）', '续重价', '地区续重价'
];

const OWN_HEADERS = [
  '物流公司', '快递公司', '物流单号', '运单号', '店铺', '省份', '城市',
  '称重结果', '重量', '发货时间', '长', '宽', '高'
];

const UNMATCHED_OWN_HEADERS = ['物流单号', '物流公司', '店铺', '省份', '城市', '称重结果', '发货时间', '来源文件'];

let ACTIVE_LOG_FILE = '';

function getLogFilePath(outputFile) {
  if (!outputFile) return '';
  const ext = path.extname(outputFile);
  return ext ? outputFile.slice(0, -ext.length) + '_process_log.txt' : outputFile + '_process_log.txt';
}

function writeLog(message) {
  if (!ACTIVE_LOG_FILE) return;
  try {
    const line = `[${new Date().toLocaleString()}] ${message}\n`;
    fs.appendFileSync(ACTIVE_LOG_FILE, line, 'utf8');
  } catch (_error) {
    // Never let logging stop reconciliation.
  }
}

function forceGarbageCollection() {
  if (typeof global.gc === 'function') {
    try {
      global.gc();
    } catch (_error) {}
  }
}

async function releaseLargeWorkbookMemory(label = '') {
  await new Promise((resolve) => setImmediate(resolve));
  forceGarbageCollection();
  if (label) {
    writeLog(`Requested GC after ${label}`);
  }
}

function normalizeText(value) {
  return String(value ?? '').replace(/\u00a0/g, ' ').trim();
}

function normalizeHeader(value) {
  return normalizeText(value).replace(/\s+/g, '');
}


function normalizeCalculationMode(value, fallback = 'floorStep') {
  const text = normalizeText(value);
  const compact = text.replace(/\s+/g, '').toLowerCase();

  if (!compact) return fallback;

  if ([
    '实际重量',
    '实际重量计费',
    '按实际重量',
    '重量×单价',
    '重量x单价',
    'actualweight',
    'actualweighttimesrate',
    'actual_weight_times_rate'
  ].includes(compact)) {
    return 'actualWeightTimesRate';
  }

  if ([
    '向下取整',
    '向下取整计费',
    'floorstep',
    'floor_weight_minus_0_01',
    'floor'
  ].includes(compact)) {
    return 'floorStep';
  }

  if ([
    '超首重进位',
    '进位',
    '向上取整',
    'ceilextra',
    'ceil_extra'
  ].includes(compact)) {
    return 'ceilExtra';
  }

  return text;
}

function normalizeTracking(value) {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'number') return String(Math.trunc(value));
  return String(value).replace(/\.0$/, '').trim();
}

function toNumber(value, fallback = 0) {
  if (value === null || value === undefined || value === '') return fallback;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (value instanceof Date && !Number.isNaN(value.getTime())) return fallback;
  const cleaned = String(value).replace(/,/g, '').replace(/￥/g, '').trim();
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : fallback;
}

function round2(value) {
  return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
}

function round4(value) {
  return Math.round((Number(value) + Number.EPSILON) * 10000) / 10000;
}

function pad2(value) {
  return String(value).padStart(2, '0');
}

function excelDateSerial(value, fallback = NaN) {
  if (value === null || value === undefined || value === '') return fallback;

  if (typeof value === 'number' && Number.isFinite(value)) return value;

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.getTime() / (86400 * 1000) + 25569;
  }

  if (typeof value === 'object') {
    if (value.text) return excelDateSerial(value.text, fallback);
    if (value.result !== undefined) return excelDateSerial(value.result, fallback);
  }

  const text = String(value).trim();
  if (!text) return fallback;

  const numeric = Number(text);
  if (Number.isFinite(numeric)) return numeric;

  const parsed = new Date(text.replace(/\./g, '-').replace(/\//g, '-'));
  if (!Number.isNaN(parsed.getTime())) {
    return parsed.getTime() / (86400 * 1000) + 25569;
  }

  return fallback;
}


function excelDateToString(value) {
  if (value === null || value === undefined || value === '') return '';

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getFullYear()}-${pad2(value.getMonth() + 1)}-${pad2(value.getDate())}`;
  }

  if (typeof value === 'object') {
    if (value.text) return excelDateToString(value.text);
    if (value.result !== undefined) return excelDateToString(value.result);
    if (value.richText) return value.richText.map((part) => part.text || '').join('');
    if (value.hyperlink && value.text) return String(value.text);
    return String(value);
  }

  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (!trimmed) return '';

    if (/\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(trimmed)) {
      return trimmed.replace(/\//g, '-');
    }

    const maybeNumber = Number(trimmed);
    if (!Number.isFinite(maybeNumber)) return trimmed;
    value = maybeNumber;
  }

  const serial = Number(value);
  if (!Number.isFinite(serial)) return String(value);

  const utcMilliseconds = Math.round((serial - 25569) * 86400 * 1000);
  const date = new Date(utcMilliseconds);

  const yyyy = date.getUTCFullYear();
  const mm = pad2(date.getUTCMonth() + 1);
  const dd = pad2(date.getUTCDate());

  const hours = date.getUTCHours();
  const minutes = date.getUTCMinutes();
  const seconds = date.getUTCSeconds();

  const hasTime = Math.abs(serial - Math.floor(serial)) > 0.000001;

  if (hasTime) {
    return `${yyyy}-${mm}-${dd} ${pad2(hours)}:${pad2(minutes)}:${pad2(seconds)}`;
  }

  return `${yyyy}-${mm}-${dd}`;
}

function getAny(row, names, fallback = '') {
  for (const name of names) {
    if (Object.prototype.hasOwnProperty.call(row, name)) return row[name];
  }
  return fallback;
}

function emit(onProgress, percent, message, extra = {}) {
  writeLog(`${percent}% - ${message}`);
  if (typeof onProgress === 'function') {
    onProgress({ percent, message, ...extra });
  }
}

function normalizeCellValue(value) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value;
  if (typeof value !== 'object') return value;

  if (value.result !== undefined) return normalizeCellValue(value.result);
  if (value.text !== undefined) return value.text;
  if (value.richText) return value.richText.map((part) => part.text || '').join('');
  if (value.hyperlink && value.text) return value.text;

  return String(value);
}

function rowToValues(row) {
  const values = [];
  row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    values[colNumber - 1] = normalizeCellValue(cell.value);
  });
  return values;
}

function detectColumnsFromValues(values, wantedHeaders) {
  const wantedByNormalized = new Map(
    wantedHeaders.map((name) => [normalizeHeader(name), name])
  );

  const columns = [];
  const seen = new Set();

  for (let colIndex = 0; colIndex < values.length; colIndex += 1) {
    const headerText = normalizeHeader(values[colIndex]);
    const canonicalHeader = wantedByNormalized.get(headerText);

    if (canonicalHeader && !seen.has(canonicalHeader)) {
      columns.push({ colIndex, header: canonicalHeader });
      seen.add(canonicalHeader);
    }
  }

  return columns;
}

function valuesToObject(values, columns) {
  const row = {};
  let hasValue = false;

  for (const { colIndex, header } of columns) {
    const value = values[colIndex] === undefined ? '' : values[colIndex];

    if (value !== '' && value !== null && value !== undefined) {
      hasValue = true;
    }

    row[header] = value;
  }

  return hasValue ? row : null;
}

async function readStreamingSheetRows(filePath, sheetIndex, wantedHeaders, handlers = {}) {
  const {
    label = path.basename(filePath),
    onProgress = null,
    progressPercent = 0,
    progressEvery = 50000,
    onRow = null,
    shouldStop = null
  } = handlers;

  if (!filePath || !fs.existsSync(filePath)) {
    throw new Error(`File not found: ${filePath}`);
  }

  const workbookReader = new ExcelJS.stream.xlsx.WorkbookReader(filePath, {
    entries: 'emit',
    worksheets: 'emit',
    sharedStrings: 'cache',
    hyperlinks: 'ignore',
    styles: 'ignore'
  });

  let currentSheetIndex = -1;
  const resultRows = [];
  let matchedSheet = false;

  let scannedRows = [];
  let columns = null;
  let detectedHeaderRowNumber = null;
  let dataRows = 0;

  for await (const worksheetReader of workbookReader) {
    currentSheetIndex += 1;

    if (currentSheetIndex !== sheetIndex) {
      continue;
    }

    matchedSheet = true;

    for await (const row of worksheetReader) {
      const values = rowToValues(row);

      if (!columns) {
        scannedRows.push({ rowNumber: row.number, values });

        const detected = detectColumnsFromValues(values, wantedHeaders);

        if (detected.length > 0) {
          columns = detected;
          detectedHeaderRowNumber = row.number;
          writeLog(`Detected header row ${detectedHeaderRowNumber}; matched columns: ${columns.map((c) => c.header).join(', ')}`);
        }

        if (!columns && scannedRows.length >= 15) {
          let best = {
            rowNumber: scannedRows[0].rowNumber,
            columns: [],
            values: []
          };

          for (const candidate of scannedRows) {
            const candidateColumns = detectColumnsFromValues(candidate.values, wantedHeaders);

            if (candidateColumns.length > best.columns.length) {
              best = {
                rowNumber: candidate.rowNumber,
                columns: candidateColumns,
                values: candidate.values
              };
            }
          }

          columns = best.columns;
          detectedHeaderRowNumber = best.rowNumber;
          writeLog(`Detected header row ${detectedHeaderRowNumber}; matched columns: ${columns.map((c) => c.header).join(', ')}`);
        }

        if (columns) {
          for (const pending of scannedRows) {
            if (pending.rowNumber <= detectedHeaderRowNumber) continue;

            const obj = valuesToObject(pending.values, columns);
            if (!obj) continue;

            dataRows += 1;

            if (onRow) {
              await onRow(obj, dataRows);
            } else {
              resultRows.push(obj);
            }
          }

          scannedRows = [];
        }

        continue;
      }

      const obj = valuesToObject(values, columns);
      if (!obj) continue;

      dataRows += 1;

      if (onRow) {
        await onRow(obj, dataRows);
      } else {
        resultRows.push(obj);
      }

      if (onProgress && dataRows % progressEvery === 0) {
        emit(onProgress, progressPercent, `${label}：已读取 ${dataRows.toLocaleString()} 行`);
      }

      if (shouldStop && shouldStop(dataRows)) {
        break;
      }
    }
  }

  if (!matchedSheet) {
    return resultRows;
  }

  if (!columns || columns.length === 0) {
    writeLog(`WARNING: no matching headers found for ${label}`);
    return resultRows;
  }

  try {
    // ExcelJS caches sharedStrings when reading xlsx files. Large WDT files can
    // have 2M+ unique shared strings, so release references as soon as this
    // sheet finishes. The worker is launched with --expose-gc when available.
    workbookReader.sharedStrings = null;
    workbookReader._sharedStrings = null;
  } catch (_error) {}

  scannedRows = [];
  columns = null;

  if (onProgress) {
    emit(onProgress, progressPercent, `${label}：读取完成 ${dataRows.toLocaleString()} 行`);
  }

  return resultRows;
}

async function loadBillingAndPriceRules(billingFile, onProgress, sampleLimit = 0) {
  const sizeMB = Math.round((fs.statSync(billingFile).size / 1024 / 1024) * 10) / 10;

  emit(onProgress, 3, `正在读取 快递公司账单：${path.basename(billingFile)}（${sizeMB} MB）`);

  emit(onProgress, 8, '正在解析快递公司账单 Sheet1...');

  const billingRows = [];

  await readStreamingSheetRows(billingFile, 0, BILLING_HEADERS, {
    label: '快递公司账单',
    onProgress,
    progressPercent: 10,
    onRow: async (row, rowCount) => {
      if (!sampleLimit || billingRows.length < sampleLimit) {
        billingRows.push(row);
      }

      if (rowCount % 50000 === 0) {
        const percent = 8 + Math.min(10, Math.round(rowCount / 30000));
        emit(onProgress, percent, `正在解析快递公司账单：${rowCount.toLocaleString()} 行`);
        await new Promise((resolve) => setImmediate(resolve));
      }
    }
  });

  emit(onProgress, 19, '正在读取快递公司续重价格规则 Sheet2...');

  const priceRows = await readStreamingSheetRows(billingFile, 1, PRICE_HEADERS, {
    label: '快递公司续重价格规则',
    onProgress,
    progressPercent: 19
  });

  const regionRenewPrice = new Map();

  for (const row of priceRows) {
    const province = normalizeText(getAny(row, ['网点', '地区', '省份']));
    if (!province) continue;

    const renew = toNumber(getAny(row, ['续重', '续重（向下取整）', '续重价', '地区续重价'], ''));

    if (renew || renew === 0) {
      regionRenewPrice.set(province, renew);
    }
  }

  writeLog(`Loaded billing rows=${billingRows.length}${sampleLimit ? ' sample-limited' : ''}, renew price rows=${priceRows.length}`);

  return { billingRows, regionRenewPrice };
}

async function loadRegionRenewPriceOnly(billingFile, onProgress) {
  const sizeMB = Math.round((fs.statSync(billingFile).size / 1024 / 1024) * 10) / 10;

  emit(onProgress, 3, `正在读取 快递公司账单：${path.basename(billingFile)}（${sizeMB} MB）`);
  emit(onProgress, 19, '正在读取快递公司续重价格规则 Sheet2...');

  const priceRows = await readStreamingSheetRows(billingFile, 1, PRICE_HEADERS, {
    label: '快递公司续重价格规则',
    onProgress,
    progressPercent: 19
  });

  const regionRenewPrice = new Map();

  for (const row of priceRows) {
    const province = normalizeText(getAny(row, ['网点', '地区', '省份']));
    if (!province) continue;

    const renew = toNumber(getAny(row, ['续重', '续重（向下取整）', '续重价', '地区续重价'], ''));

    if (renew || renew === 0) {
      regionRenewPrice.set(province, renew);
    }
  }

  writeLog(`Loaded renew price rows=${priceRows.length}`);
  await releaseLargeWorkbookMemory('快递公司续重价格规则');

  return regionRenewPrice;
}

function getOwnCompactField(own, fieldName) {
  if (!own) return '';

  if (Array.isArray(own)) {
    const indexByField = {
      '店铺': 0,
      '省份': 1,
      '城市': 2,
      '称重结果': 3,
      '重量': 3,
      '长': 4,
      '宽': 5,
      '高': 6
    };

    const index = indexByField[fieldName];
    return index === undefined ? '' : own[index];
  }

  return getAny(own, [fieldName]);
}

async function buildOwnRecordMap(ownFiles, onProgress) {
  const map = new Map();
  let ztoRowCount = 0;

  let totalRows = 0;
  let duplicateTrackingCount = 0;

  const safeFiles = Array.isArray(ownFiles) ? ownFiles.filter(Boolean) : [];
  const ownStartPercent = 22;
  const ownEndPercent = 65;
  const percentStep = safeFiles.length > 0 ? (ownEndPercent - ownStartPercent) / safeFiles.length : 0;

  for (let fileIndex = 0; fileIndex < safeFiles.length; fileIndex += 1) {
    const file = safeFiles[fileIndex];
    const startPercent = Math.round(ownStartPercent + fileIndex * percentStep);
    const endPercent = Math.round(ownStartPercent + (fileIndex + 1) * percentStep);
    const sizeMB = Math.round((fs.statSync(file).size / 1024 / 1024) * 10) / 10;

    emit(onProgress, startPercent, `正在读取 旺店通物流单 ${fileIndex + 1}/${safeFiles.length}：${path.basename(file)}（${sizeMB} MB）`);
    emit(onProgress, startPercent + 1, `正在解析旺店通物流单 ${fileIndex + 1}/${safeFiles.length}...`);

    let rowCount = 0;

    await readStreamingSheetRows(file, 0, OWN_HEADERS, {
      label: `旺店通物流单 ${fileIndex + 1}`,
      onProgress,
      progressPercent: startPercent + 1,
      onRow: async (row) => {
        rowCount += 1;
        totalRows += 1;

        const company = normalizeText(getAny(row, ['物流公司', '快递公司']));

        if (company && !company.includes('中通')) {
          return;
        }

        const tracking = normalizeTracking(getAny(row, ['物流单号', '运单号']));

        if (!tracking) {
          return;
        }

        // Store each WDT row as a compact array instead of a large object with
        // repeated Chinese property names. On large months this saves hundreds
        // of MB because the lookup map may contain hundreds of thousands of
        // tracking numbers.
        const normalizedRow = [
          getAny(row, ['店铺']),
          getAny(row, ['省份']),
          getAny(row, ['城市']),
          getAny(row, ['称重结果', '重量']),
          getAny(row, ['长']),
          getAny(row, ['宽']),
          getAny(row, ['高'])
        ];

        ztoRowCount += 1;

        if (map.has(tracking)) {
          duplicateTrackingCount += 1;
          return;
        }

        map.set(tracking, normalizedRow);

        if (rowCount % 50000 === 0) {
          const innerPercent = startPercent + Math.round((rowCount / 450000) * Math.max(1, endPercent - startPercent));

          emit(
            onProgress,
            Math.min(endPercent, innerPercent),
            `正在解析旺店通物流单 ${fileIndex + 1}/${safeFiles.length}：已读取 ${rowCount.toLocaleString()} 行`
          );

          await new Promise((resolve) => setImmediate(resolve));
        }
      }
    });

    await releaseLargeWorkbookMemory(`旺店通物流单 ${fileIndex + 1}`);

    emit(
      onProgress,
      endPercent,
      `旺店通物流单 ${fileIndex + 1}/${safeFiles.length} 解析完成，累计筛选中通记录 ${ztoRowCount.toLocaleString()} 行`
    );
  }

  writeLog(`Loaded own rows=${totalRows}, zto rows=${ztoRowCount}, duplicates=${duplicateTrackingCount}`);

  return {
    map,
    ztoRowCount,
    totalRows,
    duplicateTrackingCount
  };
}
function listMatches(list, value) {
  const normalizedValue = normalizeText(value);

  if (!list || list.length === 0) {
    return true;
  }

  return list.some((item) => {
    const normalizedItem = normalizeText(item);
    return normalizedItem === '*' || normalizedItem === normalizedValue;
  });
}

function serialToCalendarDay(serial) {
  if (!Number.isFinite(Number(serial))) return NaN;
  return Math.floor(Number(serial));
}

function dateMatches(rule, serial) {
  if (!Number.isFinite(serial)) return true;

  // Billing dates often include hours/minutes/seconds. Treat rule start/end dates
  // as whole calendar days, otherwise an end date like 2026-03-12 would only
  // include exactly midnight and accidentally exclude the rest of 3/12.
  const day = serialToCalendarDay(serial);
  const start = toNumber(rule.startSerial, 0);
  const end = toNumber(rule.endSerial, 999999);
  const startDay = start > 0 ? serialToCalendarDay(start) : 0;
  const endDay = end < 999999 ? serialToCalendarDay(end) : 999999;

  return day >= startDay && day <= endDay;
}

function ruleMatches(rule, province, city, serial = NaN) {
  return listMatches(rule.provinceAnyOf, province) &&
    listMatches(rule.cityAnyOf, city) &&
    dateMatches(rule, serial);
}

function getDistrictShareRuntimeKey(rule, index = 0) {
  const key = normalizeText(rule.key) || `地区加收分摊_${index + 1}`;
  const province = (rule.provinceAnyOf || []).map(normalizeText).join('|');
  const city = (rule.cityAnyOf || []).map(normalizeText).join('|');
  const start = toNumber(rule.startSerial, 0);
  const end = toNumber(rule.endSerial, 999999);

  // Include location/date/index so two rules with the same visible name but different periods
  // do not overwrite each other in the share map.
  return `${key}__${province}__${city}__${start}__${end}__${index}`;
}

function findGroupKey(row, rules, provinceField = '目的地省', cityField = '目的地市') {
  const province = normalizeText(getAny(row, [provinceField, '省份']));
  const city = normalizeText(getAny(row, [cityField, '城市']));
  const serial = excelDateSerial(getAny(row, ['账单日期', '日期']), NaN);

  for (let index = 0; index < (rules || []).length; index += 1) {
    const rule = rules[index];

    if (ruleMatches(rule, province, city, serial)) {
      return getDistrictShareRuntimeKey(rule, index);
    }
  }

  return '';
}


function dateKeyMatchesRule(rule, serialKey) {
  if (serialKey === '__NO_DATE__') return true;
  return dateMatches(rule, Number(serialKey));
}

function makeLocationDateKey(location, serialKey) {
  return `${normalizeText(location)}\u001f${serialKey}`;
}

function incrementCount(map, key) {
  map.set(key, (map.get(key) || 0) + 1);
}

function getMeaningfulRuleValues(list) {
  return (list || [])
    .map(normalizeText)
    .filter((item) => item && item !== '*');
}

function sumDateRangeCounts(dateCounts, rule) {
  let total = 0;

  for (const [serialKey, count] of dateCounts) {
    if (dateKeyMatchesRule(rule, serialKey)) {
      total += count;
    }
  }

  return total;
}

function sumLocationDateRangeCounts(locationDateCounts, locations, rule) {
  let total = 0;

  for (const location of locations) {
    const normalizedLocation = normalizeText(location);
    if (!normalizedLocation) continue;

    for (const [serialKey, count] of locationDateCounts) {
      const prefix = `${normalizedLocation}\u001f`;

      if (String(serialKey).startsWith(prefix)) {
        const datePart = String(serialKey).slice(prefix.length);
        if (dateKeyMatchesRule(rule, datePart)) {
          total += count;
        }
      }
    }
  }

  return total;
}

function calculateLocalCountForShareRule(rule, indexes) {
  const provinceList = getMeaningfulRuleValues(rule.provinceAnyOf);
  const cityList = getMeaningfulRuleValues(rule.cityAnyOf);

  const provinceIsAny = provinceList.length === 0;
  const cityIsAny = cityList.length === 0;

  if (provinceIsAny && cityIsAny) {
    return sumDateRangeCounts(indexes.totalByDate, rule);
  }

  if (!provinceIsAny && cityIsAny) {
    return sumLocationDateRangeCounts(indexes.provinceByDate, provinceList, rule);
  }

  if (provinceIsAny && !cityIsAny) {
    return sumLocationDateRangeCounts(indexes.cityByDate, cityList, rule);
  }

  const provinceCityLocations = [];
  for (const province of provinceList) {
    for (const city of cityList) {
      provinceCityLocations.push(`${province}\u001e${city}`);
    }
  }

  return sumLocationDateRangeCounts(indexes.provinceCityByDate, provinceCityLocations, rule);
}

function createDistrictShareIndexes() {
  return {
    totalByDate: new Map(),
    provinceByDate: new Map(),
    cityByDate: new Map(),
    provinceCityByDate: new Map()
  };
}

function addBillingRowToDistrictShareIndexes(indexes, row) {
  const province = normalizeText(getAny(row, ['目的地省', '省份']));
  const city = normalizeText(getAny(row, ['目的地市', '城市']));
  const serial = excelDateSerial(getAny(row, ['账单日期', '日期']), NaN);
  const serialKey = Number.isFinite(serial) ? String(serialToCalendarDay(serial)) : '__NO_DATE__';

  incrementCount(indexes.totalByDate, serialKey);

  if (province) {
    incrementCount(indexes.provinceByDate, makeLocationDateKey(province, serialKey));
  }

  if (city) {
    incrementCount(indexes.cityByDate, makeLocationDateKey(city, serialKey));
  }

  if (province && city) {
    incrementCount(indexes.provinceCityByDate, makeLocationDateKey(`${province}\u001e${city}`, serialKey));
  }
}

function buildDistrictShareIndexes(billingRows) {
  const indexes = createDistrictShareIndexes();

  for (const row of billingRows) {
    addBillingRowToDistrictShareIndexes(indexes, row);
  }

  return indexes;
}

function calculateDistrictShareMapFromIndexes(indexes, rules) {
  const activeRules = rules || [];
  const shareMap = new Map();

  activeRules.forEach((rule, index) => {
    const runtimeKey = getDistrictShareRuntimeKey(rule, index);
    const periodTotalCount = sumDateRangeCounts(indexes.totalByDate, rule);
    const localCount = calculateLocalCountForShareRule(rule, indexes);

    if (!localCount) {
      shareMap.set(runtimeKey, 0);
      return;
    }

    const includedRatio = toNumber(
      rule.includedRatio !== undefined ? rule.includedRatio : rule.exemptRatio,
      0
    );

    const unitPrice = toNumber(rule.unitPrice, 0);
    const includedCount = periodTotalCount * includedRatio;
    const overCount = Math.max(localCount - includedCount, 0);
    const totalCharge = overCount * unitPrice;
    const perPieceShare = localCount > 0 ? totalCharge / localCount : 0;

    shareMap.set(runtimeKey, round4(perPieceShare));

    writeLog(
      `地区加收分摊 ${rule.key}: periodTotal=${periodTotalCount}, local=${localCount}, includedRatio=${includedRatio}, included=${includedCount}, over=${overCount}, unitPrice=${unitPrice}, perPieceShare=${round4(perPieceShare)}, start=${toNumber(rule.startSerial, 0)}, end=${toNumber(rule.endSerial, 999999)}`
    );
  });

  return shareMap;
}

function calculateDistrictShareMap(billingRows, rules) {
  return calculateDistrictShareMapFromIndexes(buildDistrictShareIndexes(billingRows), rules);
}

async function scanBillingForShareStats(billingFile, rules, onProgress, sampleLimit = 0) {
  const indexes = createDistrictShareIndexes();
  let billingRowCount = 0;

  emit(onProgress, 8, '正在预扫描快递公司账单：统计地区加收包比例...');

  await readStreamingSheetRows(billingFile, 0, BILLING_HEADERS, {
    label: '快递公司账单预扫描',
    onProgress,
    progressPercent: 10,
    progressEvery: 50000,
    onRow: async (row, rowCount) => {
      billingRowCount = rowCount;
      addBillingRowToDistrictShareIndexes(indexes, row);

      if (rowCount % 50000 === 0) {
        const percent = 8 + Math.min(10, Math.round(rowCount / 30000));
        emit(onProgress, percent, `正在预扫描快递公司账单：${rowCount.toLocaleString()} 行`);
        await new Promise((resolve) => setImmediate(resolve));
      }
    },
    shouldStop: (dataRows) => sampleLimit > 0 && dataRows >= sampleLimit
  });

  const districtShareMap = calculateDistrictShareMapFromIndexes(indexes, rules || []);
  await releaseLargeWorkbookMemory('快递公司账单包比例预扫描');

  return {
    billingRowCount,
    districtShareMap
  };
}

function normalizeRuntimeRules(rules) {
  const source = rules && typeof rules === 'object' ? rules : {};

  return {
    ...defaultRules,
    ...source,
    specialRegions: {
      ...(defaultRules.specialRegions || {}),
      ...(source.specialRegions || {})
    },
    waybillFeeByDateSerial: source.waybillFeeByDateSerial || defaultRules.waybillFeeByDateSerial || [],
    provinceFreightRules: source.provinceFreightRules || defaultRules.provinceFreightRules || [],
    districtSurchargeRules: source.districtSurchargeRules || defaultRules.districtSurchargeRules || [],
    districtShareRules: source.districtShareRules || defaultRules.districtShareRules || [],
    tempFeeChangeRules: source.tempFeeChangeRules || defaultRules.tempFeeChangeRules || [],
    volumeRules: source.volumeRules || defaultRules.volumeRules || [],
    volumeDivisor10000Provinces: source.volumeDivisor10000Provinces || defaultRules.volumeDivisor10000Provinces || []
  };
}

function ruleSpecificity(rule) {
  let score = toNumber(rule.priority, 0);
  const provinces = rule.provinceAnyOf || [];
  const cities = rule.cityAnyOf || [];

  if (cities.length && !cities.includes('*')) score += 20;
  if (provinces.length && !provinces.includes('*')) score += 10;

  return score;
}

function findBestRule(ruleList, province, city, billDateValue) {
  const serial = excelDateSerial(billDateValue, NaN);

  return [...(ruleList || [])]
    .filter((rule) => ruleMatches(rule, province, city, serial))
    .sort((a, b) => ruleSpecificity(b) - ruleSpecificity(a))[0] || null;
}

function removeNullFields(rule = {}) {
  const cleaned = {};

  for (const [key, value] of Object.entries(rule)) {
    if (value !== null && value !== undefined && value !== '') {
      cleaned[key] = value;
    }
  }

  return cleaned;
}

function getBestTempRule(province, city, billDateValue, rules, predicate) {
  if (!rules) return null;

  const serial = excelDateSerial(billDateValue, NaN);

  return (rules.tempFeeChangeRules || [])
    .filter((rule) => ruleMatches(rule, province, city, serial))
    .filter(predicate)
    .sort((a, b) => toNumber(b.priority, 100) - toNumber(a.priority, 100))[0] || null;
}

function getDistrictRawSurcharge(province, city, billDateValue, rules) {
  const rule = findBestRule(rules.districtSurchargeRules || [], province, city, billDateValue);
  const baseSurcharge = rule ? toNumber(rule.fee, 0) : 0;

  const temp = getBestTempRule(
    province,
    city,
    billDateValue,
    rules,
    (item) => item.districtSurcharge !== null && item.districtSurcharge !== undefined
  );

  if (temp) {
    // 临时费用变动里的“地区加收”按额外加收处理。
    // Example: 春节期间全国 +1.5，则在原有地区加收基础上再加 1.5。
    return baseSurcharge + toNumber(temp.districtSurcharge, 0);
  }

  return baseSurcharge;
}

function getWaybillFee(billDateValue, ruleList) {
  const serial = excelDateSerial(billDateValue, NaN);

  if (!Number.isFinite(serial)) {
    return 0;
  }

  const rules = [...(ruleList || [])].sort((a, b) => {
    const aStart = toNumber(a.startSerial !== undefined ? a.startSerial : a.fromSerial, 0);
    const bStart = toNumber(b.startSerial !== undefined ? b.startSerial : b.fromSerial, 0);
    return aStart - bStart;
  });

  const hasExplicitRanges = rules.some((rule) => rule.endSerial !== undefined && rule.endSerial !== null && toNumber(rule.endSerial, 999999) < 999999);

  if (hasExplicitRanges) {
    const matched = rules.find((rule) => {
      const start = toNumber(rule.startSerial !== undefined ? rule.startSerial : rule.fromSerial, 0);
      const end = toNumber(rule.endSerial, 999999);
      return serial >= start && serial <= end;
    });

    return matched ? toNumber(matched.fee, 0) : 0;
  }

  let result = 0;

  for (const rule of rules) {
    const start = toNumber(rule.startSerial !== undefined ? rule.startSerial : rule.fromSerial, 0);

    if (serial >= start) {
      result = toNumber(rule.fee, 0);
    } else {
      break;
    }
  }

  return result;
}

function getWaybillFeeFor(province, city, billDateValue, rules) {
  const temp = getBestTempRule(
    province,
    city,
    billDateValue,
    rules,
    (rule) => rule.waybillFee !== null && rule.waybillFee !== undefined
  );

  if (temp) {
    return toNumber(temp.waybillFee, 0);
  }

  return getWaybillFee(billDateValue, rules.waybillFeeByDateSerial || []);
}

function getVolumeDivisor(province, rules, billDateValue) {
  const rule = findBestRule(rules.volumeRules || [], province, '', billDateValue);

  if (rule && rule.divisor) {
    return toNumber(rule.divisor, 7000);
  }

  const p = normalizeText(province);

  return (rules.volumeDivisor10000Provinces || []).includes(p) ? 10000 : 7000;
}

function calcVolumeWeight(province, length, width, height, rules, billDateValue) {
  if (!length || !width || !height) {
    return 0;
  }

  const divisor = getVolumeDivisor(province, rules, billDateValue);

  return (length * width * height) / divisor;
}

function getRegionRenewRate(province, regionRenewPrice, rules) {
  const p = normalizeText(province);

  if (regionRenewPrice.has(p)) {
    return toNumber(regionRenewPrice.get(p), 0);
  }

  if (rules.specialRegions.xinjiangTibetProvinces.includes(p)) {
    return rules.specialRegions.xinjiangTibetRenewRate;
  }

  if (rules.specialRegions.hongKongTaiwanProvinces.includes(p)) {
    return rules.specialRegions.hongKongTaiwanRenewRate;
  }

  return 0;
}

function calcFreightByRule(rule, calcWeight) {
  const w = Math.max(0, toNumber(calcWeight, 0));
  const firstWeight = toNumber(rule.firstWeight, 0);
  const firstFee = toNumber(rule.firstFee, 0);
  const renewFee = toNumber(rule.renewFee, 0);
  const mode = normalizeCalculationMode(rule.calculationMode, 'floorStep');

  if (w <= 0) return 0;

  if (mode === 'actualWeightTimesRate' || mode === 'actual_weight_times_rate') {
    return w * renewFee;
  }

  if (w <= firstWeight) {
    return firstFee;
  }

  if (mode === 'ceilExtra' || mode === 'ceil_extra') {
    return firstFee + Math.ceil(Math.max(0, w - firstWeight)) * renewFee;
  }

  return firstFee + renewFee * Math.max(0, Math.floor(w - 0.01));
}

function calcOurFreight(province, city, billDateValue, calcWeight, regionRenewPrice, rules) {
  const temp = getBestTempRule(
    province,
    city,
    billDateValue,
    rules,
    (rule) => rule.firstWeight !== null && rule.firstWeight !== undefined || rule.firstFee !== null && rule.firstFee !== undefined || rule.renewFee !== null && rule.renewFee !== undefined || rule.calculationMode
  );

  const baseRule = findBestRule(rules.provinceFreightRules || [], province, city, billDateValue);

  if (baseRule || temp) {
    const mergedRule = {
      ...(baseRule || {}),
      ...removeNullFields(temp || {})
    };

    return calcFreightByRule(mergedRule, calcWeight);
  }

  const p = normalizeText(province);
  const w = Math.max(0, toNumber(calcWeight, 0));
  const special = rules.specialRegions;

  if (special.xinjiangTibetProvinces.includes(p)) {
    if (w <= 0) return 0;

    if (normalizeCalculationMode(special.xinjiangTibetMode, 'floorStep') === 'actualWeightTimesRate') {
      return w * toNumber(special.xinjiangTibetRenewRate, 0);
    }

    return toNumber(special.xinjiangTibetRenewRate, 0) * Math.max(0, Math.floor(w - 0.01));
  }

  if (special.hongKongTaiwanProvinces.includes(p)) {
    if (w <= special.hongKongTaiwanFirstWeight) {
      return toNumber(special.hongKongTaiwanFirstFee, 0);
    }

    return toNumber(special.hongKongTaiwanFirstFee, 0) +
      toNumber(special.hongKongTaiwanRenewRate, 0) * Math.max(0, Math.floor(w - 0.01));
  }

  if (w <= special.mainlandFirstWeight) {
    return toNumber(special.mainlandFirstFee, 0);
  }

  const renew = getRegionRenewRate(p, regionRenewPrice, rules);

  return toNumber(special.mainlandFirstFee, 0) + renew * Math.max(0, Math.floor(w - 0.01));
}

function applyWidths(sheet, widths) {
  sheet.columns = widths.map((width) => ({ width }));
}

function cleanExcelValue(value) {
  if (value === null || value === undefined) return '';

  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : '';
  }

  if (value instanceof Date) {
    return value;
  }

  return String(value)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .slice(0, 32000);
}

function addCommittedRow(sheet, row) {
  sheet.addRow(row.map(cleanExcelValue)).commit();
}

function ensureCanWriteOutput(outputFile) {
  const dir = path.dirname(outputFile);

  if (dir && dir !== '.') {
    fs.mkdirSync(dir, { recursive: true });
  }

  if (fs.existsSync(outputFile)) {
    try {
      fs.unlinkSync(outputFile);
    } catch (error) {
      throw new Error(`Cannot overwrite output file. Please close the existing Excel file first, then run again.\n${outputFile}\n${error.message}`);
    }
  }
}

function createStreamingWorkbook(outputFile) {
  ensureCanWriteOutput(outputFile);

  return new ExcelJS.stream.xlsx.WorkbookWriter({
    filename: outputFile,
    useStyles: false,
    useSharedStrings: false,
    zip: {
      zlib: {
        level: 1
      }
    }
  });
}

async function reconcile({ billingFile, ownRecordFiles, outputFile, rules = defaultRules, sampleLimit = 0 }, onProgress = () => {}) {
  rules = normalizeRuntimeRules(rules);

  if (!billingFile) {
    throw new Error('Please choose the package-company billing file.');
  }

  if (!ownRecordFiles || ownRecordFiles.length === 0) {
    throw new Error('Please choose at least one WDT shipping-record file.');
  }

  if (!outputFile) {
    throw new Error('Please choose where to save the output file.');
  }

  ACTIVE_LOG_FILE = getLogFilePath(outputFile);

  try {
    if (fs.existsSync(ACTIVE_LOG_FILE)) {
      fs.unlinkSync(ACTIVE_LOG_FILE);
    }
  } catch (_error) {}

  writeLog('Starting reconciliation v4 streaming reader + streaming writer');
  writeLog(`billingFile=${billingFile}`);
  writeLog(`ownRecordFiles=${ownRecordFiles.join(' | ')}`);
  writeLog(`outputFile=${outputFile}`);

  if (sampleLimit) {
    writeLog(`sampleLimit=${sampleLimit}`);
  }

  emit(onProgress, 1, '开始生成对账单。v4 使用流式读取+流式写入，适合大文件。');

  const regionRenewPrice = await loadRegionRenewPriceOnly(billingFile, onProgress);
  const { map: ownMap, ztoRowCount, totalRows, duplicateTrackingCount } = await buildOwnRecordMap(ownRecordFiles, onProgress);

  emit(onProgress, 66, '正在预扫描快递公司账单：计算包比例分摊...');
  const { billingRowCount, districtShareMap } = await scanBillingForShareStats(
    billingFile,
    rules.districtShareRules || [],
    onProgress,
    sampleLimit
  );

  if (sampleLimit > 0) {
    emit(onProgress, 66, `快速测试模式：只处理前 ${billingRowCount.toLocaleString()} 行快递账单。`);
  }

  emit(onProgress, 68, '正在创建输出工作簿...');
  const wb = createStreamingWorkbook(outputFile);

  const summarySheet = wb.addWorksheet('Summary');
  applyWidths(summarySheet, [48, 18]);

  const resultSheet = wb.addWorksheet('对账结果');
  applyWidths(resultSheet, [
    16, 12, 20, 16, 16, 12, 12,
    10, 10, 10, 10, 14, 10, 14,
    10, 10, 10, 18, 8, 8, 8,
    10, 10, 10, 10, 10, 16
  ]);
  addCommittedRow(resultSheet, OUTPUT_HEADERS);

  const unmatchedBillSheet = wb.addWorksheet('快递账单未匹配');
  applyWidths(unmatchedBillSheet, new Array(BILLING_HEADERS.length).fill(14));
  addCommittedRow(unmatchedBillSheet, BILLING_HEADERS);

  const ruleSheet = wb.addWorksheet('规则');
  applyWidths(ruleSheet, [16, 16, 36, 16, 14, 10, 10]);

  const matchedOwnTrackings = new Set();

  let companyTotalSum = 0;
  let ourTotalSum = 0;
  let splitTotalSum = 0;
  let nonZeroDiffCount = 0;
  let unmatchedBillCount = 0;

  const totalBillingRows = billingRowCount;

  emit(onProgress, 70, `开始逐单核对：共 ${totalBillingRows.toLocaleString()} 行快递账单`);

  await readStreamingSheetRows(billingFile, 0, BILLING_HEADERS, {
    label: '快递公司账单逐单核对',
    onProgress,
    progressPercent: 70,
    progressEvery: 50000,
    shouldStop: (dataRows) => sampleLimit > 0 && dataRows >= sampleLimit,
    onRow: async (bill, rowCount) => {
      const tracking = normalizeTracking(getAny(bill, ['运单号', '物流单号']));
      const own = ownMap.get(tracking);

      if (own) {
        matchedOwnTrackings.add(tracking);
      } else {
        unmatchedBillCount += 1;

        addCommittedRow(unmatchedBillSheet, BILLING_HEADERS.map((header) => {
          const value = getAny(bill, [header]);
          return header === '账单日期' || header === '日期' ? excelDateToString(value) : value;
        }));
      }

      const province = normalizeText(getAny(bill, ['目的地省', '省份']));
      const city = normalizeText(getAny(bill, ['目的地市', '城市']));
      const billDate = getAny(bill, ['账单日期', '日期']);
      const billDateText = excelDateToString(billDate);

      const settlementWeight = toNumber(getAny(bill, ['结算重量']), 0);
      const companyFreight = toNumber(getAny(bill, ['客户运费']), 0);
      const companySurcharge = toNumber(getAny(bill, ['加收']), 0);
      const companyTotal = toNumber(getAny(bill, ['总计', '合计']), companyFreight + companySurcharge);

      const rawLength = own ? getOwnCompactField(own, '长') : '';
      const rawWidth = own ? getOwnCompactField(own, '宽') : '';
      const rawHeight = own ? getOwnCompactField(own, '高') : '';
      const rawActualWeight = own ? getOwnCompactField(own, '重量') : '';

      let length = toNumber(rawLength, 0);
      let width = toNumber(rawWidth, 0);
      let height = toNumber(rawHeight, 0);

      const actualWeight = toNumber(rawActualWeight, 0);
      const hasCompleteDimensions = length > 0 && width > 0 && height > 0;
      const hasOwnWeight = actualWeight > 0;
      const shouldUseSettlementWeight = settlementWeight > 0 && !hasCompleteDimensions && !hasOwnWeight;

      let volumeWeight = calcVolumeWeight(province, length, width, height, rules, billDate);
      let calcWeight = Math.max(volumeWeight, actualWeight);
      let usedSettlementWeightFallback = false;

      // If WDT is missing both dimensions and weight, use the carrier's settlement weight
      // so the package is still charged instead of incorrectly becoming 0.
      if (shouldUseSettlementWeight) {
        length = 0;
        width = 0;
        height = 0;
        volumeWeight = 0;
        calcWeight = settlementWeight;
        usedSettlementWeightFallback = true;
      } else if (settlementWeight > 0 && calcWeight > settlementWeight) {
        length = 0;
        width = 0;
        height = 0;
        volumeWeight = 0;
        calcWeight = settlementWeight;
      }

      const groupKey = findGroupKey(bill, rules.districtShareRules || []);
      const districtShare = groupKey ? toNumber(districtShareMap.get(groupKey), 0) : 0;

      const waybillFee = getWaybillFeeFor(province, city, billDate, rules);
      const ourCheckFee = calcOurFreight(province, city, billDate, calcWeight, regionRenewPrice, rules);
      const districtAdd = getDistrictRawSurcharge(province, city, billDate, rules);

      const splitTotal = districtShare + waybillFee + ourCheckFee;
      const ourTotal = ourCheckFee + districtAdd;
      const weightDiff = settlementWeight - calcWeight;
      const feeDiff = companyTotal - ourTotal;

      if (Math.abs(feeDiff) > 0.0001) {
        nonZeroDiffCount += 1;
      }

      companyTotalSum += companyTotal;
      ourTotalSum += ourTotal;
      splitTotalSum += splitTotal;

      addCommittedRow(resultSheet, [
        tracking,
        getAny(bill, ['包号']),
        billDateText,
        getAny(bill, ['客户名称']),
        getAny(bill, ['主店铺']),
        province,
        city,
        settlementWeight,
        companyFreight,
        companySurcharge,
        round2(companyTotal),
        round4(districtShare),
        round2(waybillFee),
        round2(splitTotal),
        round2(ourCheckFee),
        round2(districtAdd),
        round2(ourTotal),
        own ? getOwnCompactField(own, '店铺') : '',
        round4(length),
        round4(width),
        round4(height),
        round4(volumeWeight),
        round4(actualWeight),
        round4(calcWeight),
        round4(weightDiff),
        round2(feeDiff),
        !own
          ? (usedSettlementWeightFallback ? '未找到我方物流单，使用结算重量' : '未找到我方物流单')
          : (usedSettlementWeightFallback ? '缺少长宽高/重量，使用结算重量' : (Math.abs(feeDiff) > 0.0001 ? '重量差异' : ''))
      ]);

      if (rowCount % 5000 === 0 || rowCount === totalBillingRows) {
        const percent = 70 + Math.round((rowCount / Math.max(totalBillingRows, 1)) * 15);

        emit(
          onProgress,
          percent,
          `正在逐单核对并写入：${rowCount.toLocaleString()} / ${totalBillingRows.toLocaleString()} 行`
        );

        await new Promise((resolve) => setImmediate(resolve));
      }
    }
  });

  emit(onProgress, 86, '正在提交“对账结果”和“快递账单未匹配”工作表...');

  resultSheet.commit();
  unmatchedBillSheet.commit();

  const unmatchedOwnCount = 0;
  emit(onProgress, 88, '已跳过“我方未出账单”功能。');

  emit(onProgress, 92, '正在写入 Summary 和规则...');

  const summaryItems = [
    { 项目: '运行模式', 数值: sampleLimit > 0 ? `快速测试：前 ${billingRowCount} 行` : '完整运行' },
    { 项目: '快递公司账单行数', 数值: billingRowCount },
    { 项目: '旺店通总行数', 数值: totalRows },
    { 项目: '旺店通中通行数', 数值: ztoRowCount },
    { 项目: '匹配到的运单数', 数值: matchedOwnTrackings.size },
    { 项目: '快递账单未匹配我方记录', 数值: unmatchedBillCount },
    { 项目: '我方物流单号重复数', 数值: duplicateTrackingCount },
    { 项目: '差额不为 0 的行数', 数值: nonZeroDiffCount },
    { 项目: '快递公司总计合计', 数值: round2(companyTotalSum) },
    { 项目: '我方合计', 数值: round2(ourTotalSum) },
    { 项目: '总差额 = 快递公司总计 - 我方合计', 数值: round2(companyTotalSum - ourTotalSum) },
    { 项目: '分摊后合计汇总（地区加收分摊+面单费+我方核对）', 数值: round2(splitTotalSum) },
    { 项目: '处理日志', 数值: ACTIVE_LOG_FILE }
  ];

  addCommittedRow(summarySheet, ['项目', '数值']);

  for (const item of summaryItems) {
    addCommittedRow(summarySheet, [item.项目, item.数值]);
  }

  summarySheet.commit();

  addCommittedRow(ruleSheet, ['规则类型', '规则名', '省份', '城市', 'Excel日期序号', '费用', '减免比例']);

  for (const r of (rules.districtSurchargeRules || [])) {
    addCommittedRow(ruleSheet, [
      '地区加收',
      r.key,
      (r.provinceAnyOf || []).join(','),
      (r.cityAnyOf || []).join(','),
      '',
      r.fee,
      ''
    ]);
  }

  for (const r of (rules.districtShareRules || [])) {
    addCommittedRow(ruleSheet, [
      '地区加收分摊',
      r.key,
      (r.provinceAnyOf || []).join(','),
      (r.cityAnyOf || []).join(','),
      '',
      r.unitPrice,
      r.includedRatio !== undefined ? r.includedRatio : r.exemptRatio
    ]);
  }

  for (const r of (rules.waybillFeeByDateSerial || [])) {
    addCommittedRow(ruleSheet, [
      '面单费',
      '按日期',
      '',
      '',
      r.fromSerial,
      r.fee,
      ''
    ]);
  }

  ruleSheet.commit();

  emit(onProgress, 96, '正在完成 Excel 文件写入，这一步可能还需要一点时间。请不要关闭窗口。');

  await wb.commit();

  const outputBytes = fs.existsSync(outputFile) ? fs.statSync(outputFile).size : 0;

  writeLog(`Output file size=${outputBytes} bytes`);

  if (outputBytes < 10000) {
    throw new Error(`输出文件看起来不完整，文件太小：${outputBytes} bytes`);
  }

  emit(onProgress, 100, '生成完成。');
  writeLog('Finished successfully');

  return {
    outputFile,
    logFile: ACTIVE_LOG_FILE,
    billingRows: billingRowCount,
    ownZtoRows: ztoRowCount,
    matchedRows: matchedOwnTrackings.size,
    unmatchedBillRows: unmatchedBillCount,
    nonZeroDiffCount,
    companyTotalSum: round2(companyTotalSum),
    ourTotalSum: round2(ourTotalSum),
    differenceSum: round2(companyTotalSum - ourTotalSum),
    unmatchedOwnRows: unmatchedOwnCount
  };
}

module.exports = {
  reconcile,
  getLogFilePath
};