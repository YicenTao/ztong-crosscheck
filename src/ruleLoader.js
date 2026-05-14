const path = require('path');
const ExcelJS = require('exceljs');

function normalizeText(value) {
  return String(value ?? '')
    .replace(/\u00a0/g, ' ')
    .trim();
}

function normalizeHeader(value) {
  return normalizeText(value)
    .replace(/\s+/g, '')
    .replace(/[（）()]/g, '')
    .replace(/：/g, ':')
    .toLowerCase();
}


function normalizeCalculationMode(value, fallback = '') {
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

function toNumber(value, fallback = 0) {
  if (value === null || value === undefined || value === '') return fallback;

  if (typeof value === 'number' && Number.isFinite(value)) return value;

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return fallback;
  }

  const cleaned = String(value)
    .replace(/,/g, '')
    .replace(/￥/g, '')
    .replace(/%/g, '')
    .trim();

  if (!cleaned) return fallback;

  const n = Number(cleaned);

  return Number.isFinite(n) ? n : fallback;
}

function pad2(value) {
  return String(value).padStart(2, '0');
}

function dateToExcelSerial(date) {
  return date.getTime() / (86400 * 1000) + 25569;
}

function parseDateSerial(value, fallback = null) {
  if (value === null || value === undefined || value === '') return fallback;

  if (typeof value === 'number' && Number.isFinite(value)) {
    return value;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return dateToExcelSerial(value);
  }

  if (typeof value === 'object') {
    if (value.result !== undefined) return parseDateSerial(value.result, fallback);
    if (value.text !== undefined) return parseDateSerial(value.text, fallback);

    if (value.richText) {
      return parseDateSerial(value.richText.map((part) => part.text || '').join(''), fallback);
    }
  }

  const text = String(value).trim();

  if (!text) return fallback;

  const numeric = Number(text);
  if (Number.isFinite(numeric)) return numeric;

  const normalized = text
    .replace(/[年月]/g, '-')
    .replace(/[日号]/g, '')
    .replace(/\./g, '-')
    .replace(/\//g, '-')
    .trim();

  const parsed = new Date(normalized);

  if (!Number.isNaN(parsed.getTime())) {
    return dateToExcelSerial(parsed);
  }

  return fallback;
}

function excelSerialToText(serial) {
  if (!Number.isFinite(Number(serial))) return '';

  const milliseconds = Math.round((Number(serial) - 25569) * 86400 * 1000);
  const d = new Date(milliseconds);

  return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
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

function splitList(value) {
  const text = normalizeText(value);

  if (!text) return [];

  if (text === '*' || text === '全国' || text === '全部' || text === '所有') {
    return ['*'];
  }

  return text
    .split(/[、,，;；|]/)
    .map((item) => normalizeText(item))
    .filter(Boolean);
}

function asNullableNumber(value) {
  if (value === null || value === undefined || value === '') return null;

  const text = String(value).trim();

  if (!text) return null;

  const n = toNumber(value, NaN);

  return Number.isFinite(n) ? n : null;
}

function asNullableText(value) {
  const text = normalizeText(value);
  return text ? text : null;
}

function findWorksheet(workbook, candidates) {
  const normalizedCandidates = candidates.map(normalizeHeader);

  return workbook.worksheets.find((sheet) => {
    const normalizedName = normalizeHeader(sheet.name);
    return normalizedCandidates.some((candidate) => normalizedName === candidate || normalizedName.includes(candidate));
  }) || null;
}

function buildHeaderMap(sheet) {
  let bestRowNumber = 1;
  let bestMap = new Map();
  let bestScore = 0;

  const maxScan = Math.min(sheet.rowCount, 20);

  for (let rowNumber = 1; rowNumber <= maxScan; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const map = new Map();
    let score = 0;

    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const raw = normalizeCellValue(cell.value);
      const header = normalizeHeader(raw);

      if (!header) return;

      map.set(header, colNumber);
      score += 1;
    });

    if (score > bestScore) {
      bestScore = score;
      bestRowNumber = rowNumber;
      bestMap = map;
    }
  }

  return {
    headerRowNumber: bestRowNumber,
    headerMap: bestMap
  };
}

function getColumn(headerMap, aliases) {
  for (const alias of aliases) {
    const key = normalizeHeader(alias);

    if (headerMap.has(key)) {
      return headerMap.get(key);
    }
  }

  return null;
}

function getCell(row, headerMap, aliases, fallback = '') {
  const col = getColumn(headerMap, aliases);

  if (!col) return fallback;

  return normalizeCellValue(row.getCell(col).value);
}

function readSheetObjects(sheet, aliasGroups = {}) {
  if (!sheet) return [];

  const { headerRowNumber, headerMap } = buildHeaderMap(sheet);
  const rows = [];

  for (let rowNumber = headerRowNumber + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const obj = {
      __rowNumber: rowNumber
    };

    let hasValue = false;

    for (const [fieldName, aliases] of Object.entries(aliasGroups)) {
      const value = getCell(row, headerMap, aliases, '');

      if (value !== '' && value !== null && value !== undefined) {
        hasValue = true;
      }

      obj[fieldName] = value;
    }

    if (hasValue) rows.push(obj);
  }

  return rows;
}

function isEnabled(value) {
  const text = normalizeText(value);

  if (!text) return true;

  return !['否', 'no', 'n', 'false', '0', '停用', '禁用'].includes(text.toLowerCase());
}

function makeDateRange(row) {
  const startSerial = parseDateSerial(row.startDate, null);
  const endSerial = parseDateSerial(row.endDate, null);

  return {
    startSerial: startSerial ?? 0,
    endSerial: endSerial ?? 999999,
    startDateText: startSerial ? excelSerialToText(startSerial) : '',
    endDateText: endSerial ? excelSerialToText(endSerial) : ''
  };
}

function parseWaybillFeeRules(sheet) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    startDate: ['开始日期', '生效开始日期', '起始日期', '开始时间', 'from', 'start'],
    endDate: ['结束日期', '生效结束日期', '截止日期', '结束时间', 'to', 'end'],
    fee: ['面单费', '费用', '单价', '价格'],
    note: ['备注', '说明']
  });

  return rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);

      return {
        key: `面单费_${index + 1}`,
        fromSerial: range.startSerial,
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        fee: toNumber(row.fee, 0),
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => rule.fee || rule.fee === 0)
    .sort((a, b) => a.startSerial - b.startSerial);
}

function parseProvinceFreightRules(sheet) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    province: ['省份', '目的地省', '地区', '省'],
    city: ['城市', '目的地市', '市'],
    firstWeight: ['新首重kg', '新首重', '首重', '首重kg', '首重重量', '首重KG'],
    firstFee: ['新首重费用', '首重费用', '首重费', '首重价格'],
    renewFee: ['新续重费用', '续重费用', '续重费', '续重价格', '地区续重价', '续重'],
    calculationMode: ['重量计算方式', '续重计费方式', '计费方式', '计算方式', '模式'],
    startDate: ['开始日期', '生效开始日期', '起始日期'],
    endDate: ['结束日期', '生效结束日期', '截止日期'],
    note: ['备注', '说明']
  });

  return rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);

      return {
        key: `基础运费_${normalizeText(row.province) || '全国'}_${normalizeText(row.city) || '全部'}_${index + 1}`,
        provinceAnyOf: splitList(row.province),
        cityAnyOf: splitList(row.city),
        firstWeight: toNumber(row.firstWeight, 0),
        firstFee: toNumber(row.firstFee, 0),
        renewFee: toNumber(row.renewFee, 0),
        calculationMode: normalizeCalculationMode(row.calculationMode, 'floorStep'),
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.firstWeight || rule.firstFee || rule.renewFee);
}

function parseDistrictSurchargeRules(sheet) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    key: ['规则名', '名称', 'key'],
    province: ['省份', '目的地省', '地区', '省'],
    city: ['城市', '目的地市', '市'],
    fee: ['地区加收', '原始地区加收', '单票加收', '加收金额', '费用'],
    includedRatio: ['包比例', '包裹比例', '包占比', '包含比例', '免加收比例', '减免比例'],
    startDate: ['开始日期', '生效开始日期', '起始日期'],
    endDate: ['结束日期', '生效结束日期', '截止日期'],
    note: ['备注', '说明']
  });

  return rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);
      const key = normalizeText(row.key) ||
        normalizeText(row.city) ||
        normalizeText(row.province) ||
        `地区加收_${index + 1}`;

      return {
        key,
        provinceAnyOf: splitList(row.province),
        cityAnyOf: splitList(row.city),
        fee: toNumber(row.fee, 0),
        includedRatio: (() => {
          let ratio = toNumber(row.includedRatio, 0);
          return ratio > 1 ? ratio / 100 : ratio;
        })(),
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.fee);
}

function parseDistrictShareRules(sheet, fallbackDistrictSurchargeRules = []) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    key: ['规则名', '名称', 'key'],
    province: ['省份', '目的地省', '地区', '省'],
    city: ['城市', '目的地市', '市'],
    includedRatio: ['包比例', '包裹比例', '包占比', '包含比例', '免加收比例', '减免比例'],
    unitPrice: ['地区加收', '原始地区加收', '单票加收', '加收金额', '费用', '单价'],
    startDate: ['开始日期', '生效开始日期', '起始日期'],
    endDate: ['结束日期', '生效结束日期', '截止日期'],
    note: ['备注', '说明']
  });

  const parsed = rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);
      const key = normalizeText(row.key) ||
        normalizeText(row.city) ||
        normalizeText(row.province) ||
        `地区加收分摊_${index + 1}`;

      let includedRatio = toNumber(row.includedRatio, 0);

      // If user types 2 instead of 0.02, treat it as 2%.
      if (includedRatio > 1) {
        includedRatio = includedRatio / 100;
      }

      return {
        key,
        provinceAnyOf: splitList(row.province),
        cityAnyOf: splitList(row.city),
        includedRatio,
        exemptRatio: includedRatio,
        unitPrice: toNumber(row.unitPrice, 0),
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.unitPrice || rule.includedRatio);

  // If the user's template only has 地区加收规则 and no separate 分摊 sheet,
  // create matching share rules with includedRatio = 0.
  if (parsed.length === 0 && fallbackDistrictSurchargeRules.length > 0) {
    return fallbackDistrictSurchargeRules.map((rule) => ({
      key: rule.key,
      provinceAnyOf: rule.provinceAnyOf || [],
      cityAnyOf: rule.cityAnyOf || [],
      includedRatio: rule.includedRatio !== undefined ? rule.includedRatio : 0,
      exemptRatio: rule.includedRatio !== undefined ? rule.includedRatio : 0,
      unitPrice: toNumber(rule.fee, 0),
      startSerial: rule.startSerial ?? 0,
      endSerial: rule.endSerial ?? 999999,
      note: rule.includedRatio !== undefined ? '自动从地区加收规则生成；沿用包比例' : '自动从地区加收规则生成；包比例默认为 0',
      __sourceRow: rule.__sourceRow
    }));
  }

  return parsed;
}

function parseTempFeeChangeRules(sheet) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    key: ['规则名', '名称', 'key'],
    province: ['省份', '目的地省', '地区', '省'],
    city: ['城市', '目的地市', '市'],
    startDate: ['开始日期', '生效开始日期', '起始日期', '开始时间'],
    endDate: ['结束日期', '生效结束日期', '截止日期', '结束时间'],
    firstWeight: ['新首重kg', '新首重', '首重', '首重kg', '首重重量', '首重KG'],
    firstFee: ['新首重费用', '首重费用', '首重费', '首重价格'],
    renewFee: ['新续重费用', '续重费用', '续重费', '续重价格', '地区续重价', '续重'],
    waybillFee: ['面单费', '临时面单费', '新面单费'],
    districtSurcharge: ['地区加收', '临时地区加收', '新地区加收', '临时加收', '新加收', '单票加收', '加收金额'],
    calculationMode: ['重量计算方式', '续重计费方式', '计费方式', '计算方式', '模式'],
    priority: ['优先级', 'priority'],
    note: ['备注', '说明']
  });

  return rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);
      const provinceAnyOf = splitList(row.province);
      const cityAnyOf = splitList(row.city);
      const firstWeight = asNullableNumber(row.firstWeight);
      const firstFee = asNullableNumber(row.firstFee);
      const renewFee = asNullableNumber(row.renewFee);
      const waybillFee = asNullableNumber(row.waybillFee);
      const districtSurcharge = asNullableNumber(row.districtSurcharge);
      const calculationMode = normalizeCalculationMode(row.calculationMode, null);
      const hasTempChange = firstWeight !== null ||
        firstFee !== null ||
        renewFee !== null ||
        waybillFee !== null ||
        districtSurcharge !== null ||
        calculationMode;

      // In the rule template, blank province + blank city means the temporary change
      // applies to all destinations. Store it as '*' so the app can display it
      // clearly instead of making the imported row look missing.
      if (hasTempChange && provinceAnyOf.length === 0 && cityAnyOf.length === 0) {
        provinceAnyOf.push('*');
      }

      return {
        key: normalizeText(row.key) || `临时费用变动_${index + 1}`,
        provinceAnyOf,
        cityAnyOf,
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        firstWeight,
        firstFee,
        renewFee,
        waybillFee,
        districtSurcharge,
        calculationMode,
        priority: toNumber(row.priority, 100),
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => {
      return rule.provinceAnyOf.length ||
        rule.cityAnyOf.length ||
        rule.firstWeight !== null ||
        rule.firstFee !== null ||
        rule.renewFee !== null ||
        rule.waybillFee !== null ||
        rule.districtSurcharge !== null ||
        rule.calculationMode;
    });
}

function parseVolumeRules(sheet) {
  const rows = readSheetObjects(sheet, {
    enabled: ['启用', '是否启用', '状态'],
    key: ['规则名', '名称', 'key'],
    province: ['省份', '目的地省', '地区', '省'],
    divisor: ['体积重除数', '除数', '泡重除数', '体积除数'],
    startDate: ['开始日期', '生效开始日期', '起始日期'],
    endDate: ['结束日期', '生效结束日期', '截止日期'],
    note: ['备注', '说明']
  });

  return rows
    .filter((row) => isEnabled(row.enabled))
    .map((row, index) => {
      const range = makeDateRange(row);
      const provinceList = splitList(row.province);

      return {
        key: normalizeText(row.key) || `体积重_${index + 1}`,
        provinceAnyOf: provinceList,
        any: provinceList.includes('*') || provinceList.length === 0,
        divisor: toNumber(row.divisor, 7000),
        startSerial: range.startSerial,
        endSerial: range.endSerial,
        note: normalizeText(row.note),
        __sourceRow: row.__rowNumber
      };
    })
    .filter((rule) => rule.divisor);
}

function collectWarnings(rules) {
  const warnings = [];

  if (!rules.waybillFeeByDateSerial.length) {
    warnings.push('未读取到面单费规则：01_面单费规则');
  }

  if (!rules.provinceFreightRules.length) {
    warnings.push('未读取到省份基础运费：02_省份基础运费');
  }

  if (!rules.districtSurchargeRules.length) {
    warnings.push('未读取到超比例加收规则：03_地区加收规则');
  }

  if (!rules.districtShareRules.length) {
    warnings.push('未读取到超比例加收的包比例规则。');
  }

  if (!rules.volumeRules.length) {
    warnings.push('未读取到体积重规则：05_体积重规则，将使用旧默认体积重规则。');
  }

  return warnings;
}

async function loadRulesFromExcel(ruleFile) {
  if (!ruleFile) {
    throw new Error('请选择运费规则表。');
  }

  const workbook = new ExcelJS.Workbook();

  await workbook.xlsx.readFile(ruleFile);

  const waybillSheet = findWorksheet(workbook, [
    '01_面单费规则',
    '面单费规则',
    '面单费'
  ]);

  const provinceFreightSheet = findWorksheet(workbook, [
    '02_省份基础运费',
    '省份基础运费',
    '基础运费',
    '省份运费'
  ]);

  const districtSurchargeSheet = findWorksheet(workbook, [
    '03_地区加收规则',
    '地区加收规则',
    '超比例加收',
    '地区加收'
  ]);

  const districtShareSheet = findWorksheet(workbook, [
    '04_地区加收分摊规则',
    '地区加收分摊规则',
    '超比例加收',
    '包比例'
  ]);

  const tempChangeSheet = findWorksheet(workbook, [
    '04_临时费用变动',
    '05_临时费用变动',
    '临时费用变动',
    '临时改价',
    '限时地区价格改动',
    '突然费用变动'
  ]);

  const volumeSheet = findWorksheet(workbook, [
    '05_体积重规则',
    '06_体积重规则',
    '体积重规则',
    '体积重',
    '泡重'
  ]);

  const districtSurchargeRules = parseDistrictSurchargeRules(districtSurchargeSheet);
  const districtShareRules = parseDistrictShareRules(districtShareSheet, districtSurchargeRules);

  const rules = {
    __sourceFile: ruleFile,
    __sourceFileName: path.basename(ruleFile),
    __loadedAt: new Date().toISOString(),

    waybillFeeByDateSerial: parseWaybillFeeRules(waybillSheet),
    provinceFreightRules: parseProvinceFreightRules(provinceFreightSheet),
    districtSurchargeRules,
    districtShareRules,
    tempFeeChangeRules: parseTempFeeChangeRules(tempChangeSheet),
    volumeRules: parseVolumeRules(volumeSheet),

    // Legacy compatibility. These help older reconcile.js code paths not break.
    volumeDivisor10000Provinces: ['江苏省', '浙江省', '上海', '上海市', '安徽省'],
    specialRegions: {
      mainlandFirstWeight: 3,
      mainlandFirstFee: 0,
      xinjiangTibetProvinces: ['新疆维吾尔自治区', '新疆', '西藏自治区', '西藏'],
      xinjiangTibetRenewRate: 12,
      xinjiangTibetMode: 'actualWeightTimesRate',
      hongKongTaiwanProvinces: ['香港', '香港特别行政区', '台湾', '台湾省'],
      hongKongTaiwanFirstWeight: 1,
      hongKongTaiwanFirstFee: 18,
      hongKongTaiwanRenewRate: 18
    }
  };

  rules.__warnings = collectWarnings(rules);

  return rules;
}

module.exports = {
  loadRulesFromExcel,

  // Exported for simple debugging in Node if needed.
  _internal: {
    normalizeHeader,
    normalizeCalculationMode,
    parseDateSerial,
    splitList,
    dateToExcelSerial,
    excelSerialToText
  }
};