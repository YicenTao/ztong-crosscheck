const $ = (id) => document.getElementById(id);

const RULES_STORAGE_KEY = 'ztoApp.savedRules.v3';

const DEFAULT_UI_RULES = {
  volumeDivisor10000Provinces: ['浙江省', '江苏省', '上海', '上海市', '安徽省'],
  waybillFeeByDateSerial: [
    { fromSerial: 45714, startSerial: 45714, fee: 1.70 },
    { fromSerial: 45726, startSerial: 45726, fee: 1.65 },
    { fromSerial: 45740, startSerial: 45740, fee: 1.60 },
    { fromSerial: 45753, startSerial: 45753, fee: 1.55 },
    { fromSerial: 45763, startSerial: 45763, fee: 1.50 },
    { fromSerial: 45783, startSerial: 45783, fee: 1.45 },
    { fromSerial: 45811, startSerial: 45811, fee: 1.40 },
    { fromSerial: 45835, startSerial: 45835, fee: 1.45 },
    { fromSerial: 45870, startSerial: 45870, fee: 1.50 },
    { fromSerial: 45889, startSerial: 45889, fee: 1.55 },
    { fromSerial: 45901, startSerial: 45901, fee: 1.65 },
    { fromSerial: 45924, startSerial: 45924, fee: 1.70 },
    { fromSerial: 45951, startSerial: 45951, fee: 1.75 },
    { fromSerial: 46057, startSerial: 46057, fee: 1.80 },
    { fromSerial: 46085, startSerial: 46085, fee: 1.75 },
    { fromSerial: 46097, startSerial: 46097, fee: 1.70 },
    { fromSerial: 46111, startSerial: 46111, fee: 1.65 },
    { fromSerial: 46134, startSerial: 46134, fee: 1.68 },
    { fromSerial: 46142, startSerial: 46142, fee: 1.65 }
  ],
  provinceFreightRules: [],
  districtSurchargeRules: [
    { key: '北京上海', provinceAnyOf: ['北京', '北京市', '上海', '上海市'], cityAnyOf: [], fee: 1.00, includedRatio: 0.00 },
    { key: '深圳市', provinceAnyOf: [], cityAnyOf: ['深圳市'], fee: 0.60, includedRatio: 0.02 },
    { key: '甘宁青内海', provinceAnyOf: ['甘肃省', '宁夏回族自治区', '青海省', '内蒙古自治区', '海南省'], cityAnyOf: [], fee: 0.50, includedRatio: 0.06 }
  ],
  districtShareRules: [
    { key: '北京上海', provinceAnyOf: ['北京', '北京市', '上海', '上海市'], cityAnyOf: [], includedRatio: 0.00, unitPrice: 1.00 },
    { key: '深圳市', provinceAnyOf: [], cityAnyOf: ['深圳市'], includedRatio: 0.02, unitPrice: 0.60 },
    { key: '甘宁青内海', provinceAnyOf: ['甘肃省', '宁夏回族自治区', '青海省', '内蒙古自治区', '海南省'], cityAnyOf: [], includedRatio: 0.06, unitPrice: 0.50 }
  ],
  tempFeeChangeRules: [],
  volumeRules: [
    { key: '江浙沪皖', provinceAnyOf: ['江苏省', '浙江省', '上海', '上海市', '安徽省'], divisor: 10000 },
    { key: '其他地区', provinceAnyOf: ['*'], any: true, divisor: 7000 }
  ],
  specialRegions: {
    xinjiangTibetProvinces: ['新疆维吾尔自治区', '新疆', '西藏自治区', '西藏'],
    xinjiangTibetRenewRate: 12,
    xinjiangTibetMode: 'actualWeightTimesRate',
    hongKongTaiwanProvinces: ['香港特别行政区', '香港', '台湾', '台湾省'],
    hongKongTaiwanFirstWeight: 1,
    hongKongTaiwanFirstFee: 18,
    hongKongTaiwanRenewRate: 18,
    mainlandFirstWeight: 3,
    mainlandFirstFee: 0
  }
};

let loadedRules = loadSavedRules() || deepClone(DEFAULT_UI_RULES);
let rulePreviewTimer = null;

function deepClone(value) {
  return JSON.parse(JSON.stringify(value || {}));
}

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function baseName(filePath) {
  return String(filePath || '').split(/[\\/]/).pop();
}

function toNumber(value, fallback = 0) {
  if (value === null || value === undefined || value === '') return fallback;
  const n = Number(String(value).replace(/%/g, '').trim());
  return Number.isFinite(n) ? n : fallback;
}

function splitTextList(value) {
  const text = String(value || '').trim();
  if (!text) return [];
  if (text === '*' || text === '全国' || text === '全部' || text === '所有') return ['*'];
  return text.split(/[、,，;；|]/).map((item) => item.trim()).filter(Boolean);
}

function joinList(value) {
  return Array.isArray(value) ? value.join('、') : '';
}

function joinRuleLocationList(value, showWildcardForEmpty = false) {
  if (Array.isArray(value) && value.length > 0) return value.join('、');
  return showWildcardForEmpty ? '*' : '';
}

function pad2(value) {
  return String(value).padStart(2, '0');
}

function serialToDateInput(serial) {
  const n = Number(serial);
  if (!Number.isFinite(n) || n <= 0 || n >= 999999) return '';
  const d = new Date(Math.round((n - 25569) * 86400 * 1000));
  return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
}

function dateInputToSerial(value, fallback) {
  const text = String(value || '').trim();
  if (!text) return fallback;
  const parts = text.split('-').map(Number);
  if (parts.length !== 3 || parts.some((part) => !Number.isFinite(part))) return fallback;
  const [year, month, day] = parts;
  return Math.round(Date.UTC(year, month - 1, day) / (86400 * 1000) + 25569);
}

function makeRuleKey(prefix, provinceAnyOf, cityAnyOf, index) {
  const city = (cityAnyOf || []).find(Boolean);
  const province = (provinceAnyOf || []).find(Boolean);
  return city || province || `${prefix}_${index + 1}`;
}

function normalizeRatio(value) {
  let ratio = toNumber(value, 0);
  if (ratio > 1) ratio /= 100;
  return ratio;
}


function normalizeCalculationMode(value, fallback = 'floorStep') {
  const text = String(value ?? '').trim();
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

function sameRuleDateRange(a, b) {
  return toNumber(a.startSerial, 0) === toNumber(b.startSerial, 0) &&
    toNumber(a.endSerial, 999999) === toNumber(b.endSerial, 999999);
}

function sameRuleLocation(a, b) {
  const ap = joinList(a.provinceAnyOf || []);
  const ac = joinList(a.cityAnyOf || []);
  const bp = joinList(b.provinceAnyOf || []);
  const bc = joinList(b.cityAnyOf || []);
  return ap === bp && ac === bc && sameRuleDateRange(a, b);
}

function normalizeRulesForUi(rules) {
  const source = deepClone(rules || {});
  const normalized = {
    ...deepClone(DEFAULT_UI_RULES),
    ...source,
    specialRegions: {
      ...deepClone(DEFAULT_UI_RULES.specialRegions),
      ...(source.specialRegions || {})
    }
  };

  normalized.waybillFeeByDateSerial = (normalized.waybillFeeByDateSerial || []).map((rule, index) => {
    const start = toNumber(rule.startSerial !== undefined ? rule.startSerial : rule.fromSerial, 0);
    return {
      ...rule,
      key: rule.key || `面单费_${index + 1}`,
      fromSerial: start,
      startSerial: start,
      fee: toNumber(rule.fee, 0)
    };
  }).sort((a, b) => a.startSerial - b.startSerial);

  normalized.provinceFreightRules = (normalized.provinceFreightRules || []).map((rule) => ({
    ...rule,
    calculationMode: normalizeCalculationMode(rule.calculationMode, 'floorStep')
  }));
  normalized.districtSurchargeRules = normalized.districtSurchargeRules || [];
  normalized.districtShareRules = normalized.districtShareRules || [];
  normalized.tempFeeChangeRules = (normalized.tempFeeChangeRules || []).map((rule, index) => {
    const provinceAnyOf = rule.provinceAnyOf || [];
    const cityAnyOf = rule.cityAnyOf || [];
    const hasTempChange = rule.firstWeight !== null && rule.firstWeight !== undefined ||
      rule.firstFee !== null && rule.firstFee !== undefined ||
      rule.renewFee !== null && rule.renewFee !== undefined ||
      rule.waybillFee !== null && rule.waybillFee !== undefined ||
      rule.districtSurcharge !== null && rule.districtSurcharge !== undefined ||
      rule.calculationMode;

    if (hasTempChange && provinceAnyOf.length === 0 && cityAnyOf.length === 0) {
      provinceAnyOf.push('*');
    }

    return {
      ...rule,
      key: rule.key || `临时费用变动_${index + 1}`,
      provinceAnyOf,
      cityAnyOf,
      firstWeight: rule.firstWeight ?? null,
      firstFee: rule.firstFee ?? null,
      renewFee: rule.renewFee ?? null,
      waybillFee: rule.waybillFee ?? null,
      districtSurcharge: rule.districtSurcharge ?? null,
      startSerial: toNumber(rule.startSerial, 0),
      endSerial: toNumber(rule.endSerial, 999999),
      priority: toNumber(rule.priority, 100)
    };
  });
  normalized.volumeRules = normalized.volumeRules || [];

  // Keep the internal raw surcharge rules and the share rules synchronized for the new combined “超比例加收” editor.
  const overRatioRows = buildOverRatioRows(normalized);
  normalized.districtSurchargeRules = overRatioRows.map((rule, index) => ({
    key: rule.key || makeRuleKey('超比例加收', rule.provinceAnyOf, rule.cityAnyOf, index),
    provinceAnyOf: rule.provinceAnyOf || [],
    cityAnyOf: rule.cityAnyOf || [],
    fee: toNumber(rule.fee, 0),
    includedRatio: normalizeRatio(rule.includedRatio ?? rule.exemptRatio ?? 0),
    startSerial: rule.startSerial,
    endSerial: rule.endSerial
  }));
  normalized.districtShareRules = overRatioRows.map((rule, index) => ({
    key: rule.key || makeRuleKey('超比例加收', rule.provinceAnyOf, rule.cityAnyOf, index),
    provinceAnyOf: rule.provinceAnyOf || [],
    cityAnyOf: rule.cityAnyOf || [],
    includedRatio: normalizeRatio(rule.includedRatio ?? rule.exemptRatio ?? 0),
    exemptRatio: normalizeRatio(rule.includedRatio ?? rule.exemptRatio ?? 0),
    unitPrice: toNumber(rule.unitPrice ?? rule.fee, 0),
    startSerial: rule.startSerial,
    endSerial: rule.endSerial
  }));

  return normalized;
}

function buildOverRatioRows(rules) {
  const shares = rules.districtShareRules || [];
  const surcharges = rules.districtSurchargeRules || [];
  const rows = [];
  const usedSurchargeIndexes = new Set();

  shares.forEach((share, index) => {
    const matchedIndex = surcharges.findIndex((surcharge, surchargeIndex) => {
      if (usedSurchargeIndexes.has(surchargeIndex)) return false;
      if (share.key && surcharge.key && share.key === surcharge.key) return true;
      return sameRuleLocation(share, surcharge);
    });

    const matched = matchedIndex >= 0 ? surcharges[matchedIndex] : null;
    if (matchedIndex >= 0) usedSurchargeIndexes.add(matchedIndex);

    rows.push({
      key: share.key || matched?.key || makeRuleKey('超比例加收', share.provinceAnyOf, share.cityAnyOf, index),
      provinceAnyOf: share.provinceAnyOf || matched?.provinceAnyOf || [],
      cityAnyOf: share.cityAnyOf || matched?.cityAnyOf || [],
      fee: toNumber(matched?.fee ?? share.unitPrice, 0),
      unitPrice: toNumber(share.unitPrice ?? matched?.fee, 0),
      includedRatio: normalizeRatio(share.includedRatio ?? share.exemptRatio ?? matched?.includedRatio ?? 0),
      startSerial: share.startSerial ?? matched?.startSerial,
      endSerial: share.endSerial ?? matched?.endSerial
    });
  });

  surcharges.forEach((surcharge, index) => {
    if (usedSurchargeIndexes.has(index)) return;
    rows.push({
      key: surcharge.key || makeRuleKey('超比例加收', surcharge.provinceAnyOf, surcharge.cityAnyOf, rows.length),
      provinceAnyOf: surcharge.provinceAnyOf || [],
      cityAnyOf: surcharge.cityAnyOf || [],
      fee: toNumber(surcharge.fee, 0),
      unitPrice: toNumber(surcharge.unitPrice ?? surcharge.fee, 0),
      includedRatio: normalizeRatio(surcharge.includedRatio ?? surcharge.exemptRatio ?? 0),
      startSerial: surcharge.startSerial,
      endSerial: surcharge.endSerial
    });
  });

  return rows;
}

function loadSavedRules() {
  try {
    const raw = localStorage.getItem(RULES_STORAGE_KEY);
    return raw ? normalizeRulesForUi(JSON.parse(raw)) : null;
  } catch (_error) {
    return null;
  }
}

function saveRules(rules) {
  localStorage.setItem(RULES_STORAGE_KEY, JSON.stringify(rules));
}

async function chooseOne(inputId, title) {
  const files = await window.ztoApp.openExcel({ title });
  if (files && files[0]) $(inputId).value = files[0];
}

async function chooseMany(inputId, title) {
  const files = await window.ztoApp.openExcel({ title, multiSelections: true });
  if (!files || files.length === 0) return;

  const input = $(inputId);
  input.dataset.files = JSON.stringify(files);
  input.value = files.map(baseName).join('；');
}

function getOwnRecordFiles() {
  const input = $('ownFiles');
  try {
    const files = JSON.parse(input.dataset.files || '[]');
    if (Array.isArray(files) && files.length > 0) return files;
  } catch (_error) {}

  const value = input.value.trim();
  if (!value) throw new Error('请先选择：旺店通物流单');
  return value.split(/[|；;]/).map((item) => item.trim()).filter(Boolean);
}

function setStatus(message, type = '') {
  const status = $('status');
  status.textContent = message;
  status.className = `status ${type}`.trim();
}

function setProgress(percent = 0, visible = true) {
  const wrap = $('progressWrap');
  const fill = $('progressFill');
  const label = $('progressLabel');
  const safePercent = Math.max(0, Math.min(100, Number(percent) || 0));

  wrap.classList.toggle('hidden', !visible);
  fill.style.width = `${safePercent}%`;
  label.textContent = `${Math.round(safePercent)}%`;
}

function requireValue(inputId, label) {
  const value = $(inputId).value.trim();
  if (!value) throw new Error(`请先选择：${label}`);
  return value;
}

function ruleCounts(rules) {
  return {
    '标准重量价格': (rules.provinceFreightRules || []).length,
    '面单费': (rules.waybillFeeByDateSerial || []).length,
    '超比例加收': buildOverRatioRows(rules || {}).length,
    '临时费用变动': (rules.tempFeeChangeRules || []).length,
    '体积重计算': (rules.volumeRules || []).length
  };
}

function renderRulesSummary(rules) {
  const counts = ruleCounts(rules);
  const source = rules.__sourceFileName ? `来源：${escapeHtml(rules.__sourceFileName)}` : '来源：本机保存 / 默认配置';
  const warningHtml = (rules.__warnings || []).length
    ? `<div class="rule-warnings">${rules.__warnings.map((item) => `<div>⚠️ ${escapeHtml(item)}</div>`).join('')}</div>`
    : '';

  $('rulesSummary').innerHTML = `
    <div class="summary-header"><strong>当前规则</strong><span>${source}</span></div>
    <div class="summary-pills">
      ${Object.entries(counts).map(([name, count]) => `<span>${name}：<strong>${count}</strong></span>`).join('')}
    </div>
    ${warningHtml}
  `;
}

function showRuleDiff(before, after, title = '规则变化') {
  const beforeCounts = ruleCounts(before || {});
  const afterCounts = ruleCounts(after || {});
  const rows = Object.keys(afterCounts).map((name) => {
    const oldCount = beforeCounts[name] || 0;
    const newCount = afterCounts[name] || 0;
    const changed = oldCount !== newCount;
    return `<span class="${changed ? 'changed' : ''}">${name}：${oldCount} → ${newCount}</span>`;
  });

  const box = $('ruleChangeSummary');
  box.classList.remove('hidden');
  box.innerHTML = `<strong>${escapeHtml(title)}</strong><div class="summary-pills">${rows.join('')}</div>`;
}

function makeInput(field, value, attrs = '') {
  return `<input data-field="${field}" value="${escapeHtml(value)}" ${attrs} />`;
}

function renderWaybillRules(rules) {
  $('waybillRulesBody').innerHTML = (rules || []).map((rule) => `
    <div class="rule-row rule-row-waybill" data-rule-type="waybill">
      ${makeInput('startDate', serialToDateInput(rule.startSerial ?? rule.fromSerial), 'type="date"')}
      ${makeInput('fee', rule.fee, 'type="number" step="0.01"')}
      <button type="button" class="rule-delete">×</button>
    </div>
  `).join('') || '<div class="empty-rule-note">暂未配置面单费。</div>';
}

function renderProvinceFreightRules(rules) {
  $('provinceFreightRulesBody').innerHTML = (rules || []).map((rule) => `
    <div class="rule-row rule-row-freight" data-rule-type="freight">
      ${makeInput('province', joinList(rule.provinceAnyOf))}
      ${makeInput('city', joinList(rule.cityAnyOf))}
      ${makeInput('firstWeight', rule.firstWeight ?? '', 'type="number" step="0.01"')}
      ${makeInput('firstFee', rule.firstFee ?? '', 'type="number" step="0.01"')}
      ${makeInput('renewFee', rule.renewFee ?? '', 'type="number" step="0.01"')}
      <select data-field="calculationMode">
        <option value="floorStep" ${normalizeCalculationMode(rule.calculationMode, 'floorStep') === 'floorStep' ? 'selected' : ''}>向下取整</option>
        <option value="actualWeightTimesRate" ${normalizeCalculationMode(rule.calculationMode, 'floorStep') === 'actualWeightTimesRate' ? 'selected' : ''}>实际重量</option>
        <option value="ceilExtra" ${normalizeCalculationMode(rule.calculationMode, 'floorStep') === 'ceilExtra' ? 'selected' : ''}>超首重进位</option>
      </select>
      <button type="button" class="rule-delete">×</button>
    </div>
  `).join('') || '<div class="empty-rule-note">暂未配置。普通地区会继续使用快递公司账单 Sheet2 的续重价格。</div>';
}

function renderOverRatioRules(rules) {
  const rows = buildOverRatioRows(rules || {});
  $('overRatioRulesBody').innerHTML = rows.map((rule) => `
    <div class="rule-row rule-row-overratio" data-rule-type="overratio">
      ${makeInput('province', joinList(rule.provinceAnyOf))}
      ${makeInput('city', joinList(rule.cityAnyOf))}
      ${makeInput('startDate', serialToDateInput(rule.startSerial), 'type="date"')}
      ${makeInput('endDate', serialToDateInput(rule.endSerial), 'type="date"')}
      ${makeInput('fee', rule.fee ?? rule.unitPrice ?? '', 'type="number" step="0.01"')}
      ${makeInput('includedRatioPct', Math.round(normalizeRatio(rule.includedRatio ?? rule.exemptRatio) * 10000) / 100, 'type="number" step="0.01"')}
      <button type="button" class="rule-delete">×</button>
    </div>
  `).join('') || '<div class="empty-rule-note">暂未配置超比例加收。</div>';
}

function renderTempRules(rules) {
  $('tempFeeRulesBody').innerHTML = (rules || []).map((rule) => `
    <div class="rule-row rule-row-temp" data-rule-type="temp">
      ${makeInput('province', joinRuleLocationList(rule.provinceAnyOf, (rule.cityAnyOf || []).length === 0))}
      ${makeInput('city', joinList(rule.cityAnyOf))}
      ${makeInput('startDate', serialToDateInput(rule.startSerial), 'type="date"')}
      ${makeInput('endDate', serialToDateInput(rule.endSerial), 'type="date"')}
      ${makeInput('firstWeight', rule.firstWeight ?? '', 'type="number" step="0.01"')}
      ${makeInput('firstFee', rule.firstFee ?? '', 'type="number" step="0.01"')}
      ${makeInput('renewFee', rule.renewFee ?? '', 'type="number" step="0.01"')}
      ${makeInput('districtSurcharge', rule.districtSurcharge ?? '', 'type="number" step="0.01"')}
      <button type="button" class="rule-delete">×</button>
    </div>
  `).join('') || '<div class="empty-rule-note">暂未配置临时费用变动。</div>';
}

function renderVolumeRules(rules) {
  $('volumeRulesBody').innerHTML = (rules || []).map((rule) => `
    <div class="rule-row rule-row-volume" data-rule-type="volume">
      ${makeInput('province', joinList(rule.provinceAnyOf))}
      ${makeInput('divisor', rule.divisor, 'type="number" step="1"')}
      <button type="button" class="rule-delete">×</button>
    </div>
  `).join('') || '<div class="empty-rule-note">暂未配置体积重规则。</div>';
}

function renderRulesUI() {
  loadedRules = normalizeRulesForUi(loadedRules);
  renderRulesSummary(loadedRules);
  renderProvinceFreightRules(loadedRules.provinceFreightRules);
  renderWaybillRules(loadedRules.waybillFeeByDateSerial);
  renderOverRatioRules(loadedRules);
  renderTempRules(loadedRules.tempFeeChangeRules);
  renderVolumeRules(loadedRules.volumeRules);
}

function collectRulesFromUI() {
  const rules = normalizeRulesForUi(loadedRules);

  rules.provinceFreightRules = Array.from($('provinceFreightRulesBody').querySelectorAll('[data-rule-type="freight"]')).map((row, index) => ({
    key: row.querySelector('[data-field="key"]')?.value || `标准重量价格_${index + 1}`,
    provinceAnyOf: splitTextList(row.querySelector('[data-field="province"]').value),
    cityAnyOf: splitTextList(row.querySelector('[data-field="city"]').value),
    firstWeight: toNumber(row.querySelector('[data-field="firstWeight"]').value, 0),
    firstFee: toNumber(row.querySelector('[data-field="firstFee"]').value, 0),
    renewFee: toNumber(row.querySelector('[data-field="renewFee"]').value, 0),
    calculationMode: normalizeCalculationMode(row.querySelector('[data-field="calculationMode"]').value, 'floorStep')
  })).filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.renewFee || rule.firstFee || rule.firstWeight);

  rules.waybillFeeByDateSerial = Array.from($('waybillRulesBody').querySelectorAll('[data-rule-type="waybill"]')).map((row, index) => {
    const startSerial = dateInputToSerial(row.querySelector('[data-field="startDate"]').value, 0);
    return {
      key: `面单费_${index + 1}`,
      fromSerial: startSerial,
      startSerial,
      fee: toNumber(row.querySelector('[data-field="fee"]').value, 0)
    };
  }).filter((rule) => rule.startSerial || rule.fee).sort((a, b) => a.startSerial - b.startSerial);

  const overRatioRows = Array.from($('overRatioRulesBody').querySelectorAll('[data-rule-type="overratio"]')).map((row, index) => {
    const provinceAnyOf = splitTextList(row.querySelector('[data-field="province"]').value);
    const cityAnyOf = splitTextList(row.querySelector('[data-field="city"]').value);
    const startSerial = dateInputToSerial(row.querySelector('[data-field="startDate"]')?.value, 0);
    const endSerial = dateInputToSerial(row.querySelector('[data-field="endDate"]')?.value, 999999);
    const fee = toNumber(row.querySelector('[data-field="fee"]').value, 0);
    const includedRatio = toNumber(row.querySelector('[data-field="includedRatioPct"]').value, 0) / 100;
    const key = makeRuleKey('超比例加收', provinceAnyOf, cityAnyOf, index);

    return { key, provinceAnyOf, cityAnyOf, startSerial, endSerial, fee, unitPrice: fee, includedRatio, exemptRatio: includedRatio };
  }).filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.fee || rule.includedRatio);

  rules.districtSurchargeRules = overRatioRows.map((rule) => ({
    key: rule.key,
    provinceAnyOf: rule.provinceAnyOf,
    cityAnyOf: rule.cityAnyOf,
    fee: rule.fee,
    includedRatio: rule.includedRatio,
    startSerial: rule.startSerial,
    endSerial: rule.endSerial
  }));

  rules.districtShareRules = overRatioRows.map((rule) => ({
    key: rule.key,
    provinceAnyOf: rule.provinceAnyOf,
    cityAnyOf: rule.cityAnyOf,
    includedRatio: rule.includedRatio,
    exemptRatio: rule.includedRatio,
    unitPrice: rule.fee,
    startSerial: rule.startSerial,
    endSerial: rule.endSerial
  }));

  rules.tempFeeChangeRules = Array.from($('tempFeeRulesBody').querySelectorAll('[data-rule-type="temp"]')).map((row, index) => {
    const provinceAnyOf = splitTextList(row.querySelector('[data-field="province"]').value);
    const cityAnyOf = splitTextList(row.querySelector('[data-field="city"]').value);
    const startSerial = dateInputToSerial(row.querySelector('[data-field="startDate"]').value, 0);
    const endSerial = dateInputToSerial(row.querySelector('[data-field="endDate"]').value, 999999);

    return {
      key: makeRuleKey('临时费用变动', provinceAnyOf, cityAnyOf, index),
      provinceAnyOf,
      cityAnyOf,
      startSerial,
      endSerial,
      firstWeight: row.querySelector('[data-field="firstWeight"]').value === '' ? null : toNumber(row.querySelector('[data-field="firstWeight"]').value, null),
      firstFee: row.querySelector('[data-field="firstFee"]').value === '' ? null : toNumber(row.querySelector('[data-field="firstFee"]').value, null),
      renewFee: row.querySelector('[data-field="renewFee"]').value === '' ? null : toNumber(row.querySelector('[data-field="renewFee"]').value, null),
      districtSurcharge: row.querySelector('[data-field="districtSurcharge"]').value === '' ? null : toNumber(row.querySelector('[data-field="districtSurcharge"]').value, null),
      priority: 100
    };
  }).filter((rule) => rule.provinceAnyOf.length || rule.cityAnyOf.length || rule.startSerial || rule.endSerial < 999999 || rule.firstWeight !== null || rule.firstFee !== null || rule.renewFee !== null || rule.districtSurcharge !== null);

  rules.volumeRules = Array.from($('volumeRulesBody').querySelectorAll('[data-rule-type="volume"]')).map((row, index) => {
    const provinceAnyOf = splitTextList(row.querySelector('[data-field="province"]').value);
    return {
      key: makeRuleKey('体积重', provinceAnyOf, [], index),
      provinceAnyOf,
      any: provinceAnyOf.includes('*') || provinceAnyOf.length === 0,
      divisor: toNumber(row.querySelector('[data-field="divisor"]').value, 7000)
    };
  }).filter((rule) => rule.divisor);

  rules.__savedAt = new Date().toISOString();
  return normalizeRulesForUi(rules);
}

function updatePreviewFromForm() {
  clearTimeout(rulePreviewTimer);
  rulePreviewTimer = setTimeout(() => {
    try {
      const draftRules = collectRulesFromUI();
      renderRulesSummary(draftRules);
    } catch (_error) {
      // Ignore while the user is midway through typing.
    }
  }, 120);
}

function addRule(type) {
  loadedRules = collectRulesFromUI();

  if (type === 'freight') {
    loadedRules.provinceFreightRules.push({
      key: `标准重量价格_${loadedRules.provinceFreightRules.length + 1}`,
      provinceAnyOf: ['*'],
      cityAnyOf: [],
      firstWeight: 3,
      firstFee: 0,
      renewFee: 1.8,
      calculationMode: 'floorStep'
    });
  }

  if (type === 'waybill') {
    loadedRules.waybillFeeByDateSerial.push({
      key: `面单费_${loadedRules.waybillFeeByDateSerial.length + 1}`,
      startSerial: 0,
      fromSerial: 0,
      fee: 0
    });
  }

  if (type === 'overratio') {
    loadedRules.districtSurchargeRules.push({ key: '', provinceAnyOf: [], cityAnyOf: [], fee: 0, includedRatio: 0, startSerial: 0, endSerial: 999999 });
    loadedRules.districtShareRules.push({ key: '', provinceAnyOf: [], cityAnyOf: [], includedRatio: 0, unitPrice: 0, startSerial: 0, endSerial: 999999 });
  }

  if (type === 'temp') {
    loadedRules.tempFeeChangeRules.push({
      key: `临时费用变动_${loadedRules.tempFeeChangeRules.length + 1}`,
      provinceAnyOf: ['*'],
      cityAnyOf: [],
      startSerial: 0,
      endSerial: 999999,
      firstWeight: null,
      firstFee: null,
      renewFee: null,
      districtSurcharge: null,
      priority: 100
    });
  }

  if (type === 'volume') {
    loadedRules.volumeRules.push({ key: '体积重', provinceAnyOf: ['*'], any: true, divisor: 7000 });
  }

  renderRulesUI();
}

function renderResult(result) {
  const labels = [
    ['输出文件', result.outputFile],
    ['处理日志', result.logFile || ''],
    ['快递账单行数', result.billingRows],
    ['旺店通中通行数', result.ownZtoRows],
    ['匹配到的运单数', result.matchedRows],
    ['快递账单未匹配', result.unmatchedBillRows],
    ['我方未出账单', result.unmatchedOwnRows ?? 0],
    ['差额不为 0 的行数', result.nonZeroDiffCount],
    ['快递公司总计', result.companyTotalSum],
    ['我方合计', result.ourTotalSum],
    ['总差额', result.differenceSum]
  ];

  $('resultGrid').innerHTML = labels.map(([label, value]) => `
    <div class="result-item">
      <span>${escapeHtml(label)}</span>
      <strong>${escapeHtml(value)}</strong>
    </div>
  `).join('');
  $('resultCard').classList.remove('hidden');
}

window.ztoApp.onProgress((progress) => {
  if (!progress) return;
  setProgress(progress.percent, true);
  if (progress.message) setStatus(progress.message);
});

$('chooseBilling').addEventListener('click', () => chooseOne('billingFile', '选择快递公司账单'));
$('chooseOwnFiles').addEventListener('click', () => chooseMany('ownFiles', '选择旺店通物流单（可多选）'));
$('chooseOutput').addEventListener('click', async () => {
  const file = await window.ztoApp.saveExcel();
  if (file) $('outputFile').value = file;
});

$('chooseRules').addEventListener('click', async () => {
  const files = await window.ztoApp.openExcel({ title: '选择运费规则表' });
  if (!files || !files[0]) return;

  const before = deepClone(loadedRules);
  $('rulesFile').value = files[0];
  setStatus(`正在读取运费规则表：${baseName(files[0])}`);

  try {
    const importedRules = await window.ztoApp.loadRulesExcel(files[0]);
    loadedRules = normalizeRulesForUi(importedRules);
    renderRulesUI();
    showRuleDiff(before, loadedRules, '规则变化');
    const warnings = (loadedRules.__warnings || []).length ? `；有 ${loadedRules.__warnings.length} 条提醒，请看规则摘要` : '';
    setStatus(`运费规则表读取成功${warnings}。确认无误后点击“保存规则配置”。`, warnings ? 'error' : 'success');
  } catch (error) {
    setStatus(`运费规则表读取失败：${error.message || String(error)}`, 'error');
  }
});

$('saveRulesConfig').addEventListener('click', () => {
  try {
    const before = deepClone(loadedRules);
    loadedRules = collectRulesFromUI();
    saveRules(loadedRules);
    renderRulesUI();
    showRuleDiff(before, loadedRules, '已保存手动修改');
    setStatus('规则配置已保存到本机；后续对账会优先使用这份规则。', 'success');
  } catch (error) {
    setStatus(`保存规则失败：${error.message || String(error)}`, 'error');
  }
});

$('resetRulesConfig').addEventListener('click', () => {
  const before = deepClone(loadedRules);
  localStorage.removeItem(RULES_STORAGE_KEY);
  loadedRules = deepClone(DEFAULT_UI_RULES);
  renderRulesUI();
  showRuleDiff(before, loadedRules, '已恢复默认规则');
  setStatus('已恢复默认规则。', 'success');
});

$('addProvinceFreightRule').addEventListener('click', () => addRule('freight'));
$('addWaybillRule').addEventListener('click', () => addRule('waybill'));
$('addOverRatioRule').addEventListener('click', () => addRule('overratio'));
$('addTempRule').addEventListener('click', () => addRule('temp'));
$('addVolumeRule').addEventListener('click', () => addRule('volume'));

document.addEventListener('click', (event) => {
  const deleteButton = event.target.closest('.rule-delete');
  if (!deleteButton) return;
  deleteButton.closest('.rule-row').remove();
  updatePreviewFromForm();
});

['provinceFreightRulesBody', 'waybillRulesBody', 'overRatioRulesBody', 'tempFeeRulesBody', 'volumeRulesBody'].forEach((id) => {
  const el = $(id);
  el.addEventListener('input', updatePreviewFromForm);
  el.addEventListener('change', updatePreviewFromForm);
});

$('runButton').addEventListener('click', async () => {
  try {
    loadedRules = collectRulesFromUI();

    const payload = {
      billingFile: requireValue('billingFile', '快递公司账单'),
      ownRecordFiles: getOwnRecordFiles(),
      outputFile: requireValue('outputFile', '输出文件'),
      rules: loadedRules,
      sampleLimit: $('sampleMode') && $('sampleMode').checked ? 5000 : 0
    };

    $('runButton').disabled = true;
    $('resultCard').classList.add('hidden');
    setProgress(0, true);
    setStatus(payload.sampleLimit ? '快速测试模式已开始：只处理前 5000 行。' : '完整任务已开始：v5 会流式写入 Excel，处理大文件时请不要关闭窗口。');

    const result = await window.ztoApp.runReconciliation(payload);
    renderResult(result);
    setProgress(100, true);
    setStatus(`生成成功：${result.outputFile}`, 'success');
  } catch (error) {
    setStatus((error.message || String(error)) + '。如果输出路径旁边出现 _process_log.txt，请把日志最后几行发给我。', 'error');
  } finally {
    $('runButton').disabled = false;
  }
});

renderRulesUI();
