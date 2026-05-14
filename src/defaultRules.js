module.exports = {
  // 江浙沪皖：体积重 = 长*宽*高/10000；其他地区：长*宽*高/7000
  volumeDivisor10000Provinces: ["浙江省", "江苏省", "上海", "上海市", "安徽省"],

  // 新规则表 / 页面手动规则会写入这里。为空时，普通地区续重价继续从快递公司账单 Sheet2 读取。
  provinceFreightRules: [],

  // 面单费：按账单日期做近似匹配，取 <= 账单日期的最后一条规则。
  // 如果页面或规则表传入 endSerial，则会按 startSerial/endSerial 的时间段精确匹配。
  waybillFeeByDateSerial: [
    { fromSerial: 45714, fee: 1.70 },
    { fromSerial: 45726, fee: 1.65 },
    { fromSerial: 45740, fee: 1.60 },
    { fromSerial: 45753, fee: 1.55 },
    { fromSerial: 45763, fee: 1.50 },
    { fromSerial: 45783, fee: 1.45 },
    { fromSerial: 45811, fee: 1.40 },
    { fromSerial: 45835, fee: 1.45 },
    { fromSerial: 45870, fee: 1.50 },
    { fromSerial: 45889, fee: 1.55 },
    { fromSerial: 45901, fee: 1.65 },
    { fromSerial: 45924, fee: 1.70 },
    { fromSerial: 45951, fee: 1.75 },
    { fromSerial: 46057, fee: 1.80 },
    { fromSerial: 46085, fee: 1.75 },
    { fromSerial: 46097, fee: 1.70 },
    { fromSerial: 46111, fee: 1.65 },
    { fromSerial: 46134, fee: 1.68 },
    { fromSerial: 46142, fee: 1.65 }
  ],

  // 地区加收：用于“地区加收 / 合计”列。
  districtSurchargeRules: [
    { key: "北京上海", provinceAnyOf: ["北京", "北京市", "上海", "上海市"], cityAnyOf: [], fee: 1.00 },
    { key: "深圳市", provinceAnyOf: [], cityAnyOf: ["深圳市"], fee: 0.60 },
    { key: "甘宁青内海", provinceAnyOf: ["甘肃省", "宁夏回族自治区", "青海省", "内蒙古自治区", "海南省"], cityAnyOf: [], fee: 0.50 }
  ],

  // 地区加收分摊：
  // 全国总票数 = 快递公司账单总行数
  // 当地票数 = 命中该规则的票数
  // 包比例票数 = 全国总票数 * includedRatio
  // 超比例票数 = max(当地票数 - 包比例票数, 0)
  // 地区加收分摊 = 超比例票数 * unitPrice / 当地票数
  districtShareRules: [
    { key: "北京上海", provinceAnyOf: ["北京", "北京市", "上海", "上海市"], cityAnyOf: [], includedRatio: 0.00, unitPrice: 1.00 },
    { key: "深圳市", provinceAnyOf: [], cityAnyOf: ["深圳市"], includedRatio: 0.02, unitPrice: 0.60 },
    { key: "甘宁青内海", provinceAnyOf: ["甘肃省", "宁夏回族自治区", "青海省", "内蒙古自治区", "海南省"], cityAnyOf: [], includedRatio: 0.06, unitPrice: 0.50 }
  ],

  tempFeeChangeRules: [],

  volumeRules: [
    { key: "江浙沪皖", provinceAnyOf: ["浙江省", "江苏省", "上海", "上海市", "安徽省"], divisor: 10000 },
    { key: "其他地区", provinceAnyOf: ["*"], any: true, divisor: 7000 }
  ],

  specialRegions: {
    xinjiangTibetProvinces: ["新疆维吾尔自治区", "新疆", "西藏自治区", "西藏"],
    xinjiangTibetRenewRate: 12,
    // 新疆 / 西藏按“实际重量”：费用 = 计算重量 × 续重费用，不向下取整。
    // 如需旧规则，可改回 "floorStep"。
    xinjiangTibetMode: "actualWeightTimesRate",
    hongKongTaiwanProvinces: ["香港特别行政区", "香港", "台湾", "台湾省"],
    hongKongTaiwanFirstWeight: 1,
    hongKongTaiwanFirstFee: 18,
    hongKongTaiwanRenewRate: 18,
    mainlandFirstWeight: 3,
    mainlandFirstFee: 0
  }
};
