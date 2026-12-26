(function (global) {
  "use strict";

  const WIND_BEAUFORT = [
    { level: 0, min: 0, max: 0.2, name: "无风" },
    { level: 1, min: 0.3, max: 1.5, name: "软风" },
    { level: 2, min: 1.6, max: 3.3, name: "轻风" },
    { level: 3, min: 3.4, max: 5.4, name: "微风" },
    { level: 4, min: 5.5, max: 7.9, name: "和风" },
    { level: 5, min: 8.0, max: 10.7, name: "清劲风" },
    { level: 6, min: 10.8, max: 13.8, name: "强风" },
    { level: 7, min: 13.9, max: 17.1, name: "疾风" },
    { level: 8, min: 17.2, max: 20.7, name: "大风" },
    { level: 9, min: 20.8, max: 24.4, name: "烈风" },
    { level: 10, min: 24.5, max: 28.4, name: "狂风" },
    { level: 11, min: 28.5, max: 32.6, name: "暴风" },
    { level: 12, min: 32.7, max: Infinity, name: "飓风" }
  ];

  const GASES = [
    { key: "nh3", name: "氨（NH₃）", mw: 17.03, lel: 15.0 },
    { key: "ch4", name: "甲烷（CH₄）", mw: 16.04, lel: 5.0 },
    { key: "co", name: "一氧化碳（CO）", mw: 28.01, lel: 12.5 },
    { key: "h2s", name: "硫化氢（H₂S）", mw: 34.08, lel: 4.3 },
    { key: "o2", name: "氧气（O₂）", mw: 32.0, lel: null },
    { key: "co2", name: "二氧化碳（CO₂）", mw: 44.01, lel: null },
    { key: "so2", name: "二氧化硫（SO₂）", mw: 64.07, lel: null },
    { key: "c6h6", name: "苯（C₆H₆）", mw: 78.11, lel: 1.2 },
    { key: "ch2o", name: "甲醛（CH₂O）", mw: 30.03, lel: 7.0 },
    { key: "cl2", name: "氯气（Cl₂）", mw: 70.9, lel: null },
    { key: "hcl", name: "氯化氢（HCl）", mw: 36.46, lel: null },
    { key: "no2", name: "二氧化氮（NO₂）", mw: 46.01, lel: null },
    { key: "c2h5oh", name: "乙醇（C₂H₅OH）", mw: 46.07, lel: 3.3 },
    { key: "c3h6o", name: "丙酮（C₃H₆O）", mw: 58.08, lel: 2.5 },
    { key: "h2", name: "氢气（H₂）", mw: 2.02, lel: 4.0 },
    { key: "c3h8", name: "丙烷（C₃H₈）", mw: 44.1, lel: 2.1 },
    { key: "custom", name: "自定义气体", mw: null, lel: null }
  ];

  const LINEAR = {
    pressure: {
      base: "Pa",
      units: [
        { key: "mpa", label: "MPa（兆帕）", factor: 1000000 },
        { key: "kpa", label: "kPa（千帕）", factor: 1000 },
        { key: "pa", label: "Pa（帕）", factor: 1 },
        { key: "bar", label: "bar（巴）", factor: 100000 },
        { key: "mbar", label: "mbar（毫巴）", factor: 100 },
        { key: "psi", label: "psi（磅/平方英寸）", factor: 6894.757293168 },
        { key: "atm", label: "atm（标准大气压）", factor: 101325 },
        { key: "mmhg", label: "mmHg（毫米汞柱）", factor: 133.322387415 },
        { key: "mmh2o", label: "mmH₂O（毫米水柱）", factor: 9.80665 },
        { key: "kgfcm2", label: "kgf/cm²（公斤力/平方厘米）", factor: 98066.5 }
      ]
    },
    windspeed: {
      base: "m/s",
      units: [
        { key: "ms", label: "m/s（米/秒）", factor: 1 },
        { key: "kmh", label: "km/h（公里/小时）", factor: 1 / 3.6 },
        { key: "mph", label: "mph（英里/小时）", factor: 0.44704 },
        { key: "kn", label: "kn（节）", factor: 0.5144444444444445 },
        { key: "fts", label: "ft/s（英尺/秒）", factor: 0.3048 }
      ]
    },
    length: {
      base: "m",
      units: [
        { key: "mm", label: "mm（毫米）", factor: 0.001 },
        { key: "cm", label: "cm（厘米）", factor: 0.01 },
        { key: "m", label: "m（米）", factor: 1 },
        { key: "km", label: "km（千米）", factor: 1000 },
        { key: "in", label: "in（英寸）", factor: 0.0254 },
        { key: "ft", label: "ft（英尺）", factor: 0.3048 },
        { key: "yd", label: "yd（码）", factor: 0.9144 },
        { key: "mi", label: "mi（英里）", factor: 1609.344 }
      ]
    },
    area: {
      base: "m²",
      units: [
        { key: "mm2", label: "mm²（平方毫米）", factor: 0.000001 },
        { key: "cm2", label: "cm²（平方厘米）", factor: 0.0001 },
        { key: "m2", label: "m²（平方米）", factor: 1 },
        { key: "km2", label: "km²（平方千米）", factor: 1000000 },
        { key: "ha", label: "ha（公顷）", factor: 10000 },
        { key: "mu", label: "亩", factor: 666.6666666667 },
        { key: "ft2", label: "ft²（平方英尺）", factor: 0.09290304 },
        { key: "in2", label: "in²（平方英寸）", factor: 0.00064516 }
      ]
    },
    volume: {
      base: "L",
      units: [
        { key: "ml", label: "mL（毫升）", factor: 0.001 },
        { key: "l", label: "L（升）", factor: 1 },
        { key: "m3", label: "m³（立方米）", factor: 1000 },
        { key: "cm3", label: "cm³（立方厘米）", factor: 0.001 },
        { key: "gal", label: "gal（美制加仑）", factor: 3.785411784 },
        { key: "ft3", label: "ft³（立方英尺）", factor: 28.316846592 },
        { key: "bbl", label: "bbl（美制石油桶）", factor: 158.987294928 }
      ]
    },
    mass: {
      base: "kg",
      units: [
        { key: "mg", label: "mg（毫克）", factor: 0.000001 },
        { key: "g", label: "g（克）", factor: 0.001 },
        { key: "kg", label: "kg（千克）", factor: 1 },
        { key: "t", label: "t（吨）", factor: 1000 },
        { key: "lb", label: "lb（磅）", factor: 0.45359237 },
        { key: "oz", label: "oz（盎司）", factor: 0.028349523125 },
        { key: "jin", label: "斤", factor: 0.5 }
      ]
    },
    flow: {
      base: "m³/h",
      units: [
        { key: "m3h", label: "m³/h（立方米/小时）", factor: 1 },
        { key: "m3min", label: "m³/min（立方米/分钟）", factor: 60 },
        { key: "m3s", label: "m³/s（立方米/秒）", factor: 3600 },
        { key: "lmin", label: "L/min（升/分钟）", factor: 0.06 },
        { key: "ls", label: "L/s（升/秒）", factor: 3.6 },
        { key: "lh", label: "L/h（升/小时）", factor: 0.001 },
        { key: "cfm", label: "CFM（ft³/min）", factor: 1.69901082 },
        { key: "gpm", label: "GPM（美制加仑/分钟）", factor: 0.22712470704 }
      ]
    }
  };

  const CATEGORIES = [
    { key: "temperature", name: "温度", desc: "℃ · ℉ · K", defaultUnit: "c", defaultInput: 25, note: "K = ℃ + 273.15；℉ = ℃ × 9/5 + 32" },
    { key: "pressure", name: "压力", desc: "MPa · kPa · bar · psi", defaultUnit: "mpa", defaultInput: 0.1, note: "1 MPa = 10 bar = 1000 kPa；1 bar ≈ 14.5 psi；1 atm = 101.325 kPa" },
    { key: "concentration", name: "浓度", desc: "ppm · mg/m³ · % · %LEL" },
    { key: "windspeed", name: "风速", desc: "m/s · km/h · 蒲福风级", defaultUnit: "ms", defaultInput: 8, note: "五级风（8.0–10.7 m/s）及以上大风禁止室外高处作业（SOP-WH-08）" },
    { key: "length", name: "长度", desc: "mm · m · inch · ft", defaultUnit: "m", defaultInput: 1, note: "" },
    { key: "area", name: "面积", desc: "m² · 公顷 · 亩 · ft²", defaultUnit: "m2", defaultInput: 1, note: "1 公顷 = 15 亩 = 10000 m²" },
    { key: "volume", name: "体积", desc: "L · m³ · gal · ft³", defaultUnit: "l", defaultInput: 1, note: "1 m³ = 1000 L；1 美制加仑 ≈ 3.785 L" },
    { key: "mass", name: "质量", desc: "kg · t · lb · 斤", defaultUnit: "kg", defaultInput: 1, note: "1 t = 1000 kg；1 kg ≈ 2.205 lb；1 斤 = 0.5 kg" },
    { key: "flow", name: "流量", desc: "m³/h · L/min · CFM", defaultUnit: "m3h", defaultInput: 1, note: "1 m³/h ≈ 16.67 L/min；1 CFM ≈ 1.699 m³/h" }
  ];

  function formatNumber(n, sig) {
    if (n == null || n === "") return "—";
    const v = Number(n);
    if (!isFinite(v)) return "—";
    if (v === 0) return "0";
    const abs = Math.abs(v);
    const digits = sig || 7;
    if (abs >= 1e12 || abs < 1e-7) return v.toExponential(5).replace(/\.?0+e/, "e");
    let s = Number(v.toPrecision(digits)).toString();
    if (s.includes("e")) return v.toExponential(5).replace(/\.?0+e/, "e");
    return s;
  }

  function convertTemperature(value, fromKey, toKey) {
    const v = Number(value);
    if (!isFinite(v)) return NaN;
    let c;
    if (fromKey === "c") c = v;
    else if (fromKey === "f") c = (v - 32) * 5 / 9;
    else if (fromKey === "k") c = v - 273.15;
    else return NaN;
    if (toKey === "c") return c;
    if (toKey === "f") return c * 9 / 5 + 32;
    if (toKey === "k") return c + 273.15;
    return NaN;
  }

  const TEMP_UNITS = [
    { key: "c", label: "℃（摄氏度）" },
    { key: "f", label: "℉（华氏度）" },
    { key: "k", label: "K（开尔文）" }
  ];

  function getUnits(categoryKey) {
    if (categoryKey === "temperature") return TEMP_UNITS;
    const cat = LINEAR[categoryKey];
    return cat ? cat.units : [];
  }

  function convertValue(categoryKey, value, fromKey, toKey) {
    const v = Number(value);
    if (!isFinite(v)) return NaN;
    if (categoryKey === "temperature") return convertTemperature(v, fromKey, toKey);
    const cat = LINEAR[categoryKey];
    if (!cat) return NaN;
    const from = cat.units.find((u) => u.key === fromKey);
    const to = cat.units.find((u) => u.key === toKey);
    if (!from || !to) return NaN;
    return (v * from.factor) / to.factor;
  }

  function beaufort(ms) {
    const v = Number(ms);
    if (!isFinite(v) || v < 0) return WIND_BEAUFORT[0];
    for (const b of WIND_BEAUFORT) {
      if (v <= b.max + 1e-9) return b;
    }
    return WIND_BEAUFORT[WIND_BEAUFORT.length - 1];
  }

  function convertProportion(value, unit) {
    const v = Number(value);
    if (!isFinite(v) || v < 0) return null;
    let ratio;
    if (unit === "percent") ratio = v / 100;
    else if (unit === "ppm") ratio = v / 1e6;
    else if (unit === "ppb") ratio = v / 1e9;
    else if (unit === "ratio") ratio = v;
    else return null;
    return {
      ratio: ratio,
      percent: ratio * 100,
      ppm: ratio * 1e6,
      ppb: ratio * 1e9
    };
  }

  function molarVolume(tempC, pressureKPa) {
    const t = Number(tempC);
    const p = Number(pressureKPa);
    if (!isFinite(t) || !isFinite(p) || p <= 0) return NaN;
    return 22.414 * ((t + 273.15) / 273.15) * (101.325 / p);
  }

  function convertMassConcentration(value, unit, mw, tempC, pressureKPa) {
    const v = Number(value);
    const weight = Number(mw);
    const vm = molarVolume(tempC, pressureKPa);
    if (!isFinite(v) || v < 0 || !isFinite(weight) || weight <= 0 || !isFinite(vm)) return null;
    let ppm;
    if (unit === "ppm") ppm = v;
    else if (unit === "ppb") ppm = v / 1000;
    else if (unit === "mgm3") ppm = v * vm / weight;
    else if (unit === "ugm3") ppm = (v / 1000) * vm / weight;
    else if (unit === "percent") ppm = v * 10000;
    else return null;
    const mgm3 = ppm * weight / vm;
    return {
      ppm: ppm,
      ppb: ppm * 1000,
      mgm3: mgm3,
      ugm3: mgm3 * 1000,
      percent: ppm / 10000,
      vm: vm
    };
  }

  function convertLel(value, unit, lelPercent) {
    const v = Number(value);
    const lel = Number(lelPercent);
    if (!isFinite(v) || v < 0 || !isFinite(lel) || lel <= 0) return null;
    let vol;
    if (unit === "lel") vol = (v / 100) * lel;
    else if (unit === "vol") vol = v;
    else if (unit === "ppm") vol = v / 10000;
    else return null;
    return {
      lel: (vol / lel) * 100,
      volPercent: vol,
      ppm: vol * 10000
    };
  }

  global.ConvertCore = {
    CATEGORIES,
    LINEAR,
    GASES,
    WIND_BEAUFORT,
    formatNumber,
    convertTemperature,
    getUnits,
    convertValue,
    beaufort,
    convertProportion,
    molarVolume,
    convertMassConcentration,
    convertLel
  };
})(window);
