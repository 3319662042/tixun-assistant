// 河南省2028年体育统招“3+1”评分引擎（3项身体素质各60分 + 1项专项120分 = 满分300分）
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    require('./policy2028-data.js');
    module.exports = factory(globalThis.POLICY2028_DATA);
  } else {
    root.Policy2028 = factory(root.POLICY2028_DATA);
  }
})(typeof self !== 'undefined' ? self : this, function (DATA) {
  'use strict';
  if (!DATA) throw new Error('POLICY2028_DATA missing');

  // 用户指定顺序的8项专项（不含球类、武术等）
  // field 表列顺序：[score, 铅球(共用), 标枪男, 标枪女, 跳高男, 跳高女, 跳远男, 跳远女, 男子三级跳]
  // track 表列顺序：[score, 200男, 200女, 400男, 400女, 1500男, 1500女]
  const SPECIALS = [
    { key: 't200', name: '200米', unit: '秒', isTime: true, maleOnly: false, tip: '径赛电动计时 · 男满分23.51秒 / 女26.73秒', placeholder: '如 25.6' },
    { key: 't400', name: '400米', unit: '秒', isTime: true, maleOnly: false, tip: '径赛电动计时 · 男满分52.43秒 / 女61.90秒', placeholder: '如 58.5' },
    { key: 't1500', name: '1500米', unit: '秒', isTime: true, maleOnly: false, tip: '径赛电动计时，填总秒数（如4分14秒填254） · 男满分253.90秒', placeholder: '如 265.5' },
    { key: 'long', name: '跳远', unit: '米', isTime: false, maleOnly: false, tip: '专项助跑跳远（非立定跳远） · 男满分6.60米 / 女5.35米', placeholder: '如 5.80' },
    { key: 'high', name: '跳高', unit: '米', isTime: false, maleOnly: false, tip: '田赛3次试跳取最优 · 男满分1.85米 / 女1.56米（无高度档跳过）', placeholder: '如 1.72' },
    { key: 'triple', name: '三级跳远', unit: '米', isTime: false, maleOnly: true, tip: '仅限男生报考 · 男满分13.80米', placeholder: '如 12.6' },
    { key: 'shot', name: '铅球(专项)', unit: '米', isTime: false, maleOnly: false, tip: '器材：男7.26kg / 女4kg（注意与素质5kg不同） · 满分12.50米', placeholder: '如 10.5' },
    { key: 'javelin', name: '标枪', unit: '米', isTime: false, maleOnly: false, tip: '器材：男800g / 女600g · 男满分51.00米 / 女38.69米', placeholder: '如 42.0' }
  ];

  function toNum(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'string') {
      v = v.trim();
      // 兼容把 4'14"50 或 4分14秒 这种写法输入在1500米：提取最后一个时间片段之前的数字
      if (/['′分]/.test(v) && /(\d+)\s*['′分]\s*(\d+(?:\.\d+)?)/.test(v)) {
        const m = v.match(/(\d+)\s*['′分]\s*(\d+(?:\.\d+)?)/);
        return Number(m[1]) * 60 + Number(m[2]);
      }
      v = v.replace(/秒|米/g, '').replace(/['″"]/g, '.');
    }
    const n = Number(v);
    return (isFinite(n) && n > 0) ? Math.round(n * 1000) / 1000 : null;
  }

  function getSpecial(key) {
    return SPECIALS.find(s => s.key === key) || null;
  }

  function specialOptionsForGender(gender) {
    return SPECIALS.filter(s => !s.maleOnly || gender !== '女');
  }

  // 核心查表：分值从高到低扫描，跳过该列无数值(“—”)的档位；达到当前档即返回该档分值，全不达最低档记0分
  function lookupRow(rows, col, val, isTime) {
    if (val === null || val === undefined) return null;
    for (let i = 0; i < rows.length; i++) {
      const th = rows[i][col];
      if (th === null || th === undefined) continue;
      if (isTime ? (val <= th + 1e-9) : (val >= th - 1e-9)) return rows[i][0];
    }
    return 0;
  }

  // kind: 's100' | 'jump' | 'shot'，quality 表列：[score, 100男, 100女, 立定跳男, 立定跳女, 铅球男, 铅球女]
  function scoreQuality(kind, rawVal, gender) {
    const val = toNum(rawVal);
    if (val === null) return null;
    const isF = gender === '女';
    const base = kind === 's100' ? 1 : (kind === 'jump' ? 3 : 5);
    const col = base + (isF ? 1 : 0);
    return lookupRow(DATA.quality, col, val, kind === 's100');
  }

  function scoreSpecial(specialKey, rawVal, gender) {
    const def = getSpecial(specialKey);
    const val = toNum(rawVal);
    if (!def || val === null) return null;
    if (def.maleOnly && gender === '女') return null; // 女生选男子三级跳不给专项分，由界面提示改项
    if (def.key === 't200') return lookupRow(DATA.track, 1 + (gender === '女' ? 1 : 0), val, true);
    if (def.key === 't400') return lookupRow(DATA.track, 3 + (gender === '女' ? 1 : 0), val, true);
    if (def.key === 't1500') return lookupRow(DATA.track, 5 + (gender === '女' ? 1 : 0), val, true);
    if (def.key === 'shot') return lookupRow(DATA.field, 1, val, false);
    if (def.key === 'javelin') return lookupRow(DATA.field, gender === '女' ? 3 : 2, val, false);
    if (def.key === 'high') return lookupRow(DATA.field, gender === '女' ? 5 : 4, val, false);
    if (def.key === 'long') return lookupRow(DATA.field, gender === '女' ? 7 : 6, val, false);
    if (def.key === 'triple') return lookupRow(DATA.field, 8, val, false);
    return null;
  }

  function round1(x) { return Math.round(x * 10) / 10; }

  // 计算2028政策总分：总分合成后小数点后1位四舍五入取整
  // 单项未填时该项不计入合计（用于录入过程中的实时预览），complete 标记4项是否全部有效录入
  function calc2028(input, gender) {
    const inp = input || {};
    const s100 = toNum(inp.s100), jump = toNum(inp.jump), shot = toNum(inp.shot);
    const specialVal = toNum(inp.specialVal);
    const specialDefObj = getSpecial(inp.specialKey) || SPECIALS[0];
    const spInvalidGender = !!(specialVal !== null && specialDefObj.maleOnly && gender === '女');
    const qS = scoreQuality('s100', s100, gender);
    const qJ = scoreQuality('jump', jump, gender);
    const qSh = scoreQuality('shot', shot, gender);
    const spS = scoreSpecial(specialDefObj.key, specialVal, gender);
    const parts = [qS, qJ, qSh, spS].filter(v => v !== null);
    const qualityParts = [qS, qJ, qSh].filter(v => v !== null);
    const rawTotal = parts.length ? round1(parts.reduce((a, b) => a + b, 0)) : null;
    const complete = qS !== null && qJ !== null && qSh !== null && specialVal !== null && spS !== null && !spInvalidGender;
    return {
      s100: qS, jump: qJ, shot: qSh,
      specialKey: specialDefObj.key, specialVal, specialScore: spS,
      specialInvalid: spInvalidGender,
      qualitySubtotal: qualityParts.length ? round1(qualityParts.reduce((a, b) => a + b, 0)) : null,
      rawTotal,
      // 官方“总分合成后，小数点后1位四舍五入取整”
      total: rawTotal === null || spInvalidGender ? null : Math.floor(rawTotal + 0.5 + 1e-9),
      complete,
      filledCount: parts.length
    };
  }

  function fmtScore(v) {
    if (v === null || v === undefined) return '—';
    return Number(v).toFixed(Number(v) % 1 !== 0 ? 1 : 0);
  }

  return {
    QUALITY_MAX: 60, SPECIAL_MAX: 120, TOTAL_MAX: 300,
    SPECIALS,
    toNum, getSpecial, specialOptionsForGender,
    scoreQuality, scoreSpecial, calc2028, fmtScore
  };
});
