(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(root.SCORING_DATA || []);
  } else {
    root.Scoring = factory(root.SCORING_DATA || []);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (rows) {
  // rows 顺序与原 Excel 评分标准一致：第 1 行是 50 分，最后一行是 1 分
  const ordered = rows.slice().reverse(); // 按分值从低到高（1 -> 50）
  const scores = ordered.map(r => Number(r[0]));

  const keys = {
    's100_男': ordered.map(r => -Number(r[1])), // 100米用 -成绩 做键（与 Excel 公式一致）
    's100_女': ordered.map(r => -Number(r[2])),
    'shot_男': ordered.map(r => Number(r[3])),
    'shot_女': ordered.map(r => Number(r[4])),
    'jump_男': ordered.map(r => Number(r[5])),
    'jump_女': ordered.map(r => Number(r[6]))
  };

  // 完全复刻 Excel LOOKUP(值, 升序查找列, 分值列)：小于最小键返回 0，其余取不超过值的最大键对应分值
  function lookupApprox(value, arr) {
    if (!isFinite(value) || arr.length === 0) return 0;
    if (value < arr[0]) return 0;
    let lo = 0, hi = arr.length - 1, ans = 0;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (arr[mid] <= value) {
        ans = mid;
        lo = mid + 1;
      } else {
        hi = mid - 1;
      }
    }
    return scores[ans];
  }

  function toNum(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'string') {
      v = v.trim();
      if (!v) return null;
    }
    const n = Number(v);
    return Number.isFinite(n) && n >= 0 ? n : null;
  }

  // kind: 's100' | 'jump' | 'shot'，返回数字分数；未填成绩或性别未知返回 null
  function itemScore(kind, value, gender) {
    const n = toNum(value);
    if (n === null || (gender !== '男' && gender !== '女')) return null;
    if (kind === 's100') return lookupApprox(-n, keys['s100_' + gender]);
    return lookupApprox(n, keys[kind + '_' + gender]);
  }

  function calcAll(s100, jump, shot, gender) {
    const a = itemScore('s100', s100, gender);
    const b = itemScore('jump', jump, gender);
    const c = itemScore('shot', shot, gender);
    const nums = [a, b, c].filter(x => x !== null);
    const total = nums.length ? Math.round(nums.reduce((x, y) => x + y, 0) * 10) / 10 : null;
    return { s100: a, jump: b, shot: c, total };
  }

  function fmtScore(n) {
    if (n === null || n === undefined || n === '') return '—';
    return Number.isInteger(n) ? String(n) : Number(n).toFixed(1).replace(/\.0$/, '');
  }

  return { itemScore, calcAll, fmtScore, toNum, scores, keys };
});
