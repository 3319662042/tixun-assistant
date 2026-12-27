const fs = require('fs');
const path = require('path');

global.window = global;
require('../www/scoring-data.js');
const Scoring = require('../www/scoring.js');

let checks = 0;
function assert(cond, msg) {
  if (!cond) { console.error('FAIL:', msg); process.exit(1); }
  checks++;
}

// 全档位边界测试
const data = window.SCORING_DATA; // 从高到低
data.forEach(r => {
  const [score, tM, tF, sM, sF, jM, jF] = r;
  assert(Scoring.itemScore('s100', tM, '男') === score, `s100M ${tM} -> ${score}, got ${Scoring.itemScore('s100', tM, '男')}`);
  assert(Scoring.itemScore('s100', tF, '女') === score, `s100F ${tF} -> ${score}`);
  assert(Scoring.itemScore('shot', sM, '男') === score, `shotM ${sM} -> ${score}`);
  assert(Scoring.itemScore('shot', sF, '女') === score, `shotF ${sF} -> ${score}`);
  assert(Scoring.itemScore('jump', jM, '男') === score, `jumpM ${jM} -> ${score}`);
  assert(Scoring.itemScore('jump', jF, '女') === score, `jumpF ${jF} -> ${score}`);
});

// 超范围 -> 0 分（与 IFERROR(...,0) 一致）
assert(Scoring.itemScore('s100', 15.16, '男') === 0, 's100 slower than min -> 0');
assert(Scoring.itemScore('jump', 1.95, '男') === 0, 'jump below min -> 0');
assert(Scoring.itemScore('s100', 10.0, '男') === 50, 's100 faster than max -> 50');

// 空值与未知性别
assert(Scoring.itemScore('s100', '', '男') === null, 'empty -> null');
assert(Scoring.itemScore('jump', 2.5, '') === null, 'no gender -> null');
const all = Scoring.calcAll(12.1, 2.65, 10.2, '男');
assert(all.s100 === 41.5 && all.jump === 35.5 && all.shot === 37 && all.total === 114, 'sample total check got ' + JSON.stringify(all));

// Excel 导入导出库测试
const XLSX = require('xlsx');
const wb = XLSX.utils.book_new();
const ws = XLSX.utils.aoa_to_sheet([['序号','姓名','性别','班级/组别'],[1,'测试甲','男','高三(2)班']]);
XLSX.utils.book_append_sheet(wb, ws, '学生名单');
const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
const wb2 = XLSX.read(buf, { type: 'buffer' });
assert(wb2.SheetNames[0] === '学生名单', 'xlsx roundtrip sheet name');

console.log('All ' + checks + ' scoring and xlsx assertions passed.');
