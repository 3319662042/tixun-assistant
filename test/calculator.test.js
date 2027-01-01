// 原算法与目标提分页面UI测试 → v4.7按用户要求更新为“双端均不在学生界面暴露算法与推荐学校，仅验证底层公式/数据函数完整性”
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
const { window } = dom;
window.scrollTo = () => {};
window.HTMLElement.prototype.scrollTo = function (opts) { this.scrollTop = (opts && opts.top) || 0; };

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});

const $ = (s, r) => (r || window.document).querySelector(s);
const $$ = (s, r) => Array.from((r || window.document).querySelectorAll(s));
function assert(cond, msg) { if (!cond) { console.error('CALC TEST FAIL:', msg); process.exit(1); } }

assert($$('.nav-item').length === 3, 'v4.5 coach bottom nav has 3 items (scores/attendance/me)');
assert(!$('[data-tab="calc"]'), 'coach bottom nav hides calculator');
$('[data-tab="me"]').click();
assert(!$('#myGoCalc'), 'coach My page hides calculator entry');

$('[data-setrole="student"]').click();
assert($$('.nav-item').length === 4 && !$('[data-tab="calc"]'), 'student bottom nav has 4 items and NO 算分');
assert($('[data-tab="stuProfile"]') && $('[data-tab="stuSports"]') && $('[data-tab="stuCult"]') && $('[data-tab="me"]'), 'student tabs exact: 个人档案/记录分数/文化分数/我的');
assert(!$('#stuGoCalcBtn') && !$('#calcMainScore') && !$('#stuTargetAdviceCard'), 'student profile has NO calculator & NO recommendation school card');

// 遍历所有学生底栏与「我的」子页，确认没有任何入口能打开算法/院校库/目标提分UI
['stuProfile', 'stuSports', 'stuCult', 'me'].forEach(t => {
  $('[data-tab="' + t + '"]').click();
  assert(!$('#calcMainScore') && !$('#libListWrap') && !$('#targetBannerWrap'), 'tab ' + t + ' renders no calculator/library/target UI');
  assert(!$('#stuGoCalcBtn') && !$('#stuHomeTargetSel') && !$('#stuTargetAdviceCard'), 'tab ' + t + ' renders no legacy calc/target cards');
});
// 直接尝试修改 hash 或构造 data-tab=calc 点击也不应把学生带出精简三页（底部无该按钮）
assert($('#headerRoleBtn').textContent === '学生版', 'still in student role indicator');

// 底层公式函数仍精确（供纯计算引用完整性验证，不在UI暴露）
assert(window.Scoring.calcAll(11.45, 2.94, 12.5, '男').total === 150, 'legacy Scoring.calcAll 50-point full scale still 150');
const c = window.Policy2028.calc2028({ s100: 11.45, jump: 2.94, shot: 12.5, specialKey: 't200', specialVal: 23.51 }, '男');
assert(c.qualitySubtotal === 180 && c.specialScore === 120 && c.total === 300, '2028 Policy2028 full marks 300');

console.log('Calculator/Target UI removal verification & formula integrity tests passed.');
