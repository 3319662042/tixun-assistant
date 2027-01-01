const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
const { window } = dom;
window.scrollTo = () => {};
window.URL.createObjectURL = () => 'blob:test';
window.URL.revokeObjectURL = () => {};
window.HTMLAnchorElement.prototype.click = function () {};

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});

const $ = (s, r) => (r || window.document).querySelector(s);
const $$ = (s, r) => Array.from((r || window.document).querySelectorAll(s));

function assert(cond, msg) {
  if (!cond) { console.error('SMOKE FAIL:', msg); process.exit(1); }
}

// 初始进入名单页添加两名学生
__goRoster();
$('#btnAddStu').click();
$('#stuFName').value = '张三';
$('#stuFGender').value = '男';
$('#stuFGroup').value = '高三1班';
$('#stuFOk').click();

__goRoster();
$('#btnAddStu').click();
$('#stuFName').value = '李四';
$('#stuFGender').value = '女';
$('#stuFGroup').value = '高三1班';
$('#stuFOk').click();

let db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
assert(db.students.length === 2, 'two students saved');
assert($$('.stu-name, .list-item .bold').length > 0, 'roster rendered');

// 成绩录入并自动保存
$('[data-tab="scores"]').click();
const inputs = $$('.score-val');
assert(inputs.length === 6, '6 score inputs rendered');
// 张三 12.1s / 2.65m / 10.2m
const s100 = inputs.find(i => i.dataset.field === 's100');
const card = s100.closest('.stu-card');
$$('.score-val', card).forEach(i => {
  i.value = i.dataset.field === 's100' ? '12.1' : i.dataset.field === 'jump' ? '2.65' : '10.2';
  i.dispatchEvent(new window.Event('input', { bubbles: true }));
});
const spInp = card.querySelector('.special-val-input');
assert(spInp, 'special score input rendered in 2028 entry card');
spInp.value = '24.5';
spInp.dispatchEvent(new window.Event('input', { bubbles: true }));
const exp28 = window.Policy2028.calc2028({ s100: 12.1, jump: 2.65, shot: 10.2, specialKey: 't200', specialVal: 24.5 }, '男');
assert(card.querySelector('.score-pill').textContent.includes(String(exp28.total)), '2028 total shown in card, got ' + card.querySelector('.score-pill').textContent);
$('#btnManualSave').click();
db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
assert(db.scores.length === 1 && db.scores[0].total === exp28.total && db.scores[0].standard === '2028' && db.scores[0].specialScore != null, 'score saved with 2028 total & special: ' + JSON.stringify(db.scores));

// 点名：初始未点（无绿色）-> 点出勤变绿并落盘 -> 再点一次取消回到未点 -> 标缺勤
$('[data-tab="attendance"]').click();
let firstItem = $$('#attRows .att-item')[0];
let firstBtns = firstItem.querySelectorAll('.att-btn');
assert(!firstBtns[0].classList.contains('on-green') && !firstBtns[1].classList.contains('on-red'), 'default unmarked: no active color');
assert(firstItem.textContent.includes('待点名'), 'default shows 待点名');
assert($('#attSummaryWrap').textContent.includes('未点') && $('#attSummaryWrap').textContent.includes('还有 2 人未点名'), 'summary shows 2 unmarked');

// 点击出勤 -> 变绿
firstBtns[0].click();
firstItem = $$('#attRows .att-item')[0];
assert(firstItem.querySelectorAll('.att-btn')[0].classList.contains('on-green'), 'after tap 出勤 turns green');
let dbAfterP = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
let todayKey = Object.keys(dbAfterP.attendance)[0];
const firstSid = dbAfterP.students[0].id;
assert(dbAfterP.attendance[todayKey][firstSid].status === '出勤', 'explicit 出勤 persisted to storage');

// 再点一次出勤 -> 取消回到未点
firstItem.querySelectorAll('.att-btn')[0].click();
firstItem = $$('#attRows .att-item')[0];
assert(!firstItem.querySelectorAll('.att-btn')[0].classList.contains('on-green'), 'second tap cancels back to unmarked');

// 点缺勤 -> 变红
firstItem.querySelectorAll('.att-btn')[1].click();
firstItem = $$('#attRows .att-item')[0];
assert(firstItem.querySelectorAll('.att-btn')[1].classList.contains('on-red'), '缺勤 turns red');
db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
assert(db.attendance[Object.keys(db.attendance)[0]][firstSid].status === '缺勤', 'absence persisted to storage');

// 切换到未点筛选，只看到另一名学生
$$('#attChips .chip').find(c => c.dataset.af === '未点').click();
assert($$('#attRows .att-item').length === 1 && !$('#attRows').textContent.includes(db.students[0].name), '未点 filter shows only unmarked student');

// 历史记录页渲染
$('[data-tab="scores"]').click();
$('[data-smode="history"]').click();
assert($('#histList').textContent.includes('张三'), 'history list shows 张三');
assert($('#histList').textContent.includes(String(exp28.total)), 'history shows 2028 total ' + exp28.total);

// 数据页与评分标准展开
__goData();
$('#toggleStdBtn').click();
assert($$('table.data-table tr').length === 100, 'standard table has header + 99 rows');

console.log('UI smoke test passed.');

function __goRoster() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const rt = window.document.querySelector('#setTabRoster'); if (rt) rt.click(); }
function __goData() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const dt = window.document.querySelector('#setTabData'); if (dt) dt.click(); }
