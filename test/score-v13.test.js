const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
const { window } = dom;
window.scrollTo = () => {};
window.HTMLElement.prototype.scrollTo = function (opts) { this.scrollTop = (opts && opts.top) || 0; };
window.URL.createObjectURL = () => 'blob:test';
window.URL.revokeObjectURL = () => {};
window.HTMLAnchorElement.prototype.click = function () {};

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});

const $ = (s, r) => (r || window.document).querySelector(s);
const $$ = (s, r) => Array.from((r || window.document).querySelectorAll(s));
const $root = () => $('#modalRoot');

function assert(cond, msg) {
  if (!cond) { console.error('V13 TEST FAIL:', msg); process.exit(1); }
}
function getDB() { return JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1')); }

// 1. 添加学生并录入基准成绩
__goRoster();
$('#btnAddStu').click();
$('#stuFName').value = '王五';
$('#stuFGender').value = '男';
$('#stuFGroup').value = '一队';
$('#stuFOk').click();
// 新学生弹窗不应出现成绩日历（避免误存到空 sid）
// 再进入编辑学生弹窗，此时应出现成绩日历
$('#modalRoot').innerHTML = '';

$('[data-tab="scores"]').click();
assert($('#headerSaveBtn').style.display !== 'none', 'header save button visible on scores entry');
assert(!$('.sticky-save'), 'bottom sticky save bar removed');
assert($('#btnManualSave'), 'inline manual save button kept');

// 输入测试触发未保存标记 -> 手动保存清除标记
const s100Inp = $('.score-val');
s100Inp.value = '12.1';
s100Inp.dispatchEvent(new window.Event('input', { bubbles: true }));
assert($('#headerSaveBtn').classList.contains('dirty'), 'header save button marks unsaved dirty');
$('#headerSaveBtn').click();
assert(!$('#headerSaveBtn').classList.contains('dirty'), 'header save button saves and clears dirty');
let db = getDB();
assert(db.scores.length === 1 && db.scores[0].s100 === 12.1, 'score saved via header save button');

// 2. 输入聚焦进入键盘模式，但底部切换栏永不隐藏；收起键盘/切页后状态能恢复
const cssText = fs.readFileSync(path.join(www, 'styles.css'), 'utf8');
assert(!/\.kb-open\s+\.bottom-nav\s*\{[^}]*display\s*:\s*none/.test(cssText), 'CSS must never hide bottom-nav via kb-open');
s100Inp.focus();
s100Inp.dispatchEvent(new window.FocusEvent('focusin', { bubbles: true }));
assert(window.document.body.classList.contains('kb-open'), 'kb-open class applied on input focus');
const navBtn = $('[data-tab="attendance"]');

// 模拟按安卓返回/收起键盘：焦点仍在输入框，但可视高度恢复 -> kb-open 清除
window.visualViewport = {
  height: window.innerHeight - 320,
  offsetTop: 0,
  _cbs: [],
  addEventListener(type, cb) { if (type === 'resize') this._cbs.push(cb); },
  dispatchResize() { this._cbs.forEach(cb => cb()); }
};
window.visualViewport.height = window.innerHeight;
window.dispatchEvent(new window.Event('resize'));
assert(!window.document.body.classList.contains('kb-open'), 'kb-open cleared when viewport height recovers without blur');

// 切底部标签时清除 kb-open 并失焦输入框，底部导航立即可点
s100Inp.focus();
window.document.body.classList.add('kb-open');
navBtn.click();
assert(!window.document.body.classList.contains('kb-open'), 'switching tab clears kb-open');
// 回到成绩页继续后续测试
$('[data-tab="scores"]').click();

// 3. 录入页日期日历：显示已录成绩标记，点日期切换录入日期
$('#btnEntryCal').click();
assert($('#tcCells'), 'test date calendar modal opened');
assert($('#tcCells .has-score'), 'test date calendar marks dates that have scores');
const firstEntryDate = $('#entryDate').value;
const otherCell = $$('#tcCells .cal-cell').find(c => !c.classList.contains('out-month') && c.dataset.pickdate !== firstEntryDate);
const targetDate = otherCell ? otherCell.dataset.pickdate : firstEntryDate;
$('[data-pickdate="' + targetDate + '"]').click();
assert(!$('#modalRoot').innerHTML, 'calendar modal closed after picking date');
assert($('#entryDate').value === targetDate, 'entryDate switched via calendar to ' + targetDate);

// 给王五在 targetDate 直接录入 12.5 / 2.60 / 10.0 作为后续日历查看对照
const card = $('.stu-card');
$$('.score-val', card).forEach(i => {
  i.value = i.dataset.field === 's100' ? '12.5' : i.dataset.field === 'jump' ? '2.6' : '10';
  i.dispatchEvent(new window.Event('input', { bubbles: true }));
});
$('#btnManualSave').click();

// 4. 学生档案弹窗：日历查看 + 修改已有成绩 + 补录新日期 + 删除
$('.entry-detail-btn').click();
assert($('#detailCalMount .cal-cell'), 'student detail modal renders score calendar');
// 档案日历初始定位到最近一次有成绩的日期
const expectedLatest = [firstEntryDate, targetDate].sort()[1];
let edDate = $('.day-date-input').value;
assert(edDate === expectedLatest, 'student calendar initially selects latest score date, got ' + edDate + ' want ' + expectedLatest);
// 显式点选 targetDate 这一天的格子进行编辑（兼容 targetDate 早于或晚于首次录入日）
$$('#detailCalMount .cal-cell').find(c => c.dataset.day === targetDate).click();
assert($('.day-date-input').value === targetDate, 'clicking targetDate cell opens its editor');
const s100InDay = $('#modalRoot input.de-val[data-k="s100"]');
assert(s100InDay.value === '12.5', 'day editor loads existing score 12.5');

// 修改当天成绩 -> 保存 -> 原记录更新而非新增重复记录
s100InDay.value = '11.9';
s100InDay.dispatchEvent(new window.Event('input', { bubbles: true }));
assert($('#modalRoot #modalRoot') === null, 'noop');
$$('#modalRoot button').find(b => b.textContent === '保存该日成绩').click();
db = getDB();
assert(db.scores.filter(r => r.date === targetDate).length === 1, 'editing via calendar does not create duplicate date record');
const updatedRec = db.scores.find(r => r.date === targetDate);
assert(updatedRec.s100 === 11.9, 'modified s100 11.9 persisted via student calendar');
assert($('#detailStatsWrap').textContent.includes('11.9'), 'PB refreshed after calendar save');
assert($('#modalRoot .day-date-input').value === targetDate, 'modal stayed open after saving score in calendar');

// 切到无成绩的日期补录
const emptyCell = $$('#detailCalMount .cal-cell').find(c => !c.classList.contains('out-month') && c.dataset.day !== targetDate && !c.classList.contains('has-score'));
emptyCell.click();
assert($('.day-date-input').value === emptyCell.dataset.day, 'clicking calendar cell loads that date into editor');
const newDay = emptyCell.dataset.day;
$$('#modalRoot input.de-val').find(i => i.dataset.k === 's100').value = '12.8';
$$('#modalRoot button').find(b => b.textContent === '保存该日成绩').click();
db = getDB();
assert(db.scores.some(r => r.date === newDay && r.s100 === 12.8), 'new score added for a different date via calendar');

// 删除该日成绩（两次点击确认，不用 confirmBox 关掉父弹窗）
const delBtn = $$('#modalRoot button').find(b => b.textContent === '删除');
delBtn.click();
assert($('#modalRoot .day-date-input') !== null, 'parent modal still open after first delete tap');
$$('#modalRoot button').find(b => b.textContent === '再点一次确认删除').click();
db = getDB();
assert(!db.scores.some(r => r.date === newDay), 'score deleted after inline confirm');
$('#detailClose').click();

// 5. 名单页「编辑学生」弹窗内也能通过日历修改成绩
__goRoster();
assert($('.bottom-nav').style.display !== 'none' && $$('.bottom-nav .nav-item').length === 3, 'bottom nav stays visible on settings page');
$('.stu-edit').click();
assert($('#editStuCalMount .cal-cell'), 'student edit modal also includes score calendar');
assert($('#stuFGender') !== null, 'student edit fields still present');
$$('#editStuCalMount .cal-cell').find(c => c.dataset.day === targetDate).click();
assert($('#editStuCalMount .day-date-input').value === targetDate, 'edit modal calendar cell selected');
const recBeforeEditModal = getDB().scores.find(r => r.date === targetDate);
$('#editStuCalMount input.de-val[data-k="s100"]').value = '11.7';
$$('#editStuCalMount button').find(b => b.textContent === '保存该日成绩').click();
assert(getDB().scores.find(r => r.id === recBeforeEditModal.id).s100 === 11.7, 'score modified from edit-student modal calendar');

// 保存基本信息（改名）不影响刚才日历保存的成绩
$('#stuFName').value = '王五改';
$('#stuFOk').click();
db = getDB();
assert(db.students[0].name === '王五改' && db.scores.find(r => r.id === recBeforeEditModal.id).s100 === 11.7, 'profile save preserves calendar-edited score');

console.log('v1.3 score save / calendar / keyboard tests passed.');

function __goRoster() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const rt = window.document.querySelector('#setTabRoster'); if (rt) rt.click(); }
function __goData() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const dt = window.document.querySelector('#setTabData'); if (dt) dt.click(); }
