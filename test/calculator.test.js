const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
const { window } = dom;
window.scrollTo = () => {};
window.HTMLElement.prototype.scrollTo = function (opts) { this.scrollTop = (opts && opts.top) || 0; };

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});

const $ = (s, r) => (r || window.document).querySelector(s);
const $$ = (s, r) => Array.from((r || window.document).querySelectorAll(s));
function assert(cond, msg) { if (!cond) { console.error('CALC TEST FAIL:', msg); process.exit(1); } }
function inputVal(el, v) { el.value = v; el.dispatchEvent(new window.Event('input', { bubbles: true })); }
function changeVal(el, v) { el.value = v; el.dispatchEvent(new window.Event('change', { bubbles: true })); }

assert($$('.nav-item').length === 3, 'v4.5 coach bottom nav has 3 items (scores/attendance/me)');
assert(!$('[data-tab="calc"]'), 'coach bottom nav hides calculator');
$('[data-tab="me"]').click();
assert(!$('#myGoCalc'), 'coach My page hides calculator entry');
$('[data-setrole="student"]').click();
assert($$('.nav-item').length === 3 && $('[data-tab="calc"]'), 'student bottom nav has 我的档案/算分/我的');
$('[data-tab="calc"]').click();
assert($('#pageTitle').textContent === '体育算分与目标计划', 'calculator page title updated');

// 1. 快速算分：五种算法公式正确
inputVal($('#calcS100'), '12.1');
inputVal($('#calcJump'), '2.65');
inputVal($('#calcShot'), '10.2');
inputVal($('#calcCulture'), '450');
// 专业分 = 41.5+35.5+37 = 114
assert($('#calcMainScore').textContent === '534.0', '3:7 composite = 534.0');
assert($('#calcResultWrap').textContent.includes('510.0'), '5:5 = 510.0 in comparison table');

$('[data-calalgo="7:3"]').click();
assert($('#calcMainScore').textContent === '486.0', '7:3 composite 450*0.7+114*1.5 = 486.0');

$('[data-calalgo="pro5"]').click();
assert($('#calcMainScore').textContent === '570.0', 'pro5 composite 114*5 = 570.0');
assert($('#calcResultWrap').textContent.includes('文化、专业均已过本科线'), 'pro5 gate passed at 450/114');

// 文过专排文化没过线 -> 高亮拦截提示
inputVal($('#calcCulture'), '300');
assert($('#calcResultWrap').textContent.includes('文化差 56 分未过线'), 'pro5 culture below line flagged');
const pro5Row = $$('.algo-table-r').find(r => r.textContent.includes('文过专排'));
assert(pro5Row && pro5Row.textContent.includes('未过另一科省线'), 'pro5 row in 5-algo table flags gate failure');
inputVal($('#calcCulture'), '450');

$('[data-calalgo="culture1"]').click();
assert($('#calcMainScore').textContent === '450.0', 'culture1 composite = culture 450');
$('[data-cmode="score"]').click();
inputVal($('#calcProScore'), '90');
assert($('#calcResultWrap').textContent.includes('专业差 18 分未过线'), 'culture1 requires pro pass cutoff line');
const c1Row = $$('.algo-table-r').find(r => r.textContent.includes('专过文排'));
assert(c1Row && c1Row.textContent.includes('未过另一科省线'), 'culture1 row in 5-algo table flags pro gate');
inputVal($('#calcProScore'), '114.4');
const chk = $('#calcRoundPro');
chk.checked = false; chk.dispatchEvent(new window.Event('change', { bubbles: true }));
assert($('#calcMainScore').textContent === '450.0', 'culture1 independent of exact pro once valid');
$('[data-calalgo="pro5"]').click();
assert($('#calcMainScore').textContent === '572.0', 'pro5 with unrounded 114.4 -> 572.0');

// 2. 全国院校库：搜索、筛选、添加全国自定义学校（北体 pro5 换算 145*5=725）并设为目标
$('[data-csub="library"]').click();
inputVal($('#libSearch'), '上海体育');
assert($('#libListWrap').textContent.includes('上海体育大学') && $('#libListWrap').textContent.includes('656.1'), 'library search finds Shanghai Sport Univ physics line');
changeVal($('#libTrack'), 'all');
assert($('#libListWrap').textContent.includes('652.2'), 'switching track to all shows history line too');

clickAddCustom('北京体育大学', '145', '725');

function clickAddCustom(name, proVal, expectedComp) {
  $('#btnAddCustomSchool').click();
  assert($('#csSchool'), 'custom school modal opened');
  inputVal($('#csSchool'), name);
  inputVal($('#csProv'), '北京');
  changeVal($('#csMethod'), 'pro5');
  assert($('#csProHelperRow').style.display !== 'none', 'pro5 quick converter visible');
  inputVal($('#csProVal'), proVal);
  $('#csProCalc').click();
  assert($('#csMin').value === expectedComp, 'pro converter 145*5=725');
  $('#csSave').click();
  assert(!$('#csSchool'), 'modal closed after save');
}
assert(JSON.parse(window.localStorage.getItem('tixun_custom_schools_v1')).length === 1, 'custom school persisted');
assert($('#libListWrap').textContent.includes('北京体育大学') && $('#libListWrap').textContent.includes('725'), 'custom school appears in list');

const customBtn = $$('[data-libtarget]').find(b => b.closest('.school-item').textContent.includes('北京体育大学'));
customBtn.click();
assert($('#targetBannerWrap').textContent.includes('北京体育大学'), 'target banner switched to custom school');

// 3. 目标页：文过专排按专业冲分拆解 -> 目标综合分 725+5=730 -> 需专业 146 分，文化维持过线
inputVal($('#tCult'), '430');
inputVal($('#tS100'), '12.4');   // 38.5
inputVal($('#tJump'), '2.70');   // 38
inputVal($('#tShot'), '10.4');   // 38 -> sum 114.5 -> pro 115
assert($('#targetDynamicWrap .alloc-2col').textContent.includes('146 分'), 'pro5 target pro = 146');
assert($('#targetDynamicWrap').textContent.includes('✔ 可达到'), 'pro5 allocation mathematically reaches target');
const goalCards = $$('#targetDynamicWrap .goal-item-card');
assert(goalCards.length === 3, 'three event goal cards rendered');
assert(goalCards.some(c => c.textContent.includes('主攻提分项')), 'a main focus event identified');
assert(goalCards.every(c => c.querySelector('.role-pill').textContent !== 'undefined'), 'all event role pills have valid labels');
// 把专业总目标降回接近现状时，应出现“保持项”
changeVal($('#targetSelect'), '__manual__');
changeVal($('#tManualAlgo'), '5:5');
inputVal($('#tManualScore'), '500'); // 低于当前综合分 -> reached，三项保持
assert($('#targetDynamicWrap').textContent.includes('已经达到你设定的目标分'), 'reached state shown when current score exceeds target');
// 恢复选回北体自定义目标继续后续测试
$('[data-csub="library"]').click();
changeVal($('#libTrack'), 'all');
inputVal($('#libSearch'), '北京体育大学');
const reBtn = $$('[data-libtarget]').find(b => b.closest('.school-item').textContent.includes('北京体育大学'));
reBtn.click();

// 4. 切到专过文排（天津师大物理 512） -> 全部缺口交给文化（512+5=517，文化 430 差 87 分），专业已超省控线保持不变
const sel = $('#targetSelect');
const optTjnu = Array.from(sel.options).find(o => o.textContent.includes('天津师范大学') && o.textContent.includes('物理类'));
changeVal(sel, optTjnu.value);
assert($('#targetDynamicWrap').textContent.includes('517') && $('#targetDynamicWrap').textContent.includes('需要提升 +87 分文化'), 'culture1 plan assigns all gap to culture (430->517, +87)');

// 5. 切到加权 5:5 目标（郑州大学物理 587.5） -> 验证智能拆解总能精确达标 + 三阶段计划 + 进度追踪
const optZzu = Array.from($('#targetSelect').options).find(o => o.textContent.includes('郑州大学') && o.textContent.includes('物理类'));
changeVal($('#targetSelect'), optZzu.value);
assert($('#targetBannerWrap').textContent.includes('目标 592.5 分'), 'ZZU target score 587.5+5=592.5 shown');
assert($('#targetDynamicWrap').textContent.includes('✔ 可达到'), 'weighted allocation reaches target exactly');
assert($$('#targetDynamicWrap .phase-card').length === 4, '4 training phases generated');
const cultRows = $$('#targetDynamicWrap .score-table tbody tr');
assert(cultRows.length === 5, '5 culture subject rows generated');
const cultSum = cultRows.reduce((a, r) => a + Number(r.children[1].textContent.replace('+', '')), 0);
const expectedCultGain = Number($('#targetDynamicWrap .alloc-2col .cult .alloc-big').textContent.match(/→\s*(\d+)/)[1]) - 430;
assert(cultSum === expectedCultGain, 'culture subject targets sum exactly to culture total gain');

$('[data-tweeks="12"]').click();
assert($('#targetDynamicWrap').textContent.includes('第 10~12 周'), 'switching to 12-week plan works');

$('#btnSaveTargetPlan').click();
inputVal($('#tCult'), '500'); // 文化提升 70 分 -> 进度条前进
const fill = $('#targetDynamicWrap .prog-fill');
assert(fill && parseFloat(fill.style.width) > 0, 'progress bar advances after culture score rises');

// 6. 院校库添加文化排（专过文排）自定义目标分并切换回库后可见；删除功能可用
$('[data-csub="library"]').click();
changeVal($('#libTrack'), 'all');
$('#btnAddCustomSchool').click();
inputVal($('#csSchool'), '我的测试大学');
changeVal($('#csMethod'), 'culture1');
inputVal($('#csMin'), '535');
$('#csSave').click();
assert($('#libListWrap').textContent.includes('我的测试大学') && $('#libListWrap').textContent.includes('535'), 'custom culture1 school added');
const delBtn = $$('[data-libdel]').find(b => b.closest('.school-item').textContent.includes('我的测试大学'));
delBtn.click();
$('#cfOk').click(); // confirmBox promise resolve -> microtask
setTimeout(() => {
  assert(!$('#libListWrap').textContent.includes('我的测试大学'), 'custom school deleted after confirm');
  console.log('Calculator & Target v2.3 tests passed.');
}, 30);

function __goRoster() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const rt = window.document.querySelector('#setTabRoster'); if (rt) rt.click(); }
function __goData() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const dt = window.document.querySelector('#setTabData'); if (dt) dt.click(); }
