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
function assert(cond, msg) { if (!cond) { console.error('V30 TEST FAIL:', msg); process.exit(1); } }
function inputVal(el, v) { el.value = v; el.dispatchEvent(new window.Event('input', { bubbles: true })); }
function changeVal(el, v) { el.value = v; el.dispatchEvent(new window.Event('change', { bubbles: true })); }

// ============ 1. 布局精简：教练底部 4 tab，名单/导入导出归入设置 ============
assert(window.localStorage.getItem('tixun_role_v1') === null || window.localStorage.getItem('tixun_role_v1') === 'coach', 'coach is default role for existing users');
assert($$('.bottom-nav .nav-item').length === 3 && !$('.bottom-nav [data-tab="calc"]'), 'v4.5 coach bottom nav has 3 items without calc');
assert(!$('.bottom-nav [data-tab="roster"]') && !$('.bottom-nav [data-tab="data"]'), 'roster & data removed from bottom nav');
assert($('#headerRoleBtn') && $('#headerSettingsBtn'), 'header has role capsule and settings gear');
assert($('#headerSaveBtn') !== null, 'header manual save button preserved');

// 顶部齿轮进设置-名单，底部导航在设置页保持可见
$('#headerSettingsBtn').click();
assert($('#pageTitle').textContent === '设置', 'gear opens settings page');
assert($('#btnAddStu') && $('#rosterSearch'), 'settings roster tab renders roster controls (#btnAddStu)');
assert($('.bottom-nav').style.display !== 'none' && $$('.bottom-nav .nav-item').length === 3, 'bottom nav stays visible inside settings');

// 添加两名不同班级学生
function addStu(name, gender, group) {
  $('#btnAddStu').click();
  $('#stuFName').value = name; $('#stuFGender').value = gender; $('#stuFGroup').value = group;
  $('#stuFOk').click();
}
addStu('张三', '男', '高三1班');
addStu('李四', '女', '高三2班');

// 设置内切到导入与备份，再返回名单
$('#setTabData').click();
assert($('#impRosterBtn') && $('#impScoresBtn') && $('#expAllBtn') && $('#backupBtn'), 'settings data tab renders all import/export/backup buttons');
assert($('#rosterGroup') === null, 'roster DOM not present on data tab');
$('#setTabRoster').click();
assert($('#rosterGroup') && $('#rosterGroup').textContent.includes('高三1班'), 'class groups available in roster tab');
assert($$('.set-row').length === 0, 'coach settings page keeps original roster DOM ids');
$('#headerBackBtn').click();
assert($('#pageTitle').textContent === '我的', 'header back button returns from settings to My page');
assert($('#myGoRoster') && $('#myGoData') && $('#myGoSettings'), 'My page has settings & roster & data entries');
$('[data-tab="me"]').click();
assert($('#pageTitle').textContent === '我的', 'bottom Me tab works');

// ============ 2. 视觉标识：成绩保存横幅 + 点名页内提醒（v4.0 起不再有底部红色角标） ============
$('[data-tab="scores"]').click();
assert($('#saveBannerMount .save-banner.sb-clean'), 'clean save banner visible on score entry');
inputVal($('.score-val'), '12.1');
assert($('#saveBannerMount .save-banner.sb-dirty'), 'typing shows amber unsaved banner');
assert($('[data-tab="scores"] .nav-dot-badge'), 'bottom nav shows unsaved dot badge');
assert($('#headerSaveBtn').classList.contains('dirty'), 'header save button turns amber dirty');
$('#bannerSaveBtn').click();
assert($('#saveBannerMount .save-banner.sb-clean') && !$('#headerSaveBtn').classList.contains('dirty'), 'banner save button saves and resets banner');

$('[data-tab="attendance"]').click();
assert($('#attSummaryWrap .d-callout.d-warn') && $('#attSummaryWrap').textContent.includes('还有 2 人未点名'), 'attendance unmarked callout visible');
assert($('#attSummaryWrap').textContent.includes('学生不会默认出勤'), 'explicit attendance explanation shown');
assert(!$('#navBadgeAtt') && !$('.bottom-nav .nav-badge'), 'no red attendance badge on bottom nav');
const firstBtns = $$('#attRows .att-item')[0].querySelectorAll('.att-btn');
assert(!firstBtns[0].classList.contains('on-green'), 'attendance still manual default unmarked');
firstBtns[0].click();
assert(!$('#navBadgeAtt') && !$('.bottom-nav .nav-badge'), 'no attendance badge appears after marking present');

// ============ 3. 院校库：河南本专科投档线全量 + 全国普通高校名录（31省） + 批次筛选 ============
const refsV3 = window.SCHOOL_REF_V3;
assert(Array.isArray(refsV3) && refsV3.length > 250, 'school-data.js loaded with rich verified score-line dataset');
const hnBkSch = new Set(refsV3.filter(r => r.prov === '河南' && r.batch === '本科').map(r => r.school));
const hnZkSch = new Set(refsV3.filter(r => r.prov === '河南' && r.batch === '专科').map(r => r.school));
assert(hnBkSch.size === 32, 'all 32 Henan undergraduate sports schools recorded, got ' + hnBkSch.size);
assert(hnZkSch.size === 45, '45 Henan vocational schools with 2025 first-round投档 recorded, got ' + hnZkSch.size);
const natDir = window.NATIONWIDE_UNIVERSITY_INDEX || [];
const natMeta = window.NATIONWIDE_UNIVERSITY_META || {};
assert(natMeta.totalOrdinary >= 2900 && natMeta.provinces === 31, 'nationwide directory covers 31 province-level regions, meta=' + JSON.stringify(natMeta));
assert(new Set(natDir.map(r => r.prov)).size === 31, 'directory entries cover 31 province-level regions');
['吉林大学', '山东大学', '南昌大学', '贵州大学', '山西大学', '中南民族大学'].forEach(nm => {
  assert(natDir.some(r => r.school === nm), 'nationwide directory includes comprehensive university: ' + nm);
});
assert(natDir.every(r => r.min == null && r.method == null), 'directory entries carry no fabricated score lines');
// 同校不同专业不同算法抽查
function findOne(sch, majorPart, track) {
  return refsV3.find(r => r.school === sch && r.major.includes(majorPart) && r.track === track && r.batch === '本科');
}
assert(findOne('河南大学', '体育教育', '物理类').method === '5:5' && findOne('河南大学', '体育教育', '物理类').min === 572.5, 'Henan Univ 体教 5:5 572.5');
assert(findOne('河南大学', '足球运动', '物理类').method === 'culture1' && findOne('河南大学', '足球运动', '物理类').min === 515.0, 'Henan Univ 足球 culture1 515');
assert(findOne('河南科技学院', '社会体育', '历史类').method === '3:7' && findOne('河南科技学院', '社会体育', '历史类').min === 581.6, 'HNST 社体 3:7 581.6');
assert(findOne('安阳师范学院', '体育教育', '历史类').method === '3:7', 'AYNU 3:7');
assert(findOne('郑州西亚斯学院', '体育教育', '物理类').method === 'pro5' && findOne('郑州西亚斯学院', '体育教育', '物理类').min === 585, 'Sias pro5 585');
assert(findOne('新乡学院', '体育教育', '历史类').method === 'culture1', 'XXU culture1');
assert(findOne('郑州升达经贸管理学院', '社会体育', '历史类').min === 515.7, 'Shengda 515.7 verified from HD image');
assert(findOne('河南体育学院', '体育教育', '物理类').method === 'pro5', '河南体育学院 文过专排');

$('[data-tab="me"]').click();
$('[data-setrole="student"]').click();
assert($('[data-tab="calc"]'), 'student role exposes calc tab for library');
$('[data-tab="calc"]').click();
$('[data-csub="library"]').click();
inputVal($('#libSearch'), 'jldx');
assert($('#libListWrap').textContent.includes('吉林大学') && $('#libListWrap').textContent.includes('院校名录') && $('#libListWrap').textContent.includes('暂无投档线'), 'pinyin search finds nationwide directory entry 吉林大学');
inputVal($('#libSearch'), '');
changeVal($('#libBatch'), '专科');
$('[data-ltag="hn"]').click(); // 切到河南高校并保留批次？chip 点击会 render()，批次保留在 ui.calc.libBatch
assert($('#libBatch').value === '专科', 'batch filter persists after chip click');
const zkCards = $$('#libListWrap .lib-batch-tag');
assert(zkCards.length > 0 && zkCards.every(b => b.textContent.trim() === '专科批'), 'library batch cards all show purple 专科批 badge');
changeVal($('#libTrack'), 'all');
inputVal($('#libSearch'), '郑州体育职业学院');
assert($('#libListWrap').textContent.includes('339.5') && $('#libListWrap').textContent.includes('353.5'), 'Zhengzhou Sports Vocational lines 339.5 & 353.5 searchable');
assert($('#libListWrap').textContent.includes('专科批'), 'batch tag text rendered');

// ============ 4. 专科目标用专科省控线而非本科线 ============
changeVal($('#libSearch'), '');
inputVal($('#libSearch'), '郑州工程技术学院');
// 清除专业方向限制选择含 519.5 物理 体育教育那条
changeVal($('#libTrack'), '物理类');
const zkTargetBtn = $$('[data-libtarget]').find(b => {
  const card = b.closest('.school-item');
  return card && card.textContent.includes('郑州工程技术学院') && card.textContent.includes('519.5');
});
assert(zkTargetBtn, 'found ZZET 专科 519.5 card');
zkTargetBtn.click(); // 自动跳到目标与提分 tab
assert($('#targetBannerWrap').textContent.includes('专科批'), 'target banner shows 专科批 badge');
inputVal($('#tCult'), '300'); // 专科线179能过、本科线356过不了 -> 检验是否错用本科线
inputVal($('#tS100'), '12.4');
inputVal($('#tJump'), '2.70');
inputVal($('#tShot'), '10.4');
assert(!$('#targetDynamicWrap').textContent.includes('省控线硬门槛'), 'specialty target uses 179/92 专科 cutoff (not 本科 356)');
inputVal($('#tCult'), '120'); // 低于179 -> 应触发专科未过线警告
assert($('#targetDynamicWrap').textContent.includes('专科') && $('#targetDynamicWrap').textContent.includes('179'), 'failing 179 specialty culture line is alerted');

// ============ 5. 双角色：学生界面（资料、三项、文化、目标建议、计算器） ============
$('[data-tab="me"]').click(); // 学生当前不可见 me？学生 tab 含 me，但当前还是 coach -> 点我的进我的页
$('[data-setrole="student"]').click();
assert(window.localStorage.getItem('tixun_role_v1') === 'student', 'role persisted to localStorage');
assert($$('.bottom-nav .nav-item').length === 3, 'student bottom nav has 3 items');
assert($('[data-tab="stuHome"]') && $('[data-tab="calc"]') && $('[data-tab="me"]'), 'student nav has 我的档案/算分/我的');
assert($('#pageTitle').textContent === '我的训练档案', 'student lands on training profile home');
assert($('#headerRoleBtn').textContent === '学生版', 'header role indicator shows 学生版');

// 完善个人资料
$('#stuEditProfileBtn').click();
inputVal($('#pfName'), '李明');
changeVal($('#pfGender'), '男');
inputVal($('#pfSchool'), '安阳二中');
inputVal($('#pfClass'), '高三1班');
$('#pfSave').click();
assert(!$('#pfName'), 'profile modal closed after save');
assert($('#appMain').textContent.includes('李明') && $('#appMain').textContent.includes('安阳二中'), 'profile name & school shown on card');
assert(JSON.parse(window.localStorage.getItem('tixun_student_profile_v1')).name === '李明', 'profile persisted');

// 录入本人三项（独立于教练名单库）
inputVal($('#selfSpS100'), '12.0');
inputVal($('#selfSpJump'), '2.70');
inputVal($('#selfSpShot'), '11.0');
assert($('#selfSpPreview').textContent.includes('专业总分'), 'live sports score preview updates');
$('#selfSpSaveBtn').click();
const selfSpSaved = JSON.parse(window.localStorage.getItem('tixun_self_sports_v1'));
assert(selfSpSaved.length === 1 && selfSpSaved[0].s100 === 12 && selfSpSaved[0].total > 0, 'self sports saved with computed total');
assert($('#appMain').querySelectorAll('[data-spday]').length >= 28, 'self score month calendar rendered');
assert($('#appMain').querySelectorAll('.self-hist-row').length >= 1, 'self sports history row rendered');

// 录入本人文化成绩
inputVal($('#selfCuLabel'), '高三二模');
inputVal($('#selfCuScore'), '430');
$('#selfCuSaveBtn').click();
assert(JSON.parse(window.localStorage.getItem('tixun_self_culture_v1')).length === 1, 'self culture saved');
assert($('#stuTargetAdviceCard').textContent.includes('需提升') && $$('#stuTargetAdviceCard .goal-item-card').length === 3, 'target improvement advice (culture/pro gain + 3 event split) auto generated');

// 学生主页下拉直接切换目标院校（选河南大学）
const targetOpts = Array.from($('#stuHomeTargetSel').options).map(o => o.value);
assert(targetOpts.length > 40, 'student target dropdown grouped options present, got ' + targetOpts.length);
const hnuOpt = $$('#stuHomeTargetSel option').find(o => o.value.indexOf('河南大学||') === 0);
assert(hnuOpt, 'Henan University option found in student target dropdown');
$('#stuHomeTargetSel').value = hnuOpt.value;
$('#stuHomeTargetSel').dispatchEvent(new window.Event('change'));
assert($('#stuTargetAdviceCard').textContent.includes('河南大学'), 'student home target advice switches to selected university');

// 教练名单库没有被学生个人成绩污染
const coachDB = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
assert(coachDB.students.length === 2 && coachDB.scores.length === 1, 'coach roster & scores isolated from student self records');

// 学生界面保留计算器并可一键带入
$('[data-tab="calc"]').click();
const qSub = $('[data-csub="quick"]'); if (qSub) qSub.click();
assert($('#calcMainScore') && $('#calcResultWrap'), 'student calculator renders');
const fillSelf = $('#calcFillSelfBtn');
assert(fillSelf, 'student-only button to import self profile scores in calculator');
fillSelf.click();
assert($('#calcCulture').value === '430' && $('#calcS100').value === '12', 'calculator filled with student self culture & 100m');

// 学生「我的」页可切回教练界面
$('[data-tab="me"]').click();
assert($('#myEditProfileBtn') && $('#myGoData'), 'student My page shows profile & data backup');
$('[data-setrole="coach"]').click();
assert($$('.bottom-nav .nav-item').length === 3 && !$('.bottom-nav [data-tab="calc"]') && $('#pageTitle').textContent === '三项成绩', 'switched back to coach interface (3 tabs, no calc)');

console.log('v3.0 all-in-one verification tests passed.');
