// v4.7 专项集成测试（2028 政策 3+1 满分300 + 8 项田径专项 + 学生端精简为个人档案/记录分数/文化分数）
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const SCRIPTS = [
  'vendor/xlsx.full.min.js',
  'scoring-data.js', 'scoring.js',
  'policy2028-data.js', 'policy2028.js',
  'school-data.js', 'university-data.js',
  'vendor/pinyin-match.js', 'app.js'
];

let pass = 0;
function assert(cond, msg) { if (!cond) { console.error('V47 TEST FAIL:', msg); process.exit(1); } pass++; }
function fireInput(w, el, v) { el.value = v; el.dispatchEvent(new w.Event('input', { bubbles: true })); }
function fireChange(w, el, v) { el.value = v; el.dispatchEvent(new w.Event('change', { bubbles: true })); }

function boot(seed, role, profile) {
  const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/', pretendToBeVisual: true });
  const w = dom.window;
  w.scrollTo = () => {};
  w.HTMLElement.prototype.scrollTo = function () {};
  w.URL.createObjectURL = () => 'blob:mock';
  w.URL.revokeObjectURL = () => {};
  w.HTMLAnchorElement.prototype.click = function () {};
  if (seed) w.localStorage.setItem('tixun_assistant_db_v1', JSON.stringify(seed));
  if (role) w.localStorage.setItem('tixun_role_v1', role);
  if (profile) w.localStorage.setItem('tixun_student_profile_v1', JSON.stringify(profile));
  SCRIPTS.forEach(s => w.eval(fs.readFileSync(path.join(www, s), 'utf8')));
  return w;
}

function fillCard(w, card, s100, jump, shot, spKey, spVal) {
  const vals = card.querySelectorAll('.score-val');
  fireInput(w, vals[0], s100); fireInput(w, vals[1], jump); fireInput(w, vals[2], shot);
  const spSel = card.querySelector('.special-key-sel');
  fireChange(w, spSel, spKey);
  fireInput(w, card.querySelector('.special-val-input'), spVal);
}

const today = new Date();
const ds = today.getFullYear() + '-' + String(today.getMonth() + 1).padStart(2, '0') + '-' + String(today.getDate()).padStart(2, '0');
const yest = new Date(today.getTime() - 86400000);
const yds = yest.getFullYear() + '-' + String(yest.getMonth() + 1).padStart(2, '0') + '-' + String(yest.getDate()).padStart(2, '0');

const seed = {
  version: 1,
  students: [
    { id: 's1', name: '张强', gender: '男', group: '高三A班', active: true, specialEvent: '' },
    { id: 's2', name: '李芳', gender: '女', group: '高三A班', active: true, specialEvent: '' },
    { id: 's3', name: '王浩', gender: '男', group: '高三B班', active: true, specialEvent: '' }
  ],
  scores: [
    { id: 'old_today', studentId: 's2', date: ds, s100: 14.2, jump: 2.15, shot: 8.6, s100Score: 41.5, jumpScore: 36, shotScore: 44.5, total: 122, note: '旧今天', createdAt: 1, updatedAt: 1 },
    { id: 'old_yest', studentId: 's2', date: yds, s100: 15.0, jump: 2.0, shot: 8.0, s100Score: 35, jumpScore: 30, shotScore: 35, total: 100, standard: 'legacy', note: '旧昨天', createdAt: 1, updatedAt: 1 }
  ],
  attendance: {},
  groups: ['高三A班', '高三B班']
};

// ============ 一、教练端：2028 录入、8项专项、批量、旧记录保护与转换 ============
const w = boot(seed, 'coach');
const d = w.document;
const $ = s => d.querySelector(s);
const $$ = s => Array.from(d.querySelectorAll(s));
const readDB = () => JSON.parse(w.localStorage.getItem('tixun_assistant_db_v1'));
const cardById = sid => $(`.stu-card[data-card-sid="${sid}"]`);

assert($('#pageTitle').textContent === '体育成绩', 'coach score page title is 体育成绩');
assert($('#batchSpecialSel') && $('#applyBatchSpecialBtn'), 'batch special bar present');
assert($$('.stu-card').length === 3, '3 student cards rendered');

const selOpts = Array.from(cardById('s1').querySelector('.special-key-sel').options);
const optLabels = selOpts.map(o => o.textContent).join('|');
['200米', '400米', '1500米', '跳远', '跳高', '三级跳远', '铅球', '标枪'].forEach(k => assert(optLabels.includes(k), 'has special ' + k));
assert(selOpts.length === 8, 'exactly 8 special options');
assert(!/篮球|足球|排球|武术|体操/.test(optLabels), 'no ball games or wushu');
assert(optLabels.includes('7.26kg'), 'special shot weight 7.26kg shown in option label');
assert(cardById('s2').querySelector('.special-key-sel').options[5].textContent.includes('限男生'), 'female triple option labeled male-only');

// 李芳当天有 legacy 记录：默认卡片按旧标准显示（专项区隐藏），不被强行改成2028
assert(cardById('s2').textContent.includes('旧标准(满分150)') && cardById('s2').querySelector('.score-pill').textContent.startsWith('旧标准 '), 'legacy draft keeps old 150 standard badge & score');
assert(cardById('s2').querySelector('.special-entry-wrap').style.display === 'none', 'legacy draft hides special row until converted');

// 点「转为2028新政录入」把李芳卡片切到2028
cardById('s2').querySelector('.convert-one-2028').click();
assert(cardById('s2').querySelector('.special-entry-wrap').style.display !== 'none', 'convert button reveals special entry row');

// 女生选三级跳：红色提示「女生不可选三级跳」+ 胶囊「专项有误」，保存被跳过且不覆盖原111.5旧记录
fillCard(w, cardById('s2'), '14.2', '2.15', '8.6', 'triple', '9.0');
assert(cardById('s2').querySelector('.score-pill').textContent.includes('专项有误'), 'female triple pill says 专项有误');
assert(cardById('s2').textContent.includes('女生不可选三级跳'), 'female triple inline warning visible');
assert($('#appMain').textContent.includes('1 名女生当前选了「三级跳远」'), 'summary banner warns about 1 female triple');
$('#btnManualSave').click();
const fRecUnchanged = readDB().scores.find(r => r.studentId === 's2' && r.date === ds);
assert(fRecUnchanged && fRecUnchanged.total === 122 && fRecUnchanged.standard !== '2028', 'invalid female triple save skipped, legacy record not overwritten');

// 李芳改选跳远（助跑跳远，5.35m）正常保存为2028
fillCard(w, cardById('s2'), '14.2', '2.15', '8.6', 'long', '5.35');
$('#btnManualSave').click();
const fRec28 = readDB().scores.find(r => r.studentId === 's2' && r.date === ds);
assert(fRec28 && fRec28.standard === '2028' && fRec28.specialKey === 'long' && fRec28.specialVal === 5.35 && fRec28.specialScore != null && Number.isInteger(fRec28.total), 'female converted to 2028 long jump & saved with integer total');
assert(readDB().students.find(s => s.id === 's2').specialEvent === 'long', 'female default special remembered as long');

// 张强：满分素质(180) + 200米23.50秒(120) = 总分300
fillCard(w, cardById('s1'), '11.45', '2.94', '12.5', 't200', '23.50');
assert(cardById('s1').querySelector('.score-pill').textContent.includes('总分 300'), 'male full-mark card shows 总分 300, got ' + cardById('s1').querySelector('.score-pill').textContent);

// 批量专项应用：把本页统一选为 标枪，检查下拉值改变（然后恢复张强专项再手动保存）
fireChange(w, $('#batchSpecialSel'), 'javelin');
$('#applyBatchSpecialBtn').click();
assert(Array.from($$('.stu-card')).every(c => c.querySelector('.special-key-sel').value === 'javelin'), 'batch special applied javelin to all visible cards');
// 张强改回 200米 23.50 后手动保存
fillCard(w, cardById('s1'), '11.45', '2.94', '12.5', 't200', '23.50');
$('#btnManualSave').click();
const rM = readDB().scores.find(r => r.studentId === 's1' && r.date === ds);
assert(rM && rM.standard === '2028' && rM.total === 300 && rM.specialScore === 120 && rM.qualitySubtotal === 180, 'male 2028 record persisted total=300, quality=180, special=120');

// 历史与排行：2028 记录显示分项得分（无 —分 缺漏）与 /300，昨日旧记录仍显示 旧标准150 和 100
$('[data-smode="history"]').click();
const histRows = $$('#histList .hist-card');
const rowTodayM = histRows.find(r => r.textContent.includes('张强') && r.textContent.includes(ds));
assert(rowTodayM && rowTodayM.textContent.includes('总分 300/300') && !rowTodayM.textContent.includes('(—分)') && rowTodayM.textContent.includes('专项得分 120/120'), '2028 history card shows complete item scores');
const rowYestOld = histRows.find(r => r.textContent.includes('旧昨天'));
assert(rowYestOld && rowYestOld.textContent.includes('旧标准150') && rowYestOld.textContent.includes('总分 100') && !rowYestOld.textContent.includes('/300'), 'legacy yesterday record preserved with 100/150 untouched');

// 修改弹窗：点击张强2028历史卡 -> 修改专项为 400米 52.10 -> 保存
rowTodayM.click();
assert($('#editRStandard') && $('#editRStandard').value === '2028', 'edit modal opens with 2028 standard');
assert($('#editRSpecialVal').value === '23.5', 'edit modal pre-fills current specialVal');
fireChange(w, $('#editRSpecialKey'), 't400');
fireInput(w, $('#editRSpecialVal'), '52.10');
assert($('#editRPreview').textContent.includes('总分') && $('#editRPreview').textContent.includes('/300'), 'edit modal live preview recomputes total');
$('#editROK').click();
const rAfterEdit = readDB().scores.find(r => r.studentId === 's1' && r.date === ds);
assert(rAfterEdit && rAfterEdit.specialKey === 't400' && rAfterEdit.specialVal === 52.1 && rAfterEdit.total === Math.floor(rAfterEdit.qualitySubtotal + rAfterEdit.specialScore + 0.5), 'edit modal updates special & recomputes integer total');

// 档案日历改分：打开张强详情 -> 日历编辑专项改为 跳高1.80 保存
$('[data-smode="entry"]').click();
cardById('s1').querySelector('.entry-detail-btn').click();
const calSpVal = $('#modalRoot [id$="spval"]');
const calSpKey = $('#modalRoot [id$="spkey"]');
assert(calSpVal && calSpKey, 'student detail calendar editor exposes special inputs');
// 确认日历当前编辑的是今天（若不是，点今天的格子）
const dateInp = $('#modalRoot [id$="date"]');
if (dateInp && dateInp.value !== ds) {
  const dayBtn = Array.from($('#modalRoot').querySelectorAll('[data-d]')).find(b => b.dataset.d === ds) || Array.from($('#modalRoot').querySelectorAll('.cal-day')).find(c => !c.classList.contains('dim') && c.textContent.trim() === String(Number(ds.slice(8))));
  if (dayBtn) dayBtn.click();
}
fireChange(w, calSpKey, 'high');
fireInput(w, $('#modalRoot [id$="spval"]'), '1.80');
const calSaveBtn = Array.from($('#modalRoot').querySelectorAll('button')).find(b => b.id.endsWith('save') && d.getElementById(b.id.slice(0, -4) + 'spval'));
assert(calSaveBtn, 'calendar save button found');
calSaveBtn.click();
const rAfterCal = readDB().scores.find(r => r.studentId === 's1' && r.date === ds);
assert(rAfterCal && rAfterCal.specialKey === 'high' && rAfterCal.specialVal === 1.8 && rAfterCal.standard === '2028' && rAfterCal.total > 0, 'calendar edit updates specialKey/specialVal & preserves 2028 total');
const closeModalBtn = $('#modalRoot .modal-close') || $('#modalRoot [data-close]');
if (closeModalBtn) closeModalBtn.click();
else w.close && w.close();

// 导出当前结果 Excel：捕获 XLSX.write 验证表头含专项列且第 10 列（index 10）仍是班级/组别
$('[data-smode="history"]').click();
let capturedWb = null;
const origXlsxWrite = w.XLSX.write.bind(w.XLSX);
w.XLSX.write = (wb, opts) => { capturedWb = wb; return origXlsxWrite(wb, opts); };
$('#histExportBtn').click();
w.XLSX.write = origXlsxWrite;
assert(capturedWb, 'hist export produced a workbook');
const aoa = w.XLSX.utils.sheet_to_json(capturedWb.Sheets['成绩记录'], { header: 1, raw: true });
assert(aoa[0].length === 19 && String(aoa[0][10]).includes('班级'), 'export column index 10 remains class/group');
assert(aoa[0].includes('专项项目') && aoa[0].includes('专项成绩') && aoa[0].includes('专项得分') && aoa[0].includes('评分标准'), 'export appends special columns');
const expMaleRow = aoa.find(r => r[1] === '张强');
assert(expMaleRow && expMaleRow[12] === '2028新政策' && expMaleRow[14] === 1.8 && expMaleRow[18] === 300, 'export row contains 2028 standard & 跳高专项成绩1.80');
const expOldRow = aoa.find(r => r[0] === yds);
assert(expOldRow && expOldRow[12] === '旧标准150分', 'export distinguishes legacy old-standard rows');

// ============ 二、学生端：只剩 个人档案 / 记录分数 / 文化分数，无算法与推荐学校 ============
const ws = boot(null, 'student', { name: '陈晓', gender: '女', track: '', school: '郑州一中', className: '高三2班', specialEvent: 'triple' });
const qs = s => ws.document.querySelector(s);
const qas = s => Array.from(ws.document.querySelectorAll(s));

const navItems = qas('#bottomNav .nav-item');
const navTabs = navItems.map(b => b.getAttribute('data-tab'));
assert(navTabs.join(',') === 'stuProfile,stuSports,stuCult,me', 'student bottom nav exact 4 tabs: ' + navTabs.join(','));
assert(navItems.map(b => b.textContent.replace(/\s+/g, '')).join('|').includes('个人档案') && navItems[1].textContent.includes('记录分数') && navItems[2].textContent.includes('文化分数'), 'student nav labels match');
assert(!qs('#stuTargetAdviceCard') && !qs('#stuHomeTargetSel') && !ws.document.querySelector('[data-tab="calc"]'), 'profile has NO target school card & NO calc tab');

// 遍历学生四个底栏页面，确认完全不存在算法计算器、院校库、目标学校推荐卡
['stuProfile', 'stuSports', 'stuCult', 'me'].forEach(t => {
  qs(`#bottomNav [data-tab="${t}"]`).click();
  assert(!qs('#calcMainScore') && !qs('#libListWrap') && !qs('#stuGoCalcBtn') && !qs('#stuTargetAdviceCard') && !qs('#stuHomeTargetSel'), 'tab ' + t + ' clean of algorithm/school recommendation');
});

// 个人档案：编辑资料保存主练专项（女生改成 跳高），姓名/学校展示正常
qs('#bottomNav [data-tab="stuProfile"]').click();
qs('#stuEditProfileBtn').click();
const pfGender = qs('#pfGender');
assert(pfGender.value === '女', 'profile modal prefills gender from saved profile');
qs('#pfSpecial').value = 'high';
qs('#pfSpecial').dispatchEvent(new ws.Event('change', { bubbles: true }));
qs('#pfSave').click();
assert(JSON.parse(ws.localStorage.getItem('tixun_student_profile_v1')).specialEvent === 'high', 'profile saves specialEvent preference');

// 记录分数：女生资料曾残留 triple，页面默认回退为合法专项；手动选三级跳也拦截保存
qs('#bottomNav [data-tab="stuSports"]').click();
assert(qs('#selfSpSpecialKey').value !== 'triple', 'female stale triple preference falls back to valid special');
fireChange(ws, qs('#selfSpSpecialKey'), 'triple');
fireInput(ws, qs('#selfSpSpecialVal'), '11.5');
assert(qs('#selfSpPreview').textContent.includes('仅限男生'), 'female triple preview warns male-only');
qs('#selfSpSaveBtn').click();
assert(JSON.parse(ws.localStorage.getItem('tixun_self_sports_v1') || '[]').length === 0, 'female triple self-score save blocked');

// 改选 400米，填齐素质三项与专项后保存 -> 2028 标准整数总分
fireChange(ws, qs('#selfSpSpecialKey'), 't400');
fireInput(ws, qs('#selfSpS100'), '13.2');
fireInput(ws, qs('#selfSpJump'), '2.3');
fireInput(ws, qs('#selfSpShot'), '9.8');
fireInput(ws, qs('#selfSpSpecialVal'), '58.5');
qs('#selfSpSaveBtn').click();
const spList = JSON.parse(ws.localStorage.getItem('tixun_self_sports_v1'));
assert(spList.length === 1 && spList[0].specialKey === 't400' && spList[0].specialScore != null && Number.isInteger(spList[0].total) && spList[0].standard === '2028' && spList[0].total <= 300, 'self sports 2028 score saved with special & integer total');

// 文化分数：只记录文化成绩并持久化
qs('#bottomNav [data-tab="stuCult"]').click();
assert(qs('#selfCuScore') && !qs('#selfSpS100'), 'culture tab has culture input only');
fireInput(ws, qs('#selfCuLabel'), '期末统考');
fireInput(ws, qs('#selfCuScore'), '468');
qs('#selfCuSaveBtn').click();
const cuList = JSON.parse(ws.localStorage.getItem('tixun_self_culture_v1'));
assert(cuList.length === 1 && cuList[0].score === 468, 'culture score saved to dedicated storage');

// 学生数据与教练库互不污染：教练库未写入学生个人成绩
assert(!ws.localStorage.getItem('tixun_assistant_db_v1') || JSON.parse(ws.localStorage.getItem('tixun_assistant_db_v1')).scores.length === 0, 'coach roster DB unpolluted by student self entries');

console.log('v4.7 integration tests passed (' + pass + ' assertions).');
process.exit(0);
