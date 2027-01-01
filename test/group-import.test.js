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

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});
const XLSX = window.XLSX;
const $ = s => window.document.querySelector(s);
const sleep = ms => new Promise(r => setTimeout(r, ms));

function assert(cond, msg) {
  if (!cond) { console.error('GROUP TEST FAIL:', msg); process.exit(1); }
}

function makeRosterBuf(rows) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['序号','姓名','性别','班级/组别','备注'], ...rows]), '学生名单');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
}

async function feed(buf) {
  __goRoster();
  $('#btnImportStuExcel').click();
  const inp = $('#hiddenFileInput');
  const f = new window.File([buf], '名单.xlsx');
  Object.defineProperty(inp, 'files', { value: [f], configurable: true });
  inp.dispatchEvent(new window.Event('change'));
  await sleep(80);
}

function addStudent(name, gender, group) {
  $('#btnAddStu').click();
  $('#stuFName').value = name;
  $('#stuFGender').value = gender;
  $('#stuFGroup').value = group;
  $('#stuFOk').click();
}

(async () => {
  __goRoster();
  addStudent('王同名', '男', '一班');
  addStudent('原一班生', '男', '一班');

  // 1) 自定义班级导入：与一班同名的“王同名”不应合并进一班，而是归入“短跑冲刺班”
  const buf1 = makeRosterBuf([[1, '王同名', '男', '二班', ''], [2, '李新', '女', '二班', '']]);
  await feed(buf1);
  assert($('#impGroupChoice'), 'import group selector rendered');
  $('#impGroupChoice').value = '__CUSTOM__';
  $('#impGroupChoice').dispatchEvent(new window.Event('change'));
  assert($('#impGroupCustom').style.display === 'block', 'custom input visible');
  $('#impGroupCustom').value = '短跑冲刺班';
  $('#impOk').click();

  let db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
  assert(db.students.length === 4, '4 students after separate class import, got ' + db.students.length);
  const sameNameStudents = db.students.filter(s => s.name === '王同名');
  assert(sameNameStudents.length === 2, 'same name kept separate in different classes');
  assert(db.students.filter(s => s.group === '短跑冲刺班').length === 2, '2 students assigned to 短跑冲刺班');

  // 2) 选择已有班级导入：一班再追加一名
  await feed(makeRosterBuf([[1, '赵八', '女', '原文件班级X', '']]));
  const opts = Array.from($('#impGroupChoice').options).map(o => ({ v: o.value, t: o.textContent }));
  const existOpt = opts.find(o => o.t.includes('选择已有班级：一班'));
  assert(existOpt, 'existing class 一班 option present');
  $('#impGroupChoice').value = existOpt.v;
  $('#impOk').click();
  db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
  const zhao = db.students.find(s => s.name === '赵八');
  assert(zhao && zhao.group === '一班', '赵八 assigned to existing class 一班');

  // 3) 重命名班级：把“短跑冲刺班”改名为“田径重点班”，学生与原一班不受影响
  $('#btnGroupRename').click();
  const sel = $('#rnOld');
  sel.value = '短跑冲刺班';
  sel.dispatchEvent(new window.Event('change'));
  assert($('#rnNew').value === '短跑冲刺班', 'rename input prefilled');
  $('#rnNew').value = '田径重点班';
  $('#rnOk').click();
  await sleep(30);
  db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
  assert(db.students.filter(s => s.group === '田径重点班').length === 2, '2 students renamed to 田径重点班');
  assert(db.students.filter(s => s.group === '短跑冲刺班').length === 0, 'old class name cleared');
  assert(db.students.filter(s => s.group === '一班').length === 3, '一班 3 students intact');

  console.log('Group import & rename test passed.');
})();

function __goRoster() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const rt = window.document.querySelector('#setTabRoster'); if (rt) rt.click(); }
function __goData() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const dt = window.document.querySelector('#setTabData'); if (dt) dt.click(); }
