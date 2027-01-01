const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const www = path.join(__dirname, '..', 'www');
const html = fs.readFileSync(path.join(www, 'index.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
const { window } = dom;
window.scrollTo = () => {};

['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'].forEach(f => {
  window.eval(fs.readFileSync(path.join(www, f), 'utf8'));
});
const XLSX = window.XLSX;
const $ = s => window.document.querySelector(s);

function assert(cond, msg) {
  if (!cond) { console.error('IMPORT FAIL:', msg); process.exit(1); }
}
const sleep = ms => new Promise(r => setTimeout(r, ms));

// 构造与原表列名完全一致（含换行）的工作簿
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
  ['序号', '姓名', '性别', '班级/组别', '备注'],
  [1, '张一鸣', '男', '高三(2)班', '示例，可删除'],
  [2, '赵六', '男', '高三(2)班', ''],
  [3, '孙七', '女', '高三(3)班', '']
]), '学生名单');
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
  ['日期', '姓名', '性别\n(自动)', '100米\n(秒)', '立定跳远\n(米)', '原地推铅球\n(米)', '100米得分', '跳远得分', '铅球得分', '总分(三项)', '备注'],
  [new Date(2026, 8, 10), '张一鸣', null, 12.1, 2.65, 10.2, null, null, null, null, '示例'],
  ['2026/10/15', '赵六', null, 11.95, 2.72, 10.65, null, null, null, null, ''],
  ['2026/10/15', '孙七', null, 13.32, 2.1, 8.35, null, null, null, null, '冬训测试']
]), '成绩记录');

const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

async function feedFile(type, selector) {
  __goRoster();
  const btn = selector === 'roster' ? $('#btnImportStuExcel') : (__goData(), $('#impScoresBtn'));
  btn.click();
  const inp = $('#hiddenFileInput');
  const f = new window.File([buf], '体育生三项成绩记录表.xlsx');
  Object.defineProperty(inp, 'files', { value: [f], configurable: true });
  inp.dispatchEvent(new window.Event('change'));
  await sleep(80);
}

(async () => {
  await feedFile('roster', 'roster');
  assert($('#impSkipSample'), 'sample skip checkbox shown');
  $('#impOk').click(); // 默认跳过示例，应只导入赵六、孙七
  let db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
  assert(db.students.length === 2 && db.students[0].name === '赵六' && db.students[1].gender === '女', 'roster imported correctly: ' + JSON.stringify(db.students));

  // 导入历史成绩（示例行自动跳过，2条有效成绩）
  await feedFile('scores', 'scores');
  await sleep(50);
  $('#cfOk').click();
  await sleep(50);
  db = JSON.parse(window.localStorage.getItem('tixun_assistant_db_v1'));
  assert(db.scores.length === 2, 'two non-sample score records imported, got ' + db.scores.length);
  const zhao = db.scores.find(r => r.date === '2026-10-15' && getStu(db, r.studentId) === '赵六');
  assert(zhao && zhao.total > 0, '赵六 score computed: ' + JSON.stringify(zhao));
  const sun = db.scores.find(r => r.studentId === db.students.find(s => s.name === '孙七').id);
  assert(sun && sun.s100Score !== null, 'female score computed using female table: ' + JSON.stringify(sun));

  console.log('Excel import test passed. 赵六 total=' + zhao.total + ', 孙七 total=' + sun.total);
})();

function getStu(db, id) { const s = db.students.find(x => x.id === id); return s ? s.name : ''; }

function __goRoster() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const rt = window.document.querySelector('#setTabRoster'); if (rt) rt.click(); }
function __goData() { const hs = window.document.querySelector('#headerSettingsBtn'); if (hs) hs.click(); const dt = window.document.querySelector('#setTabData'); if (dt) dt.click(); }
