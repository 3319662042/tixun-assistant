// v4.6 专项测试：按需导出（班级筛选、内容组合、日期范围、快捷导出、文件名、完整备份扩展）
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const root = path.resolve(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'www', 'index.html'), 'utf8');
const SCRIPTS = ['vendor/xlsx.full.min.js', 'scoring-data.js', 'scoring.js', 'policy2028-data.js', 'policy2028.js', 'school-data.js', 'university-data.js', 'vendor/pinyin-match.js', 'app.js'];

function assert(cond, msg) {
  if (!cond) { console.error('V46 EXPORT TEST FAIL:', msg); process.exit(1); }
}
function changeVal(w, el, v) {
  el.value = v;
  el.dispatchEvent(new w.Event('change', { bubbles: true }));
}

const seedDb = {
  version: 1,
  students: [
    { id: 'a1', name: '张三', gender: '男', group: '高三A班', note: 'A1' },
    { id: 'a2', name: '李四', gender: '女', group: '高三A班', note: '' },
    { id: 'b1', name: '王五', gender: '男', group: '高三B班', note: 'B1' },
    { id: 'b2', name: '赵六', gender: '男', group: '高三B班', note: '' },
    { id: 'n1', name: '未分组生', gender: '男', group: '', note: '' }
  ],
  scores: [
    { id: 's1', studentId: 'a1', date: '2026-11-10', s100: 12, jump: 2.5, shot: 10, s100Score: 35, jumpScore: 35, shotScore: 35, total: 105, note: '' },
    { id: 's2', studentId: 'a2', date: '2026-12-10', s100: 14, jump: 2.0, shot: 8, s100Score: 25, jumpScore: 25, shotScore: 25, total: 75, note: '' },
    { id: 's3', studentId: 'b1', date: '2026-12-05', s100: 11.8, jump: 2.7, shot: 11, s100Score: 40, jumpScore: 40, shotScore: 40, total: 120, note: '' },
    { id: 's4', studentId: 'b1', date: '2026-12-20', s100: 11.5, jump: 2.8, shot: 11.5, s100Score: 42, jumpScore: 42, shotScore: 42, total: 126, note: '进步' },
    { id: 's5', studentId: 'b2', date: '2026-12-20', s100: 12.2, jump: 2.6, shot: 10.5, s100Score: 38, jumpScore: 38, shotScore: 38, total: 114, note: '' },
    { id: 's6', studentId: 'n1', date: '2026-12-20', s100: 13, jump: 2.2, shot: 9, s100Score: 30, jumpScore: 30, shotScore: 30, total: 90, note: '' }
  ],
  attendance: {
    '2026-11-10': { a1: { status: '出勤', note: '' } },
    '2026-12-05': { b1: { status: '出勤', note: '' } },
    '2026-12-20': { b1: { status: '请假', note: '感冒' }, b2: { status: '出勤', note: '' } }
  }
};

function boot() {
  const dom = new JSDOM(html, { runScripts: 'outside-only', url: 'https://localhost/' });
  const w = dom.window;
  w.scrollTo = () => {};
  w.HTMLElement.prototype.scrollTo = function () {};
  w.requestAnimationFrame = cb => w.setTimeout(cb, 0);
  w.URL.createObjectURL = () => 'blob:test';
  w.URL.revokeObjectURL = () => {};
  w.localStorage.setItem('tixun_assistant_db_v1', JSON.stringify(seedDb));
  w.localStorage.setItem('tixun_student_profile_v1', JSON.stringify({ name: '学生本人', gender: '男' }));
  w.localStorage.setItem('tixun_self_sports_v1', JSON.stringify([{ id: 'p1', date: '2026-12-20', s100: 12.5 }]));
  SCRIPTS.forEach(f => w.eval(fs.readFileSync(path.join(root, 'www', f), 'utf8')));

  const downloads = [];
  const workbooks = [];
  const origWrite = w.XLSX.write.bind(w.XLSX);
  w.XLSX.write = (wb, opts) => { workbooks.push(wb); return origWrite(wb, opts); };
  w.HTMLAnchorElement.prototype.click = function () { downloads.push(this.download); };
  return { w, downloads, workbooks, rows: (si, name) => w.XLSX.utils.sheet_to_json(si.Sheets[name], { header: 1, defval: '' }) };
}

setTimeout(async () => {
  try {
    const { w, downloads, workbooks, rows } = boot();
    const d = w.document;
    const $ = s => d.querySelector(s);
    const $$ = s => Array.from(d.querySelectorAll(s));

    $('#headerSettingsBtn').click();
    $('#setTabData').click();

    // 1. UI 控件完整渲染
    assert($('#expGroup') && $$('.exp-sheet-check').length === 5, 'class select and 5 content checkboxes rendered');
    assert($('#expStartDate') && $('#expEndDate') && $('#expScopePreview'), 'date range inputs and preview rendered');
    assert($$('#expGroup').length === 1 && $('#expGroup').nextElementSibling.classList.contains('select-trigger'), 'class select uses bottom-sheet trigger');
    assert($('#expScopePreview').textContent.includes('学生 5 人') && $('#expScopePreview').textContent.includes('成绩 6 条'), 'default preview counts all classes');

    // 2. 底部弹窗选择「高三B班」，验证预览联动
    $('#expGroup')._tixunTrigger.click();
    const optB = $$('#selectSheetRoot .sheet-option').find(b => b.textContent.trim() === '高三B班');
    assert(optB, 'bottom sheet offers 高三B班');
    optB.click();
    assert($('#expGroup').value === '高三B班', 'export group changed to 高三B班');
    assert($('#expGroup').nextElementSibling.querySelector('.select-label').textContent === '高三B班', 'visible select label updated');
    assert($('#expScopePreview').textContent.includes('学生 2 人') && $('#expScopePreview').textContent.includes('成绩 3 条'), 'preview filtered to 高三B班 (2 students, 3 scores)');

    // 3. 按班级导出完整 5 表，全部工作表只含该班学生
    const before = workbooks.length;
    $('#expAllBtn').click();
    assert(workbooks.length === before + 1, 'class workbook exported');
    const wb1 = workbooks[workbooks.length - 1];
    assert(wb1.SheetNames.join(',') === '学生名单,成绩记录,个人最好成绩,点名明细,出勤统计', '5 sheets included by default');
    assert(rows(wb1, '学生名单').length === 3 && rows(wb1, '学生名单').slice(1).every(r => r[3] === '高三B班'), 'roster sheet has only 高三B班 students');
    assert(rows(wb1, '成绩记录').length === 4 && rows(wb1, '成绩记录').slice(1).every(r => r[10] === '高三B班'), 'scores sheet has only 高三B班 scores');
    assert(rows(wb1, '点名明细').slice(1).every(r => r[2] === '高三B班'), 'attendance detail only 高三B班');
    assert(rows(wb1, '出勤统计').length === 3, 'attendance summary has 2 students');
    assert(downloads[downloads.length - 1].includes('高三B班'), 'filename contains class name: ' + downloads[downloads.length - 1]);

    // 4. 日期范围过滤（2026-12-15 至 2026-12-31，B班只剩 12-20 两条成绩）
    changeVal(w, $('#expStartDate'), '2026-12-15');
    changeVal(w, $('#expEndDate'), '2026-12-31');
    $('#expAllBtn').click();
    const wb2 = workbooks[workbooks.length - 1];
    assert(rows(wb2, '成绩记录').length === 3 && rows(wb2, '成绩记录').slice(1).every(r => r[0] === '2026-12-20'), 'date range filters scores to 12-20');
    const summaryRows = rows(wb2, '出勤统计');
    assert(summaryRows[1][3] === 0 && summaryRows[1][5] === 1 && summaryRows[2][3] === 1, 'attendance summary respects date range');
    const pbRow = rows(wb2, '个人最好成绩').find(r => r[0] === '王五');
    assert(pbRow[4] === 11.5 && pbRow[5] === 2.8, 'PB computed within selected date range');
    assert(downloads[downloads.length - 1].includes('2026-12-15至2026-12-31'), 'filename includes date range');

    // 5. 快捷导出「仅成绩」不受勾选框影响，仍按班级与日期过滤
    $$('.exp-sheet-check').forEach(c => { c.checked = false; c.dispatchEvent(new w.Event('change', { bubbles: true })); });
    $('#expScoresBtn').click();
    const wb3 = workbooks[workbooks.length - 1];
    assert(wb3.SheetNames.length === 1 && wb3.SheetNames[0] === '成绩记录' && rows(wb3, '成绩记录').length === 3, 'quick score export respects class/date and ignores checkbox combination');

    // 6. 全不勾选时主按钮提示并不导出
    const beforeEmpty = workbooks.length;
    $('#expAllBtn').click();
    assert(workbooks.length === beforeEmpty && $('#toastRoot').textContent.includes('请至少勾选'), 'unchecking all warns and blocks empty export');

    // 7. 日期起止颠倒时拦截
    $$('.exp-sheet-check')[1].checked = true;
    $$('.exp-sheet-check')[1].dispatchEvent(new w.Event('change', { bubbles: true }));
    changeVal(w, $('#expStartDate'), '2026-12-31');
    changeVal(w, $('#expEndDate'), '2026-12-01');
    const beforeInvalid = workbooks.length;
    $('#expAllBtn').click();
    assert(workbooks.length === beforeInvalid && $('#toastRoot').textContent.includes('开始日期不能晚于结束日期'), 'invalid date range blocked with clear toast');

    // 8. 全部日期快捷恢复 + 仅点名快捷导出
    $$('.exp-range-chip').find(c => c.dataset.range === 'all').click();
    assert($('#expStartDate').value === '' && $('#expEndDate').value === '', '全部日期 chip clears dates');
    $('#expAttBtn').click();
    const wb4 = workbooks[workbooks.length - 1];
    assert(wb4.SheetNames.join(',') === '点名明细,出勤统计' && rows(wb4, '点名明细').slice(1).every(r => r[2] === '高三B班'), 'quick attendance export returns detail+summary for selected class');

    // 9. 未分组导出
    changeVal(w, $('#expGroup'), '__NONE__');
    $$('.exp-sheet-check').forEach(c => { if (!c.checked) { c.checked = true; c.dispatchEvent(new w.Event('change', { bubbles: true })); } });
    $('#expAllBtn').click();
    const wb5 = workbooks[workbooks.length - 1];
    assert(rows(wb5, '学生名单').length === 2 && rows(wb5, '学生名单')[1][1] === '未分组生', 'ungrouped (__NONE__) export works');
    assert(downloads[downloads.length - 1].includes('未分组'), 'filename labels 未分组');

    // 10. JSON 完整备份包含学生版个人数据
    let lastBlobParts = null;
    const RealBlob = w.Blob;
    w.Blob = function (parts, opts) { lastBlobParts = parts; return new RealBlob(parts, opts); };
    $('#backupBtn').click();
    w.Blob = RealBlob;
    const backupBlobText = lastBlobParts.join('');
    const backupObj = JSON.parse(backupBlobText);
    assert(Array.isArray(backupObj.students) && backupObj.students.length === 5, 'JSON backup keeps all classes');
    assert(backupObj._studentData && backupObj._studentData.profile.name === '学生本人' && backupObj._studentData.selfSports.length === 1, 'JSON backup includes student profile and self sports records');

    // 10b. 恢复备份：新备份恢复学生个人数据，旧版备份（无 _studentData）也正常恢复
    const runRestore = async (obj) => {
      $('#restoreBtn').click();
      const inp = $('#hiddenFileInput');
      Object.defineProperty(inp, 'files', { value: [new w.File([JSON.stringify(obj)], 'backup.json', { type: 'application/json' })], configurable: true });
      inp.onchange();
      await new Promise(r => setTimeout(r, 40));
      const okBtn = $('#cfOk');
      assert(okBtn, 'restore confirmation modal shown');
      okBtn.click();
      await new Promise(r => setTimeout(r, 40));
    };
    w.localStorage.setItem('tixun_student_profile_v1', JSON.stringify({ name: '临时改动', gender: '女' }));
    await runRestore(backupObj);
    assert(JSON.parse(w.localStorage.getItem('tixun_student_profile_v1')).name === '学生本人', 'restore puts back student profile from _studentData');
    const legacy = JSON.parse(backupBlobText); delete legacy._studentData;
    await runRestore(legacy);
    assert(JSON.parse(w.localStorage.getItem('tixun_assistant_db_v1')).students.length === 5, 'legacy JSON backup without _studentData still restores');

    // 11. 成绩历史页导出按钮显示条数，文件名含筛选班级
    $('[data-tab="scores"]').click();
    $('[data-smode="history"]').click();
    changeVal(w, $('#histGroup'), '高三A班');
    assert($('#histExportBtn').textContent === '导出当前结果(2)', 'history export button shows filtered count 2');
    $('#histExportBtn').click();
    assert(downloads[downloads.length - 1].includes('高三A班'), 'history export filename includes filtered class');

    console.log('v4.6 selective export tests passed (11 scenarios).');
    process.exit(0);
  } catch (e) {
    console.error('v46 test error:', e && e.stack || e);
    process.exit(1);
  }
}, 60);
