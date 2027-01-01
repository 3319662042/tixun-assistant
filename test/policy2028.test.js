// 2028年河南体育统招“3+1”评分引擎单元测试
const assert = require('assert');
const P = require('../www/policy2028.js');

// 8项专项齐全且顺序正确
assert.strictEqual(P.SPECIALS.length, 8);
assert.deepStrictEqual(P.SPECIALS.map(s => s.key), ['t200', 't400', 't1500', 'long', 'high', 'triple', 'shot', 'javelin']);
assert.strictEqual(P.SPECIALS.some(s => s.maleOnly), true);

// 满分与官方原表一致
assert.strictEqual(P.scoreQuality('s100', 11.45, '男'), 60);
assert.strictEqual(P.scoreQuality('s100', 13.00, '女'), 60);
assert.strictEqual(P.scoreQuality('jump', 2.94, '男'), 60);
assert.strictEqual(P.scoreQuality('shot', 12.50, '男'), 60);
assert.strictEqual(P.scoreQuality('shot', 9.65, '女'), 60);

// 政策官方举例1：男原地推铅球 12.49 米 -> 未达到 12.50(60分)，按下一档 12.40(59.5分)
assert.strictEqual(P.scoreQuality('shot', 12.49, '男'), 59.5);
assert.strictEqual(P.scoreQuality('shot', 12.40, '男'), 59.5);
assert.strictEqual(P.scoreQuality('shot', 12.41, '男'), 59.5);
// 低于最低档阈值记0分（男铅球0分线4.39）
assert.strictEqual(P.scoreQuality('shot', 4.39, '男'), 0);
assert.strictEqual(P.scoreQuality('shot', 3.00, '男'), 0);
// 官方缺印的0.5分档不影响其他档查表：男100米 15.24 -> 1分，15.25 -> 0分
assert.strictEqual(P.scoreQuality('s100', 15.24, '男'), 1);
assert.strictEqual(P.scoreQuality('s100', 15.25, '男'), 0);

// 政策官方举例2：男200米 23"53 (23.53秒) -> 119分（23.54档）
assert.strictEqual(P.scoreSpecial('t200', 23.51, '男'), 120);
assert.strictEqual(P.scoreSpecial('t200', '23"53', '男'), 119);
assert.strictEqual(P.scoreSpecial('t200', 23.53, '男'), 119);

// 田赛空档跳过：跳高 119分是“—”，男跳过1.845米应落到有标准的1.84档(118分)
assert.strictEqual(P.scoreSpecial('high', 1.85, '男'), 120);
assert.strictEqual(P.scoreSpecial('high', 1.845, '男'), 118);
assert.strictEqual(P.scoreSpecial('high', 1.84, '男'), 118);
assert.strictEqual(P.scoreSpecial('high', 1.82, '男') < 118, true);

// 器材/性别列区分
assert.strictEqual(P.scoreSpecial('shot', 12.50, '男'), 120);
assert.strictEqual(P.scoreSpecial('shot', 12.50, '女'), 120); // 专项铅球男女共用12.50满分线
assert.notStrictEqual(P.scoreSpecial('javelin', 40, '男'), P.scoreSpecial('javelin', 40, '女'));

// 女生选男子三级跳：不给专项分且提示 invalid
const bad = P.calc2028({ s100: 12, jump: 2.5, shot: 10, specialKey: 'triple', specialVal: 12 }, '女');
assert.strictEqual(bad.specialInvalid, true);
assert.strictEqual(bad.total, null);

// 总分四舍五入取整（政策：总分合成后小数点后1位四舍五入取整）
// 找一组素质合计带 .5 的输入验证 .5 向上进位
const halfRes = P.calc2028({ s100: 11.45, jump: 2.94, shot: 12.49, specialKey: 't200', specialVal: 23.51 }, '男');
// 60 + 60 + 59.5 + 120 = 299.5 -> 300
assert.strictEqual(halfRes.rawTotal, 299.5);
assert.strictEqual(halfRes.total, 300);

const full = P.calc2028({ s100: 11.45, jump: 2.94, shot: 12.50, specialKey: 't200', specialVal: 23.51 }, '男');
assert.deepStrictEqual({ total: full.total, complete: full.complete, qualitySubtotal: full.qualitySubtotal }, { total: 300, complete: true, qualitySubtotal: 180 });

// 部分录入
const partial = P.calc2028({ s100: 11.45, jump: '', shot: '', specialKey: 't200', specialVal: '' }, '男');
assert.strictEqual(partial.s100, 60);
assert.strictEqual(partial.total, 60);
assert.strictEqual(partial.complete, false);

// 1500米支持“4分14秒”与引号秒数写法
assert.strictEqual(P.toNum('4分14秒'), 254);
assert.strictEqual(P.toNum('4\'14.5'), 254.5);

console.log('policy2028.test.js: all assertions passed');
