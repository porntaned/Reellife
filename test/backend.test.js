// ทดสอบ Code.gs จริงบน mock — รัน: node test/backend.test.js
'use strict';
const assert = require('assert');
const { createEnv } = require('./gas-mock');

let passed = 0; const fails = [];
function t(name, fn) {
  try { fn(); passed++; console.log('  ✓ ' + name); }
  catch (e) { fails.push(name); console.log('  ✗ ' + name + '\n    ' + (e && e.stack || e).split('\n').slice(0, 4).join('\n    ')); }
}
const ok = r => { if (!r.ok) throw new Error('expected ok, got: ' + r.error); return r.data; };
const bad = (r, re) => { if (r.ok) throw new Error('expected error, got ok ' + String(JSON.stringify(r.data)).slice(0, 200)); if (re) assert.match(r.error, re); return r; };
const D1 = '2026-12-05';

/* ---------- ตัวช่วยสร้างสถานการณ์ ---------- */
function boot(env) {
  env.bkk(D1, '08:00');
  const out = env.run('setup()');
  const tmp = out.join('\n').match(/รหัสชั่วคราว: (\S+)/)[1];
  let r = ok(env.call('login', { login: 'Supporter', password: tmp }));
  const admTok = r.token;
  ok(env.call('changePassword', { newPassword: 'adminpass123' }, admTok));
  const groups = ok(env.call('adminGroups', {}, admTok)).items;
  return { tmp, admTok, groups };
}
function mkMember(env, ctx, gi, username, approve = true) {
  const code = ctx.groups[gi].inviteCode;
  const r = ok(env.call('register', { code, username, password: 'password1' }));
  if (approve) {
    const uid = r.me.uid;
    ok(env.call('adminDecideSignup', { uid, approve: true }, ctx.admTok));
  }
  return { token: r.token, uid: r.me.uid, memberId: r.memberId, username };
}
let urlSeq = 0;
const fb = () => 'https://www.facebook.com/reel/' + (100000 + (++urlSeq));

console.log('\n[ติดตั้ง & อัปเกรด]');
t('setup สร้างชีตครบ 12 ชีต + 8 กลุ่ม + Supporter และรันซ้ำได้', () => {
  const env = createEnv();
  const ctx = boot(env);
  const names = env.main.getSheets().map(s => s.getName());
  ['Settings', 'Groups', 'Members', 'Sessions', 'Boards', 'Videos', 'Clicks', 'Visits', 'Proofs', 'Adjustments', 'BoardLog', 'DailyStats'].forEach(n => assert(names.includes(n), n));
  assert.strictEqual(ctx.groups.length, 8);
  const again = env.run('setup()');
  assert.match(again.join(), /มีบัญชี Supporter อยู่แล้ว/);
  assert.strictEqual(ok(env.call('adminGroups', {}, ctx.admTok)).items.length, 8);
  // บอร์ด 01 ของทุกกลุ่มถูกสร้าง
  const boards = env.main.getSheetByName('Boards').rows().slice(1);
  assert.strictEqual(boards.length, 8);
  assert.strictEqual(String(boards[0][1]), D1 + '_01_01');
});

t('อัปเกรดจากชีตเวอร์ชันเดิม: เพิ่มคอลัมน์ต่อท้าย ข้อมูลเดิมไม่หาย ไม่แปลงเป็นตัวเลข', () => {
  const env = createEnv();
  const ss = env.main;
  const sh = ss.insertSheet('Members');
  const oldCols = ['uid', 'memberId', 'username', 'displayName', 'passHash', 'salt', 'role', 'status', 'groupId'];
  sh.getRange(1, 1, 200, 26).setNumberFormat('@');
  sh.getRange(1, 1, 1, oldCols.length).setValues([oldCols]);
  sh.getRange(2, 1, 1, oldCols.length).setValues([['U000777', 'RM-01-00042', '0812345678', '0812345678', 'x', 'y', 'member', 'active', '01']]);
  env.run('setup()');
  const rows = sh.rows();
  assert.strictEqual(rows[0].length >= 20, true);
  assert.deepStrictEqual(rows[0].slice(0, 9), oldCols);
  assert.strictEqual(rows[0][19], 'signupGroupId');
  assert.strictEqual(rows[1][2], '0812345678'); // ยังเป็นข้อความ เลข 0 นำหน้าไม่หาย
  assert.strictEqual(rows[1][8], '01');
});

t('setup ซ่อมช่องที่ Sheets แปลงเป็นตัวเลข/วันที่ (ข้อมูลจากเวอร์ชันก่อน)', () => {
  const env = createEnv(); boot(env);
  const sh = env.main.getSheetByName('Visits');
  sh.appendRow(['2026-12-06', '2026-12-06 20:55:19', 'U000003', '06']); // จำลองบั๊กเดิม
  const raw = sh.rows()[sh.getLastRow() - 1];
  assert(raw[0] instanceof Date || typeof raw[0] === 'object'); assert.strictEqual(raw[3], 6);
  const out = env.run('setup()');
  assert.match(out.join(), /ซ่อม Visits/);
  assert.deepStrictEqual(sh.rows()[sh.getLastRow() - 1], ['2026-12-06', '2026-12-06 20:55:19', 'U000003', '06']);
});

t('setup ปฏิเสธถ้าคอลัมน์ถูกสลับ (กันข้อมูลเพี้ยน)', () => {
  const env = createEnv();
  const sh = env.main.insertSheet('Groups');
  sh.getRange(1, 1, 1, 3).setValues([['name', 'groupId', 'inviteCode']]);
  assert.throws(() => env.run('setup()'), /ห้ามสลับคอลัมน์/);
});

console.log('\n[บัญชีและความปลอดภัย]');
const env = createEnv();
const ctx = boot(env);

t('Supporter ต้องเปลี่ยนรหัสก่อนใช้งาน และเก็บรหัสแบบ hash', () => {
  const e2 = createEnv(); e2.bkk(D1, '08:00');
  const tmp = e2.run('setup()').join('\n').match(/รหัสชั่วคราว: (\S+)/)[1];
  const tok = ok(e2.call('login', { login: 'supporter', password: tmp })).token;
  bad(e2.call('adminOverview', {}, tok), /ตั้งรหัสผ่านใหม่/);
  ok(e2.call('changePassword', { newPassword: 'abcdefgh9' }, tok));
  ok(e2.call('adminOverview', {}, tok));
  const m = e2.main.getSheetByName('Members').rows()[1];
  assert(!m.join('|').includes('abcdefgh9'));
  assert.match(String(m[4]), /^v1\$1000\$[0-9a-f]{64}$/);
});

t('สมัครผ่านโค้ดเชิญ ได้รหัส RM-01-00001 สถานะรออนุมัติ', () => {
  const r = ok(env.call('register', { code: ctx.groups[0].inviteCode, username: 'alice_01', password: 'password1' }));
  assert.strictEqual(r.memberId, 'RM-01-00001');
  assert.strictEqual(r.me.status, 'pending');
  bad(env.call('board', {}, r.token), /รออนุมัติ/);
  ok(env.call('me', {}, r.token));
  const r2 = ok(env.call('register', { code: ctx.groups[1].inviteCode.toLowerCase(), username: 'bob_0002', password: 'password1' }));
  assert.strictEqual(r2.memberId, 'RM-02-00001');
});

t('ตรวจชื่อผู้ใช้/รหัสผ่าน/ชื่อซ้ำ/โค้ดผิด', () => {
  const code = ctx.groups[0].inviteCode;
  bad(env.call('register', { code, username: 'ab', password: 'password1' }), /4–20/);
  bad(env.call('register', { code, username: 'Bad Name', password: 'password1' }), /ภาษาอังกฤษ/);
  bad(env.call('register', { code, username: 'carol', password: 'short' }), /8 ตัว/);
  bad(env.call('register', { code, username: 'alice_01', password: 'password1' }), /มีคนใช้แล้ว/);
  bad(env.call('register', { code: 'ZZZZZZ', username: 'dave1', password: 'password1' }), /โค้ดเชิญ/);
  ok(env.call('inviteInfo', { code }));
});

t('ชื่อผู้ใช้ง่ายๆ แบบ Test1 / รหัส 23456789 ได้ ล็อกอินไม่ต้องตรงตัวพิมพ์', () => {
  const r = ok(env.call('register', { code: ctx.groups[0].inviteCode, username: 'Test1', password: '23456789' }));
  assert.strictEqual(r.me.username, 'Test1');
  bad(env.call('register', { code: ctx.groups[0].inviteCode, username: 'test1', password: '23456789' }), /มีคนใช้แล้ว/);
  ok(env.call('login', { login: 'test1', password: '23456789' }));
  ok(env.call('login', { login: 'TEST1', password: '23456789' }));
});

t('อนุมัติพร้อมเปลี่ยนกลุ่ม → ออกรหัสใหม่ในกลุ่มนั้นทันที', () => {
  const s = ok(env.call('adminSignups', {}, ctx.admTok)).items;
  const alice = s.find(x => x.username === 'alice_01'); const bob = s.find(x => x.username === 'bob_0002');
  ok(env.call('adminDecideSignup', { uid: alice.uid, approve: true }, ctx.admTok));
  const r = ok(env.call('adminDecideSignup', { uid: bob.uid, approve: true, groupId: '03' }, ctx.admTok));
  assert.strictEqual(r.member.memberId, 'RM-03-00001');
  assert.strictEqual(r.member.groupId, '03');
});

t('ล็อกอินด้วยชื่อผู้ใช้หรือรหัส RM ได้ทั้งคู่', () => {
  ok(env.call('login', { login: 'ALICE_01', password: 'password1' }));
  ok(env.call('login', { login: 'rm-01-00001', password: 'password1' }));
});

t('ใส่รหัสผิด 5 ครั้งล็อก 15 นาที แล้วปลดเองได้', () => {
  mkMember(env, ctx, 0, 'locky1');
  for (let i = 1; i <= 4; i++) bad(env.call('login', { login: 'locky1', password: 'wrongpass' }), new RegExp('เหลืออีก ' + (5 - i)));
  bad(env.call('login', { login: 'locky1', password: 'wrongpass' }), /ล็อก/);
  bad(env.call('login', { login: 'locky1', password: 'password1' }), /ล็อก/);
  env.setTime(env.clock.t + 14 * 60000);
  bad(env.call('login', { login: 'locky1', password: 'password1' }), /ล็อก/);
  env.setTime(env.clock.t + 2 * 60000);
  ok(env.call('login', { login: 'locky1', password: 'password1' }));
  env.bkk(D1, '08:00');
});

t('ระงับบัญชี → token เดิมใช้ไม่ได้ทันที / เปิดคืนแล้วล็อกอินใหม่ได้', () => {
  const m = mkMember(env, ctx, 0, 'suspme');
  ok(env.call('me', {}, m.token));
  ok(env.call('adminSetMemberStatus', { uid: m.uid, status: 'suspended' }, ctx.admTok));
  const r = bad(env.call('me', {}, m.token)); assert.strictEqual(r.code, 'AUTH');
  bad(env.call('login', { login: 'suspme', password: 'password1' }), /ระงับ/);
  ok(env.call('adminSetMemberStatus', { uid: m.uid, status: 'active' }, ctx.admTok));
  ok(env.call('login', { login: 'suspme', password: 'password1' }));
});

t('แอดมินรีเซ็ตรหัส → รหัสชั่วคราว บังคับเปลี่ยน token เก่าตาย', () => {
  const m = mkMember(env, ctx, 0, 'forget1');
  const r = ok(env.call('adminResetPassword', { uid: m.uid }, ctx.admTok));
  bad(env.call('me', {}, m.token));
  bad(env.call('login', { login: 'forget1', password: 'password1' }));
  const tok = ok(env.call('login', { login: 'forget1', password: r.tempPassword })).token;
  bad(env.call('board', {}, tok), /ตั้งรหัสผ่านใหม่/);
  ok(env.call('changePassword', { newPassword: 'newpass99' }, tok));
  ok(env.call('board', {}, tok));
});

t('สมาชิกเรียกคำสั่งแอดมินไม่ได้ / token ปลอมไม่ได้', () => {
  const m = mkMember(env, ctx, 0, 'nopriv1');
  bad(env.call('adminOverview', {}, m.token), /ไม่มีสิทธิ์/);
  bad(env.call('adminResetPassword', { uid: 'U000001' }, m.token), /ไม่มีสิทธิ์/);
  assert.strictEqual(bad(env.call('board', {}, 'deadbeef'.repeat(8))).code, 'AUTH');
  bad(env.call('nope', {}, m.token), /ไม่รู้จักคำสั่ง/);
});

t('token หมดอายุหลัง 7 วัน', () => {
  const e3 = createEnv(); const c3 = boot(e3);
  e3.setTime(e3.clock.t + 7 * 86400000 + 60000);
  assert.strictEqual(bad(e3.call('me', {}, c3.admTok)).code, 'AUTH');
});

t('resetSupporterPassword() ออกรหัสชั่วคราวใหม่', () => {
  const e4 = createEnv(); const c4 = boot(e4);
  const tmp = e4.run('resetSupporterPassword()');
  bad(e4.call('me', {}, c4.admTok));
  ok(e4.call('login', { login: 'Supporter', password: tmp }));
});

console.log('\n[สมัคร/เข้าด้วย LINE]');
t('ยังไม่ตั้งค่า LINE → ปฏิเสธ; ตั้งค่าแล้ว config ส่ง liffId', () => {
  assert.strictEqual(ok(env.call('config')).liffId, '2013001621-EEHH2F9v'); // ค่าเริ่มต้นจาก setup()
  ok(env.call('adminSaveSettings', { settings: { liffId: '', lineChannelId: '' } }, ctx.admTok));
  assert.strictEqual(bad(env.call('lineLogin', { idToken: 'tok:Uaaa:Nok' })).code, 'LINE_OFF');
  bad(env.call('adminSaveSettings', { settings: { liffId: 'abc' } }, ctx.admTok), /ไม่ถูกต้อง/);
  ok(env.call('adminSaveSettings', { settings: { liffId: '2001234567-AbCdEfGh', lineChannelId: '2001234567' } }, ctx.admTok));
  assert.strictEqual(ok(env.call('config')).liffId, '2001234567-AbCdEfGh');
});
let lineTok;
t('สมัครด้วย LINE: ต้องมีโค้ดเชิญ, ได้ RM ทันที, ชื่อ = ชื่อ LINE, รออนุมัติ', () => {
  assert.strictEqual(bad(env.call('lineLogin', { idToken: 'tok:U1234567890abcdef1234567890abcdef:น้องมะลิ' })).code, 'NEED_INVITE');
  const r = ok(env.call('lineLogin', { idToken: 'tok:U1234567890abcdef1234567890abcdef:น้องมะลิ 🌸', code: ctx.groups[1].inviteCode }));
  assert.strictEqual(r.created, true); assert.match(r.memberId, /^RM-02-\d{5}$/);
  assert.strictEqual(r.me.username, 'น้องมะลิ 🌸'); assert.strictEqual(r.me.status, 'pending');
  assert.strictEqual(r.me.hasPassword, false); assert.strictEqual(r.me.lineLinked, true);
  lineTok = r.token;
  // เข้าซ้ำด้วย LINE เดิม → บัญชีเดิม ไม่สร้างใหม่ (แม้ส่งโค้ดกลุ่มอื่น)
  const r2 = ok(env.call('lineLogin', { idToken: 'tok:U1234567890abcdef1234567890abcdef:น้องมะลิ', code: ctx.groups[0].inviteCode }));
  assert.strictEqual(r2.created, false); assert.strictEqual(r2.me.memberId, r.memberId);
});
t('LINE: token หมดอายุ/ปลอม/ช่องทางไม่ตรง ถูกปฏิเสธ', () => {
  assert.strictEqual(bad(env.call('lineLogin', { idToken: 'expired', code: ctx.groups[0].inviteCode })).code, 'LINE_EXPIRED');
  assert.strictEqual(bad(env.call('lineLogin', { idToken: 'forged', code: ctx.groups[0].inviteCode })).code, 'LINE_FAIL');
  assert.strictEqual(bad(env.call('lineLogin', { idToken: 'tok:Uzzz:X:9999999999', code: ctx.groups[0].inviteCode })).code, 'LINE_FAIL');
});
t('LINE: อนุมัติแล้วใช้งานได้ / ตั้งรหัสสำรองได้โดยไม่ต้องรู้รหัสเดิม / ล็อกอินด้วย RM+รหัสสำรอง', () => {
  const uid = ok(env.call('me', {}, lineTok)).me.uid;
  ok(env.call('adminDecideSignup', { uid, approve: true }, ctx.admTok));
  ok(env.call('board', {}, lineTok));
  const me = ok(env.call('changePassword', { newPassword: 'backup123' }, lineTok)).me;
  assert.strictEqual(me.hasPassword, true);
  ok(env.call('login', { login: me.memberId, password: 'backup123' }));
  ok(env.call('login', { login: me.loginName, password: 'backup123' }));
  // มีรหัสแล้ว → เปลี่ยนครั้งต่อไปต้องใส่รหัสเดิม
  bad(env.call('changePassword', { newPassword: 'another12' }, lineTok), /รหัสผ่านเดิม/);
});
t('LINE: ระงับแล้วเข้าด้วย LINE ไม่ได้ / ผูก LINE กับบัญชีรหัสผ่านเดิม / ห้ามผูกซ้ำ', () => {
  const m = mkMember(env, ctx, 0, 'linkme1');
  ok(env.call('linkLine', { idToken: 'tok:Ulinkme0000000000000000000000001:Link Me' }, m.token));
  const r = ok(env.call('lineLogin', { idToken: 'tok:Ulinkme0000000000000000000000001:Link Me' }));
  assert.strictEqual(r.me.memberId, m.memberId);
  const m2 = mkMember(env, ctx, 0, 'linkme2');
  bad(env.call('linkLine', { idToken: 'tok:Ulinkme0000000000000000000000001:Link Me' }, m2.token), /ผูกกับรหัส/);
  ok(env.call('adminSetMemberStatus', { uid: m.uid, status: 'suspended' }, ctx.admTok));
  bad(env.call('lineLogin', { idToken: 'tok:Ulinkme0000000000000000000000001:Link Me' }), /ระงับ/);
  ok(env.call('adminSetMemberStatus', { uid: m.uid, status: 'active' }, ctx.admTok));
});

console.log('\n[ลงลิงก์]');
const E = createEnv(); const C = boot(E);
const D2 = '2026-12-06';
E.bkk(D1, '09:00');
const g1 = []; for (let i = 0; i < 60; i++) g1.push(mkMember(E, C, 0, 'ga' + String(i).padStart(3, '0')));
const g2 = []; for (let i = 0; i < 5; i++) g2.push(mkMember(E, C, 1, 'gb' + String(i).padStart(3, '0')));
const lazy = mkMember(E, C, 0, 'lazy01');
const ghost = mkMember(E, C, 0, 'ghost01');
const post = (m, extra) => ok(E.call('postClip', Object.assign({ url: fb(), productName: 'สินค้าทดสอบ ' + m.username + ' เสื้อยืดคอกลม Oversize' }, extra || {}), m.token));

t('ลิงก์ผิดรูปแบบถูกปฏิเสธ, รับ Facebook/IG ได้, ลงก่อน 18:00 = บอร์ดวันนี้', () => {
  const m = g1[0];
  bad(E.call('postClip', { url: 'https://shopee.co.th/abc', productName: 'สินค้า ทดสอบ ยาวพอ' }, m.token), /Facebook หรือ Instagram/);
  bad(E.call('postClip', { url: 'https://www.instagram.com/someuser/', productName: 'สินค้า ทดสอบ ยาวพอ' }, m.token), /Facebook หรือ Instagram/);
  bad(E.call('postClip', { url: fb(), productName: '' }, m.token), /ชื่อสินค้า/);
  const r = ok(E.call('postClip', { url: 'ดูนี่ https://www.facebook.com/reel/999001?mibextid=abc', productName: 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว' }, m.token));
  assert.strictEqual(r.boardName, 'บอร์ด 01 - 05/12/2569'); assert.strictEqual(r.date, D1); assert.strictEqual(r.warning, '');
  const ig = ok(E.call('postClip', { url: 'https://www.instagram.com/reel/C1abcDEF/', productName: 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว' }, m.token));
  assert.strictEqual(ig.boardName, r.boardName); assert.strictEqual(ig.slot, '2');
  const vids = E.main.getSheetByName('Videos').rows();
  assert.strictEqual(vids[2][7], 'instagram'); assert.strictEqual(vids[2][15], D1);
});

t('ลงได้ 2 ลิงก์/วัน บอร์ดเดียวกัน, ลิงก์ซ้ำถูกปฏิเสธ', () => {
  bad(E.call('postClip', { url: fb(), productName: 'ลิงก์ที่สาม ยาวพอ' }, g1[0].token), /ครบ 2 ลิงก์/);
  bad(E.call('postClip', { url: 'https://m.facebook.com/reel/999001/', productName: 'อะไรก็ได้ ยาวพอ' }, g1[1].token), /มีคนลงไว้แล้ว/);
  const u = fb(); ok(E.call('postClip', { url: u, productName: 'ครีมกันแดด SPF50 PA++++ 50ml' }, g1[1].token));
  bad(E.call('postClip', { url: u, productName: 'ครีมกันแดด SPF50 PA++++ 50ml' }, g1[1].token), /ลงลิงก์นี้ไปแล้ว/);
});

t('ชื่อสั้นเตือน / กันสูตร Sheets', () => {
  assert.match(post(g1[2], { productName: 'เสื้อ' }).warning, /สั้นผิดปกติ/);
  post(g1[3], { productName: '=HYPERLINK("http://x","y") สินค้าแปลก' });
  assert.strictEqual(ok(E.call('board', {}, g1[3].token)).myPosts[0].productName, '=HYPERLINK("http://x","y") สินค้าแปลก');
});

t('บอร์ดละ 55 คน: คนที่ 56 ไปบอร์ด 02 แต่คนในบอร์ด 01 ยังลงลิงก์ที่ 2 ในบอร์ดเดิมได้', () => {
  for (let i = 4; i < 55; i++) assert.match(post(g1[i]).boardName, /บอร์ด 01/, 'i=' + i);
  const r = post(g1[55]); assert.strictEqual(r.boardName, 'บอร์ด 02 - 05/12/2569');
  assert.match(post(g1[10]).boardName, /บอร์ด 01/); // ลิงก์ที่ 2 ของคนในบอร์ด 01
  const b = ok(E.call('board', {}, g1[55].token));
  assert.deepStrictEqual(b.groupBoards.map(x => [x.members, x.cap]), [[55, 55], [1, 55]]);
  assert.strictEqual(b.boards[0].name, 'บอร์ด 02 - 05/12/2569');
});

t('คลิปแอดมินเลือกกลุ่มได้ (ทุกกลุ่ม / เฉพาะกลุ่ม) และไม่นับในเกณฑ์', () => {
  const all = ok(E.call('adminPost', { url: fb(), productName: 'คลิปแอดมิน ทุกกลุ่ม ครีมกันแดด' }, C.admTok));
  assert.strictEqual(all.scope, 'ทุกกลุ่ม'); assert.strictEqual(all.date, D1);
  ok(E.call('adminPost', { url: fb(), productName: 'คลิปแอดมิน เฉพาะกลุ่ม 2', groupId: '02' }, C.admTok));
  post(g2[0]);
  const b1 = ok(E.call('board', {}, g1[20].token)).boards[0];
  const b2 = ok(E.call('board', {}, g2[0].token)).boards[0];
  assert.strictEqual(b1.clips.filter(c => c.isAdmin).length, 1);
  assert.strictEqual(b2.clips.filter(c => c.isAdmin).length, 2);
  assert.strictEqual(b1.progress.target, 56); // 57 ลิงก์ในบอร์ด 01 − ของตัวเอง 1
  assert.strictEqual(b2.progress.target, 0);
});

t('ไม่ส่งลิงก์ของคนอื่นมาตอนโหลดบอร์ด', () => {
  const b = ok(E.call('board', {}, g1[30].token));
  assert(!/url/.test(JSON.stringify(b.boards[0].clips)));
  const own = b.myPosts[0].url;
  assert(!/facebook\.com\/reel|instagram\.com\/reel/.test(JSON.stringify(b).split(own).join('')));
});

console.log('\n[ดูคลิปและนับคลิก]');
let homeClips;
t('กดดู → บันทึกก่อนแล้วคืนลิงก์ / คลิกซ้ำ / คัดลอก / เก็บวันของบอร์ด', () => {
  const m = g1[11];
  homeClips = ok(E.call('board', {}, m.token)).boards[0].clips;
  const v = homeClips.find(c => !c.isAdmin);
  const r = ok(E.call('openClip', { videoId: v.videoId }, m.token));
  assert.match(r.url, /^https:\/\//); assert.strictEqual(r.date, D1);
  ok(E.call('openClip', { videoId: v.videoId }, m.token));
  ok(E.call('openClip', { videoId: v.videoId, channel: 'copy' }, m.token));
  const b = ok(E.call('board', {}, m.token)).boards[0];
  assert.strictEqual(b.progress.viewed, 1);
  assert.strictEqual(b.clips.find(c => c.videoId === v.videoId).clicks, 3);
  const last = E.main.getSheetByName('Clicks').rows().pop();
  assert.strictEqual(last[6], 'copy'); assert.strictEqual(last[4], '01'); assert.strictEqual(last[7], D1);
});

t('สมาชิกดูได้ว่าคลิปของตัวเองมีคนดูกี่คน และคลิปที่ดูแล้วมีเวลาที่ดูล่าสุด', () => {
  const owner = g1[12];
  const st = ok(E.call('myClipStats', {}, owner.token)).items;
  assert.strictEqual(st.length, 1); assert.strictEqual(st[0].audience, 54); const before = st[0].viewers;
  ok(E.call('openClip', { videoId: st[0].videoId }, g1[40].token));
  ok(E.call('openClip', { videoId: st[0].videoId }, g1[40].token)); // กดซ้ำไม่นับเพิ่ม
  E.setTime(E.clock.t + 61000);
  assert.strictEqual(ok(E.call('myClipStats', {}, owner.token)).items[0].viewers, before + 1);
  const c = ok(E.call('board', {}, g1[40].token)).boards[0].clips.find(x => x.videoId === st[0].videoId);
  assert.match(c.lastAt, /^2026-12-05 \d\d:\d\d:\d\d$/);
  assert.strictEqual(ok(E.call('board', {}, g1[40].token)).boards[0].clips.find(x => !x.clicks).lastAt, '');
});

t('ห้ามกดคลิปบอร์ดอื่น / กลุ่มอื่น / ของตัวเอง / ก่อนลงลิงก์ / คลิปแอดมินของกลุ่มอื่น', () => {
  const v1 = homeClips.find(c => !c.isAdmin);
  bad(E.call('openClip', { videoId: v1.videoId }, g1[55].token), /เฉพาะคลิปในบอร์ดของคุณ/);
  bad(E.call('openClip', { videoId: v1.videoId }, lazy.token), /ลงลิงก์ของคุณก่อน/);
  bad(E.call('openClip', { videoId: v1.videoId }, g2[0].token), /เฉพาะคลิปในบอร์ดของคุณ/);
  const mine = ok(E.call('board', {}, g1[12].token)).myPosts[0].videoId;
  bad(E.call('openClip', { videoId: mine }, g1[12].token), /คลิปของคุณเอง/);
  const g2only = ok(E.call('board', {}, g2[0].token)).boards[0].clips.find(c => c.isAdmin && /กลุ่ม 2/.test(c.productName));
  bad(E.call('openClip', { videoId: g2only.videoId }, g1[12].token), /เฉพาะคลิปในบอร์ดของคุณ/);
  ok(E.call('openClip', { videoId: g2only.videoId }, g2[0].token));
});

t('สมาชิกแก้ได้ก่อนตัดรอบ (ลิงก์เฉพาะยังไม่มีคนกด) / แอดมินแก้และลบได้ทุกเมื่อ', () => {
  const m = g1[13];
  const my = ok(E.call('board', {}, m.token)).myPosts[0];
  ok(E.call('editClip', { videoId: my.videoId, productName: 'ชื่อใหม่ที่แก้แล้ว ยาวพอ' }, m.token));
  ok(E.call('editClip', { videoId: my.videoId, url: fb() }, m.token));
  ok(E.call('openClip', { videoId: my.videoId }, g1[14].token));
  bad(E.call('editClip', { videoId: my.videoId, url: fb() }, m.token), /แก้ลิงก์ไม่ได้/);
  bad(E.call('editClip', { videoId: my.videoId, productName: 'โดนแก้โดยคนอื่น' }, g1[14].token), /เฉพาะคลิปของตัวเอง/);
  ok(E.call('editClip', { videoId: my.videoId, url: fb(), productName: 'แอดมินแก้ให้ ยาวพอ', date: D1 }, C.admTok));
  assert.strictEqual(ok(E.call('board', {}, m.token)).myPosts[0].productName, 'แอดมินแก้ให้ ยาวพอ');
  assert(ok(E.call('adminBoardLog', {}, C.admTok)).items.some(x => x.action === 'editClip'));
});

t('ดูคลิปเพื่อนครบทุกคลิป → ผ่านเกณฑ์ (คลิปแอดมินไม่นับ)', () => {
  const m = g1[20];
  const b = ok(E.call('board', {}, m.token)).boards[0];
  b.clips.filter(c => !c.isAdmin).forEach(c => ok(E.call('openClip', { videoId: c.videoId }, m.token)));
  const b2 = ok(E.call('board', {}, m.token)).boards[0];
  assert.deepStrictEqual([b2.progress.viewed, b2.progress.target, b2.progress.missing], [56, 56, 0]);
});

console.log('\n[หลักฐานการดู]');
t('หลักฐาน: ตัดอีโมจิ/ช่องว่าง/วงเล็บ/... แล้วผ่านอัตโนมัติ', () => {
  const T = (a, b) => E.run(`matchName_(${JSON.stringify(a)}, ${JSON.stringify(b)})`);
  assert(T('🔥 เสื้อยืด Oversize (ผ้าคอตตอน) 100% สีขาว...', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว').ok);
  assert(T('เสื้อยืด Oversize ผ้าคอตตอน', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว ไซส์ใหญ่').ok);
  assert(T('ABCDEFGHIJKLMNOPQRSTUVWXYZ แตกต่าง', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ ไม่เหมือน เลย ทั้งหมด').ok);
  assert(!T('กระเป๋าหนังแท้', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว').ok);
  assert(!T('ab', 'abc def ghi').ok);
});
t('ส่งหลักฐาน: ต้องกดดูก่อน / ผ่านอัตโนมัติ / เข้าคิว / ส่งซ้ำไม่ได้ / แอดมินตัดสิน', () => {
  const m = g1[30];
  const clips = ok(E.call('board', {}, m.token)).boards[0].clips.filter(c => !c.isAdmin);
  const [a, b2] = clips;
  bad(E.call('submitProof', { videoId: a.videoId, text: a.productName }, m.token), /กดดูคลิปก่อน/);
  ok(E.call('openClip', { videoId: a.videoId }, m.token)); ok(E.call('openClip', { videoId: b2.videoId }, m.token));
  assert.strictEqual(ok(E.call('submitProof', { videoId: a.videoId, text: '✨ ' + a.productName + ' ...' }, m.token)).status, 'auto');
  bad(E.call('submitProof', { videoId: a.videoId, text: a.productName }, m.token), /ส่งหลักฐานคลิปนี้แล้ว/);
  assert.strictEqual(ok(E.call('submitProof', { videoId: b2.videoId, text: 'ไม่ตรงกันเลยสักนิด zzzz' }, m.token)).status, 'pending');
  const q = ok(E.call('adminProofs', {}, C.admTok)).items;
  assert.strictEqual(q.length, 1); assert.strictEqual(q[0].expected, b2.productName);
  const st = () => ok(E.call('board', {}, m.token)).boards[0].clips.find(c => c.videoId === b2.videoId).proof;
  assert.strictEqual(st(), 'pending');
  ok(E.call('adminDecideProof', { proofId: q[0].proofId, approve: false }, C.admTok));
  assert.strictEqual(st(), 'rejected', 'บอร์ดเห็นผลตัดสินทันที (cache หลักฐาน)');
  assert.strictEqual(ok(E.call('submitProof', { videoId: b2.videoId, text: b2.productName }, m.token)).status, 'auto');
  assert.strictEqual(st(), 'auto');
});

console.log('\n[สรุปผล & แอดมิน]');
t('สถานะรายวันถูกต้อง', () => {
  const c = ok(E.call('board', {}, g1[21].token)).boards[0].clips.filter(x => !x.isAdmin);
  c.slice(0, 3).forEach(x => ok(E.call('openClip', { videoId: x.videoId }, g1[21].token)));
  ok(E.call('board', {}, lazy.token));
  const r = ok(E.call('adminMembersToday', { groupId: '01' }, C.admTok));
  const st = u => r.rows.find(x => x.uid === u.uid).status;
  assert.strictEqual(st(g1[20]), 'ผ่านเกณฑ์'); assert.strictEqual(st(g1[21]), 'ดูไม่ครบ');
  assert.strictEqual(st(g1[22]), 'ลงคลิปแต่ไม่ช่วย'); assert.strictEqual(st(lazy), 'ยังไม่ลงคลิป'); assert.strictEqual(st(ghost), 'ไม่เข้าเลย');
  assert.strictEqual(st(g1[55]), 'ผ่านเกณฑ์'); // บอร์ด 02 มีแค่ตัวเอง → ไม่มีคลิปเพื่อนต้องดู
  assert.strictEqual(r.rows.find(x => x.uid === g1[21].uid).missing, 53);
});

t('ยอดไม่ปนข้ามกลุ่ม: คลิปแอดมินแยกยอดตามกลุ่มคนกด', () => {
  const adminClip = ok(E.call('board', {}, g1[20].token)).boards[0].clips.find(c => c.isAdmin);
  ok(E.call('openClip', { videoId: adminClip.videoId }, g1[20].token));
  ok(E.call('openClip', { videoId: adminClip.videoId }, g2[0].token)); ok(E.call('openClip', { videoId: adminClip.videoId }, g2[0].token));
  const d = ok(E.call('adminVideo', { videoId: adminClip.videoId }, C.admTok));
  const by = Object.fromEntries(d.byGroup.map(x => [x.groupId, x]));
  assert.strictEqual(by['02'].total, 2); assert.strictEqual(by['02'].unique, 1); assert.strictEqual(by['01'].unique, 1);
  assert(ok(E.call('adminVideo', { videoId: adminClip.videoId, groupId: '02' }, C.admTok)).clickers.every(c => c.groupId === '02'));
});

t('รายคลิป / ปรับยอด+ยกเลิก / พักคลิปแล้วเกณฑ์ลด / แอดมินลบลิงก์สมาชิก', () => {
  const v = homeClips.find(c => !c.isAdmin);
  const x = ok(E.call('adminVideo', { videoId: v.videoId }, C.admTok)).video;
  assert.strictEqual(x.repeat, x.total - x.unique); assert.strictEqual(x.notYet, x.audience - x.unique);
  const before = E.main.getSheetByName('Clicks').getLastRow();
  bad(E.call('adminAdjust', { videoId: v.videoId, delta: 5, reason: '' }, C.admTok), /เหตุผล/);
  const a = ok(E.call('adminAdjust', { videoId: v.videoId, delta: 5, reason: 'คนกดผ่านมือถือคนอื่น' }, C.admTok));
  assert.strictEqual(ok(E.call('adminVideo', { videoId: v.videoId }, C.admTok)).video.adjusted, x.total + 5);
  assert.strictEqual(E.main.getSheetByName('Clicks').getLastRow(), before);
  ok(E.call('adminUndoAdjust', { adjId: a.adjId }, C.admTok));
  const m = g1[25]; const b0 = ok(E.call('board', {}, m.token)).boards[0];
  const pv = b0.clips.find(c => !c.isAdmin);
  ok(E.call('adminSetVideoStatus', { videoId: pv.videoId, status: 'paused' }, C.admTok));
  assert.strictEqual(ok(E.call('board', {}, m.token)).boards[0].progress.target, b0.progress.target - 1);
  bad(E.call('openClip', { videoId: pv.videoId }, m.token), /พักหรือลบ/);
  ok(E.call('adminSetVideoStatus', { videoId: pv.videoId, status: 'active' }, C.admTok));
});

t('หน้าแอดมิน: ภาพรวม/บอร์ด/สมาชิก/กลุ่ม/ตั้งค่า', () => {
  const ov = ok(E.call('adminOverview', { groupId: '01' }, C.admTok));
  assert.strictEqual(ov.hourly.length, 24); assert(ov.hourly[9] > 0); assert.strictEqual(ov.postDate, D1);
  const bs = ok(E.call('adminBoards', { groupId: '01' }, C.admTok));
  assert.strictEqual(bs.boards.length, 2); assert.strictEqual(bs.adminClips.length, 1);
  assert.strictEqual(bs.boards[0].members, 55); assert.strictEqual(bs.boards[0].clips.length, 57);
  assert.strictEqual(ok(E.call('adminBoards', {}, C.admTok)).adminClips.length, 2);
  assert.strictEqual(ok(E.call('adminMembers', { q: 'ga00' }, C.admTok)).items.length, 10);
  const st = ok(E.call('adminSaveSettings', { settings: { siteUrl: 'https://porntaned.github.io/Reellife/', lockDays: '5' } }, C.admTok));
  assert.strictEqual(st.settings.maxMembers, '55');
  bad(E.call('adminSaveSettings', { settings: { postUntil: '25:00' } }, C.admTok), /ไม่ถูกต้อง/);
  const g = ok(E.call('adminCreateGroup', { name: 'กลุ่มพิเศษ' }, C.admTok)).group; assert.strictEqual(g.groupId, '09');
});

console.log('\n[ตัดรอบ 18:00 / บอร์ดพรุ่งนี้ / ปลดล็อก]');
t('17:59 ยังเป็นของวันนี้ / ตั้งแต่ 18:00 ลงลิงก์ของพรุ่งนี้ และแก้ลิงก์ของวันนี้ไม่ได้', () => {
  E.bkk(D1, '17:59');
  assert.strictEqual(post(g1[56]).date, D1);
  E.bkk(D1, '18:01');
  const my = ok(E.call('board', {}, g1[11].token)).myPosts.find(p => p.date === D1);
  bad(E.call('editClip', { videoId: my.videoId, productName: 'แก้หลังตัดรอบ' }, g1[11].token), /เลยเวลา/);
  const b = ok(E.call('board', {}, lazy.token));
  assert.strictEqual(b.post.date, D2); assert.strictEqual(b.post.canPost, true); // ไม่ได้ลงวันนี้ → ไม่มีเงื่อนไข
  const r = post(lazy); assert.strictEqual(r.date, D2); assert.strictEqual(r.boardName, 'บอร์ด 01 - 06/12/2569');
});

t('ดูบอร์ดวันนี้ไม่ครบ → ลงลิงก์พรุ่งนี้ไม่ได้ (บอกจำนวนที่ขาด) / ดูครบแล้วลงได้', () => {
  const m = g1[21];
  const b = ok(E.call('board', {}, m.token));
  assert.strictEqual(b.post.gate.code, 'GATE'); assert.strictEqual(b.post.gate.missing, 53); assert.strictEqual(b.post.canPost, false);
  const e = bad(E.call('postClip', { url: fb(), productName: 'ยังดูไม่ครบ สินค้า' }, m.token), /เหลือ 53 คลิป/); assert.strictEqual(e.code, 'GATE');
  b.boards[0].clips.filter(c => !c.isAdmin && !c.clicks).forEach(c => ok(E.call('openClip', { videoId: c.videoId }, m.token)));
  assert.strictEqual(post(m).date, D2);
});

t('ช่วงเย็นเห็น 2 บอร์ด: วันนี้ + พรุ่งนี้ ดูบอร์ดพรุ่งนี้ได้ทันที คลิกนับเป็นของพรุ่งนี้', () => {
  post(g1[20]); // ดูครบแล้วตั้งแต่ก่อนหน้า
  const b = ok(E.call('board', {}, g1[20].token));
  assert.deepStrictEqual(b.boards.map(x => x.date), [D1, D2]);
  const tmr = b.boards[1]; const v = tmr.clips.find(c => !c.isAdmin);
  assert(v, 'มีคลิปเพื่อนในบอร์ดพรุ่งนี้');
  assert.strictEqual(ok(E.call('openClip', { videoId: v.videoId }, g1[20].token)).date, D2);
  const last = E.main.getSheetByName('Clicks').rows().pop();
  assert.strictEqual(last[0], D1); assert.strictEqual(last[7], D2);
  assert.strictEqual(ok(E.call('adminMembersToday', { date: D2, groupId: '01' }, C.admTok)).rows.find(x => x.uid === g1[20].uid).viewed, 1);
  // แอดมินลงคลิปของพรุ่งนี้ได้
  const a = ok(E.call('adminPost', { url: fb(), productName: 'คลิปแอดมินของพรุ่งนี้', date: D2 }, C.admTok));
  assert.strictEqual(a.date, D2);
});

t('บอร์ดวันนี้ดูได้ถึง 23:59 แล้วปิด', () => {
  E.bkk(D1, '23:59');
  const c = ok(E.call('board', {}, g1[40].token)).boards[0].clips.find(x => !x.isAdmin);
  ok(E.call('openClip', { videoId: c.videoId, date: D1 }, g1[40].token));
  E.bkk(D2, '00:01');
  bad(E.call('openClip', { videoId: c.videoId, date: D1 }, g1[40].token), /หมดเวลา/);
});

t('ปิดรับ/เปิดรับลิงก์ชั่วคราว และแก้จำนวนคนต่อบอร์ด', () => {
  E.bkk(D2, '09:00');
  ok(E.call('board', {}, g2[1].token));
  ok(E.call('adminBoardControl', { op: 'close', scope: 'group', groupId: '02' }, C.admTok));
  assert.strictEqual(ok(E.call('board', {}, g2[1].token)).post.open, false, 'บอร์ดเห็นการปิดทันที (cache บอร์ด)');
  bad(E.call('postClip', { url: fb(), productName: 'ลองตอนปิด สินค้า' }, g2[1].token), /ปิดรับลิงก์/);
  ok(E.call('adminBoardControl', { op: 'reopen', scope: 'group', groupId: '02' }, C.admTok));
  assert.strictEqual(ok(E.call('board', {}, g2[1].token)).post.open, true);
  ok(E.call('postClip', { url: fb(), productName: 'เปิดแล้ว สินค้า' }, g2[1].token));
  const r = ok(E.call('adminBoardControl', { op: 'set', scope: 'all', maxMembers: 60 }, C.admTok));
  assert(r.boards.every(x => x.maxMembers === '60'));
  bad(E.call('adminBoardControl', { op: 'extend', scope: 'all' }, C.admTok), /ไม่ถูกต้อง/);
});

console.log('\n[งานรายวัน / ล็อก 5 วัน / ย้ายกลุ่ม]');
const mover = g1[45];
t('ย้ายกลุ่มทันที: ลิงก์ที่ลงแล้วอยู่บอร์ดเดิม / สิทธิ์ไม่รีเซ็ต / รหัสใหม่ทันที', () => {
  ok(E.call('requestMove', { groupId: '04' }, mover.token));
  const before = ok(E.call('board', {}, mover.token));
  const posted = before.post.count;
  const r = ok(E.call('adminMoveMember', { uid: mover.uid, groupId: '04' }, C.admTok));
  assert.strictEqual(r.member.groupId, '04'); assert.match(r.member.memberId, /^RM-04-/);
  const b = ok(E.call('board', {}, mover.token)); // token เดิมยังใช้ได้
  assert.strictEqual(b.me.groupId, '04'); assert.match(b.me.notice, /รหัสประจำตัวใหม่/);
  assert.strictEqual(b.post.count, posted); // ไม่รีเซ็ตสิทธิ์
  if (posted) assert.strictEqual(b.boards.find(x => x.date === b.post.date).groupName, 'กลุ่ม 1'); // ยังอยู่บอร์ดเดิม
  bad(E.call('login', { login: mover.memberId, password: 'password1' }));
  ok(E.call('login', { login: r.member.memberId, password: 'password1' }));
  mover.newId = r.member.memberId;
});

t('ลงไป 1 ลิงก์แล้วถูกย้าย → ลิงก์ที่ 2 ยังเข้าบอร์ดเดิม และลงได้รวมแค่ 2', () => {
  const m = g2[1];
  const b0 = ok(E.call('board', {}, m.token)); assert.strictEqual(b0.post.count, 1);
  const oldBoard = b0.myPosts[0].boardName;
  ok(E.call('adminMoveMember', { uid: m.uid, groupId: '05' }, C.admTok));
  const r = post(m); assert.strictEqual(r.boardName, oldBoard); assert.strictEqual(r.groupName, 'กลุ่ม 2');
  bad(E.call('postClip', { url: fb(), productName: 'ลิงก์ที่สาม ยาวพอ' }, m.token), /ครบ 2 ลิงก์/);
  const day = ok(E.call('adminMembersToday', { date: D2 }, C.admTok)).rows.find(x => x.uid === m.uid);
  assert.strictEqual(day.groupId, '02'); // ผลของวันนี้นับตามบอร์ดเดิม
});


t('dailyJob: สรุปวันก่อน + ล็อกคนดูไม่ครบ 5 วัน + ย้ายกลุ่ม', () => {
  // ปล่อย job ของ D2 00:05 ที่ยังไม่ได้รัน (สรุป D1)
  E.bkk(D2, '09:05'); E.run('dailyJob()');
  const ds = E.main.getSheetByName('DailyStats').rows();
  assert.strictEqual(ds.find(r => r[1] === g1[20].uid)[8], 'ผ่านเกณฑ์');
  assert.strictEqual(ds.find(r => r[1] === g1[22].uid)[8], 'ลงคลิปแต่ไม่ช่วย');
  const st = u => ok(E.call('adminMembers', { q: u.username }, C.admTok)).items[0];
  assert.strictEqual(st(g1[22]).postLockUntil, '2026-12-10');
  assert.strictEqual(st(g1[20]).postLockUntil, '');
  const e = bad(E.call('postClip', { url: fb(), productName: 'โดนล็อก สินค้า' }, g1[22].token), /ถูกล็อก.*10\/12\/2569/); assert.strictEqual(e.code, 'LOCKED');
  assert.strictEqual(ok(E.call('board', {}, g1[22].token)).post.gate.code, 'LOCKED');
  assert.strictEqual(ok(E.call('adminMembersToday', { date: D2, groupId: '01' }, C.admTok)).rows.find(x => x.uid === g1[22].uid).status, 'ถูกล็อก');
  assert.strictEqual(ok(E.call('myHistory', {}, g1[22].token)).lockUntil, '2026-12-10');
});

t('คนที่ดูไม่ครบแต่ไม่ได้ลงจนถึงหลังเที่ยงคืน (ก่อน job) ก็ถูกกันไว้', () => {
  // g1[23] ลง D1 แล้วไม่ดูเลย ถูกล็อกจาก job แล้ว; ตรวจ g1[24] ที่ job ล็อกด้วย
  assert.strictEqual(bad(E.call('postClip', { url: fb(), productName: 'xx yy zz' }, g1[24].token)).code, 'LOCKED');
});

t('แอดมินปลดล็อก → ลงลิงก์ได้ทันที', () => {
  const uid = g1[22].uid;
  const r = ok(E.call('adminUnlockMember', { uid }, C.admTok)); assert.strictEqual(r.postDate, D2);
  assert.strictEqual(post(g1[22]).date, D2);
  assert(ok(E.call('adminBoardLog', {}, C.admTok)).items.some(x => x.action === 'unlockMember'));
});

t('ล็อกหมดอายุ: ลงได้อีกครั้งเป็นลิงก์ของวันที่ 11 (เปิด 18:00 วันที่ 10)', () => {
  E.bkk('2026-12-10', '17:00');
  assert.strictEqual(bad(E.call('postClip', { url: fb(), productName: 'ยังล็อก สินค้า' }, g1[24].token)).code, 'LOCKED');
  E.bkk('2026-12-10', '18:05');
  const tok = ok(E.call('login', { login: g1[24].username, password: 'password1' })).token;
  assert.strictEqual(ok(E.call('postClip', { url: fb(), productName: 'ปลดล็อกแล้ว สินค้า' }, tok)).date, '2026-12-11');
});

t('archive: คลิกเก่ากว่า 3 วันย้ายไปไฟล์รายเดือน / ประวัติยังอ่านได้ / DailyStats ครบทุกวัน', () => {
  E.bkk('2026-12-11', '00:05'); E.run('dailyJob()');
  const left = E.main.getSheetByName('Clicks').rows().slice(1);
  assert(left.every(r => r[0] >= '2026-12-08'));
  const arch = Object.values(E.files).find(f => f.getName() === 'Reellife Archive 2026-12');
  assert(arch && arch.getSheetByName('Clicks').getLastRow() > 100);
  const ds = new Set(E.main.getSheetByName('DailyStats').rows().slice(1).map(r => r[0]));
  ['2026-12-05', '2026-12-10'].forEach(d => assert(ds.has(d), d));
  E.bkk('2026-12-11', '09:00');
  const tok = ok(E.call('login', { login: g1[20].username, password: 'password1' })).token;
  assert(ok(E.call('myHistory', {}, tok)).days.some(d => d.date === D1));
});

t('หลังย้าย: DailyStats วันที่ลงลิงก์ในบอร์ดเดิมยังนับเป็นกลุ่มเดิม', () => {
  const row = E.main.getSheetByName('DailyStats').rows().find(r => r[1] === mover.uid && r[0] === D1);
  assert.strictEqual(row[3], '01');
});

t('cache คลิป: คลิปที่เพื่อนเพิ่งลงเห็นทันที และ cache หายก็อ่านจากชีตได้ถูกต้อง', () => {
  E.bkk('2026-12-11', '10:00');
  const a = g1[50], b = g1[51];
  ok(E.call('postClip', { url: fb(), productName: 'cache ทดสอบ เอ' }, a.token));
  ok(E.call('board', {}, b.token));
  const v = ok(E.call('postClip', { url: fb(), productName: 'cache ทดสอบ บี' }, b.token));
  const seen = () => ok(E.call('board', {}, a.token)).boards[0].clips.some(c => c.videoId === v.videoId);
  assert(seen(), 'เห็นคลิปใหม่จาก cache');
  E.cache.clear && E.cache.clear();
  assert(seen(), 'cache หาย อ่านจากชีต');
});

t('ข้อมูลทุกช่องยังเป็นข้อความ', () => {
  E.main.getSheets().forEach(sh => sh.rows().forEach(r => r.forEach(v => assert.strictEqual(typeof v, 'string', sh.getName() + ' ' + v))));
});
t('คลิกบันทึกด้วย appendRow และอยู่ในแถวที่ตั้งเป็นข้อความ', () => {
  const sh = E.main.getSheetByName('Clicks'); assert(sh.appends > 50); assert.strictEqual(sh.appendedBeyond, undefined);
});
t('installTriggers ไม่ซ้ำ / lock ไม่หลุด', () => {
  E.run('installTriggers()'); E.run('installTriggers()');
  assert.strictEqual(E.triggers.length, 1); assert.strictEqual(E.stats.lockReleasesWithoutHold, 0);
});

console.log(`\n${passed} ผ่าน, ${fails.length} ไม่ผ่าน`);
if (fails.length) { console.log('ไม่ผ่าน:\n - ' + fails.join('\n - ')); process.exit(1); }
