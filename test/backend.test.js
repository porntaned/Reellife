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

console.log('\n[ลงคลิป]');
// สภาพแวดล้อมใหม่สำหรับเรื่องบอร์ด
const E = createEnv(); const C = boot(E);
E.bkk(D1, '09:00');
const g1 = []; for (let i = 0; i < 52; i++) g1.push(mkMember(E, C, 0, 'ga' + String(i).padStart(3, '0')));
const g2 = []; for (let i = 0; i < 5; i++) g2.push(mkMember(E, C, 1, 'gb' + String(i).padStart(3, '0')));
const lazy = mkMember(E, C, 0, 'lazy01');
const ghost = mkMember(E, C, 0, 'ghost01');

t('ลิงก์ผิดรูปแบบถูกปฏิเสธ, รับ Facebook/IG ได้', () => {
  const m = g1[0];
  bad(E.call('postClip', { url: 'https://shopee.co.th/abc', productName: 'สินค้า ทดสอบ ยาวพอ' }, m.token), /Facebook หรือ Instagram/);
  bad(E.call('postClip', { url: 'https://www.instagram.com/someuser/', productName: 'สินค้า ทดสอบ ยาวพอ' }, m.token), /Facebook หรือ Instagram/);
  bad(E.call('postClip', { url: fb(), productName: '' }, m.token), /ชื่อสินค้า/);
  const r = ok(E.call('postClip', { url: 'ดูนี่ https://www.facebook.com/reel/999001?mibextid=abc', productName: 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว' }, m.token));
  assert.strictEqual(r.boardName, 'บอร์ด 01 - 05/12/2569');
  assert.strictEqual(r.warning, '');
  const ig = ok(E.call('postClip', { url: 'https://www.instagram.com/reel/C1abcDEF/', productName: 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว', groupId: '02' }, m.token));
  assert.strictEqual(ig.groupName, 'กลุ่ม 2');
  const vids = E.main.getSheetByName('Videos').rows();
  assert.strictEqual(vids[2][7], 'instagram');
});

t('ลิงก์ซ้ำของคนอื่นถูกปฏิเสธ (แม้ต่าง query/www)', () => {
  bad(E.call('postClip', { url: 'https://m.facebook.com/reel/999001/', productName: 'อะไรก็ได้ ยาวพอ' }, g1[1].token), /มีคนลงไว้แล้ว/);
});

t('คลิปที่ 2 ต้องเป็นกลุ่มอื่น, คลิปที่ 3 ลงไม่ได้', () => {
  const m = g1[1];
  ok(E.call('postClip', { url: fb(), productName: 'กระเป๋าผ้า แคนวาส ใบใหญ่ จุของเยอะ' }, m.token));
  bad(E.call('postClip', { url: fb(), productName: 'xxx yyy zzz', groupId: '01' }, m.token), /กลุ่มอื่น/);
  bad(E.call('postClip', { url: fb(), productName: 'xxx yyy zzz' }, m.token), /กลุ่มอื่น/);
  ok(E.call('postClip', { url: fb(), productName: 'xxx yyy zzz', groupId: '03' }, m.token));
  bad(E.call('postClip', { url: fb(), productName: 'xxx yyy zzz', groupId: '04' }, m.token), /ครบ 2/);
  bad(E.call('postClip', { url: fb(), productName: 'xxx yyy zzz', groupId: '04' }, g1[0].token), /ครบ 2/);
});

t('คลิปเดียวกันของตัวเองเอาไปลงอีกกลุ่มได้', () => {
  const m = g1[2]; const u = fb();
  ok(E.call('postClip', { url: u, productName: 'ครีมกันแดด SPF50 PA++++ 50ml' }, m.token));
  ok(E.call('postClip', { url: u, productName: 'ครีมกันแดด SPF50 PA++++ 50ml', groupId: '02' }, m.token));
});

t('ชื่อสินค้าสั้นผิดปกติ → เตือน', () => {
  const r = ok(E.call('postClip', { url: fb(), productName: 'เสื้อ' }, g1[3].token));
  assert.match(r.warning, /สั้นผิดปกติ/);
});

t('กันสูตรใน Sheets: ชื่อขึ้นต้นด้วย = ถูกเก็บเป็นข้อความ', () => {
  ok(E.call('postClip', { url: fb(), productName: '=HYPERLINK("http://x","y") สินค้าแปลก' }, g1[4].token));
  const b = ok(E.call('board', {}, g1[4].token));
  assert.strictEqual(b.myPosts[0].productName, '=HYPERLINK("http://x","y") สินค้าแปลก');
});

t('บอร์ด 01 เต็มที่ 50 คลิปสมาชิก (56 − 6 ช่องแอดมิน) แล้วเปิดบอร์ด 02 เอง', () => {
  // g1[0..4] ลงแล้ว 5 คลิปในบอร์ด 01 + คลิปข้ามกลุ่มจาก g2? ยังไม่มี — ให้ g2[0] ลงคลิปที่ 2 เข้ากลุ่ม 1
  ok(E.call('postClip', { url: fb(), productName: 'รองเท้าผ้าใบ สีดำ พื้นนุ่ม' }, g2[0].token));
  const cross = ok(E.call('postClip', { url: fb(), productName: 'รองเท้าผ้าใบ สีดำ พื้นนุ่ม', groupId: '01' }, g2[0].token));
  assert.match(cross.boardName, /บอร์ด 01/);
  // ตอนนี้บอร์ด 01 กลุ่ม 1 มี 6 คลิป → เติม g1[5..48] = 44 คลิป รวม 50
  for (let i = 5; i < 49; i++) {
    const r = ok(E.call('postClip', { url: fb(), productName: 'สินค้าทดสอบ หมายเลข ' + i + ' ชื่อยาวพอสมควร' }, g1[i].token));
    assert.match(r.boardName, /บอร์ด 01/, 'i=' + i);
  }
  const r = ok(E.call('postClip', { url: fb(), productName: 'สินค้าทดสอบ หมายเลข 49 ชื่อยาวพอสมควร' }, g1[49].token));
  assert.strictEqual(r.boardName, 'บอร์ด 02 - 05/12/2569');
  const b = ok(E.call('board', {}, g1[49].token));
  assert.strictEqual(b.home.name, 'บอร์ด 02 - 05/12/2569');
  assert.strictEqual(b.boardsToday.length, 2);
  assert.deepStrictEqual(b.boardsToday.map(x => x.used), [50, 1]);
});

t('Supporter ลงได้ 6 คลิป ขึ้นทุกบอร์ดทุกกลุ่ม ไม่ติด 18:00', () => {
  for (let i = 0; i < 6; i++) ok(E.call('adminPost', { url: fb(), productName: 'คลิปแอดมิน ' + i + ' สินค้าแนะนำประจำวัน' }, C.admTok));
  bad(E.call('adminPost', { url: fb(), productName: 'เกินโควตา สินค้าแนะนำ' }, C.admTok), /ครบ 6/);
  const b = ok(E.call('board', {}, g2[1].token)); // ยังไม่ลง → ไม่เห็นบอร์ด
  assert.strictEqual(b.home, null); assert.strictEqual(b.clips.length, 0);
});

console.log('\n[ดูคลิปและนับคลิก]');
t('ไม่ส่งลิงก์ของคนอื่นมาตอนโหลดบอร์ด', () => {
  const b = ok(E.call('board', {}, g1[10].token));
  assert.strictEqual(b.clips.length, 49 + 6); // 50 ในบอร์ด − ของตัวเอง + 6 แอดมิน
  assert.strictEqual(b.progress.target, 55);
  const s = JSON.stringify(b.clips);
  assert(!/facebook\.com|instagram\.com|url/.test(s), 'clips leak url');
  const own = b.myPosts[0].url; assert(/facebook/.test(own));
  const others = JSON.stringify(b).split(own).join('');
  assert(!/facebook\.com\/reel|instagram\.com\/reel/.test(others), 'other url leaked');
});

let homeClips;
t('กดดู → บันทึกก่อนแล้วคืนลิงก์ / คลิกซ้ำนับ / คัดลอกลิงก์นับเป็น copy', () => {
  const m = g1[10];
  homeClips = ok(E.call('board', {}, m.token)).clips;
  const v = homeClips.find(c => !c.isAdmin);
  const before = E.main.getSheetByName('Clicks').getLastRow();
  const r = ok(E.call('openClip', { videoId: v.videoId }, m.token));
  assert.match(r.url, /^https:\/\//);
  assert.strictEqual(E.main.getSheetByName('Clicks').getLastRow(), before + 1);
  ok(E.call('openClip', { videoId: v.videoId }, m.token));
  ok(E.call('openClip', { videoId: v.videoId, channel: 'copy' }, m.token));
  const b = ok(E.call('board', {}, m.token));
  assert.strictEqual(b.progress.viewed, 1);
  assert.strictEqual(b.clips.find(c => c.videoId === v.videoId).clicks, 3);
  const last = E.main.getSheetByName('Clicks').rows().pop();
  assert.strictEqual(last[6], 'copy'); assert.strictEqual(last[4], '01');
});

t('ห้ามกดคลิปบอร์ดอื่น / กลุ่มอื่น / ของตัวเอง / ก่อนลงคลิป', () => {
  const bOther = ok(E.call('board', {}, g1[49].token)).clips; // บอร์ด 02
  const inB2 = bOther.find(c => !c.isAdmin); assert(!inB2); // บอร์ด 02 มีแค่คลิปตัวเอง + แอดมิน
  const v1 = homeClips.find(c => !c.isAdmin);
  bad(E.call('openClip', { videoId: v1.videoId }, g1[49].token), /เฉพาะคลิปในบอร์ดของคุณ/);
  bad(E.call('openClip', { videoId: v1.videoId }, g2[3].token), /ลงคลิปของคุณก่อน/);
  const mine = ok(E.call('board', {}, g1[10].token)).myPosts[0].videoId;
  bad(E.call('openClip', { videoId: mine }, g1[10].token), /คลิปของคุณเอง/);
  // คนกลุ่ม 2 ลงคลิปแล้ว ก็กดคลิปบอร์ดกลุ่ม 1 ไม่ได้
  ok(E.call('postClip', { url: fb(), productName: 'แก้วน้ำเก็บความเย็น 900ml' }, g2[1].token));
  bad(E.call('openClip', { videoId: v1.videoId }, g2[1].token), /เฉพาะคลิปในบอร์ดของคุณ/);
});

t('แก้ชื่อได้ก่อน 18:00 / แก้ลิงก์ได้เฉพาะยังไม่มีคนกด', () => {
  const m = g1[11];
  const my = ok(E.call('board', {}, m.token)).myPosts[0];
  ok(E.call('editClip', { videoId: my.videoId, productName: 'ชื่อใหม่ที่แก้แล้ว ยาวพอ' }, m.token));
  ok(E.call('editClip', { videoId: my.videoId, url: fb() }, m.token));
  // ให้ g1[12] กดดูคลิปนี้
  ok(E.call('openClip', { videoId: my.videoId }, g1[12].token));
  bad(E.call('editClip', { videoId: my.videoId, url: fb() }, m.token), /แก้ลิงก์ไม่ได้/);
  ok(E.call('editClip', { videoId: my.videoId, productName: 'ชื่อใหม่อีกครั้ง ยาวพอ' }, m.token));
  bad(E.call('editClip', { videoId: my.videoId, productName: 'โดนแก้โดยคนอื่น' }, g1[12].token), /เฉพาะคลิปของตัวเอง/);
  const b = ok(E.call('board', {}, m.token));
  assert.strictEqual(b.myPosts[0].canEditUrl, false);
});

t('สมาชิกดูครบ 55 คลิปในบอร์ด (รวมคลิปแอดมิน) → ผ่านเกณฑ์', () => {
  const m = g1[20];
  const clips = ok(E.call('board', {}, m.token)).clips;
  assert.strictEqual(clips.length, 55);
  clips.forEach(c => ok(E.call('openClip', { videoId: c.videoId }, m.token)));
  const b = ok(E.call('board', {}, m.token));
  assert.deepStrictEqual([b.progress.viewed, b.progress.target], [55, 55]);
});

t('บอร์ดที่มีคลิปไม่ถึง 55 → เกณฑ์ลดตามจำนวนที่มีให้ดู', () => {
  const m = g1[49];
  const b = ok(E.call('board', {}, m.token));
  assert.strictEqual(b.progress.target, 6); // มีแค่คลิปแอดมิน 6
});

console.log('\n[หลักฐานการดู]');
t('หลักฐาน: ตัดอีโมจิ/ช่องว่าง/วงเล็บ/... แล้วผ่านอัตโนมัติ', () => {
  const T = (a, b) => E.run(`matchName_(${JSON.stringify(a)}, ${JSON.stringify(b)})`);
  assert(T('🔥 เสื้อยืด Oversize (ผ้าคอตตอน) 100% สีขาว...', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว').ok);
  assert(T('เสื้อยืด Oversize ผ้าคอตตอน', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว ไซส์ใหญ่').ok); // อยู่ในอีกชื่อ
  assert(T('ABCDEFGHIJKLMNOPQRSTUVWXYZ แตกต่าง', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ ไม่เหมือน เลย ทั้งหมด').ok); // 20 ตัวแรก
  assert(!T('กระเป๋าหนังแท้', 'เสื้อยืด Oversize ผ้าคอตตอน 100% สีขาว').ok);
  assert(!T('ab', 'abc def ghi').ok); // สั้นเกินไม่ถือว่าอยู่ในกัน
});

t('ส่งหลักฐาน: ต้องกดดูก่อน / ผ่านอัตโนมัติ / ไม่ผ่านเข้าคิว / ส่งซ้ำไม่ได้ / แอดมินตัดสิน', () => {
  const m = g1[30];
  const clips = ok(E.call('board', {}, m.token)).clips.filter(c => !c.isAdmin);
  const [a, b2] = clips;
  bad(E.call('submitProof', { videoId: a.videoId, text: a.productName }, m.token), /กดดูคลิปก่อน/);
  ok(E.call('openClip', { videoId: a.videoId }, m.token));
  ok(E.call('openClip', { videoId: b2.videoId }, m.token));
  assert.strictEqual(ok(E.call('submitProof', { videoId: a.videoId, text: '✨ ' + a.productName + ' ...' }, m.token)).status, 'auto');
  bad(E.call('submitProof', { videoId: a.videoId, text: a.productName }, m.token), /ส่งหลักฐานคลิปนี้แล้ว/);
  assert.strictEqual(ok(E.call('submitProof', { videoId: b2.videoId, text: 'ไม่ตรงกันเลยสักนิด zzzz' }, m.token)).status, 'pending');
  const q = ok(E.call('adminProofs', {}, C.admTok)).items;
  assert.strictEqual(q.length, 1); assert.strictEqual(q[0].expected, b2.productName);
  ok(E.call('adminDecideProof', { proofId: q[0].proofId, approve: false }, C.admTok));
  // ถูกปฏิเสธแล้วส่งใหม่ได้
  assert.strictEqual(ok(E.call('submitProof', { videoId: b2.videoId, text: b2.productName }, m.token)).status, 'auto');
  const bd = ok(E.call('board', {}, m.token));
  assert.strictEqual(bd.clips.find(c => c.videoId === a.videoId).proof, 'auto');
});

console.log('\n[สรุปผล & แอดมิน]');
t('สถานะครบ 5 แบบถูกต้อง', () => {
  // g1[21] ดู 3 คลิป → ดูไม่ถึง, g1[22] ไม่ดูเลย → ลงคลิปแต่ไม่ช่วย, lazy เข้าแต่ไม่ลง → ยังไม่ลงคลิป, ghost ไม่เข้า → ไม่เข้าเลย
  const c = ok(E.call('board', {}, g1[21].token)).clips;
  c.slice(0, 3).forEach(x => ok(E.call('openClip', { videoId: x.videoId }, g1[21].token)));
  ok(E.call('board', {}, lazy.token));
  const r = ok(E.call('adminMembersToday', { groupId: '01' }, C.admTok));
  const st = u => r.rows.find(x => x.uid === u.uid).status;
  assert.strictEqual(st(g1[20]), 'ผ่านเกณฑ์');
  assert.strictEqual(st(g1[21]), 'ดูไม่ถึงเกณฑ์');
  assert.strictEqual(st(g1[22]), 'ลงคลิปแต่ไม่ช่วย');
  assert.strictEqual(st(lazy), 'ยังไม่ลงคลิป');
  assert.strictEqual(st(ghost), 'ไม่เข้าเลย');
  assert.strictEqual(st(g1[49]), 'ลงคลิปแต่ไม่ช่วย');
  assert.strictEqual(r.rows.find(x => x.uid === g1[20].uid).viewed, 55);
});

t('ยอดไม่ปนข้ามกลุ่ม: คลิปแอดมินแยกยอดตามกลุ่มคนกด', () => {
  const adminClip = ok(E.call('board', {}, g1[20].token)).clips.find(c => c.isAdmin);
  // คนกลุ่ม 2 ที่ลงคลิปแล้วกดคลิปแอดมินเดียวกัน
  ok(E.call('openClip', { videoId: adminClip.videoId }, g2[1].token));
  ok(E.call('openClip', { videoId: adminClip.videoId }, g2[1].token));
  const d = ok(E.call('adminVideo', { videoId: adminClip.videoId }, C.admTok));
  const by = Object.fromEntries(d.byGroup.map(x => [x.groupId, x]));
  assert.strictEqual(by['02'].total, 2); assert.strictEqual(by['02'].unique, 1);
  assert(by['01'].unique >= 1);
  const only2 = ok(E.call('adminVideo', { videoId: adminClip.videoId, groupId: '02' }, C.admTok));
  assert(only2.clickers.every(c => c.groupId === '02'));
  const ov = ok(E.call('adminOverview', {}, C.admTok));
  const t1 = ov.table.find(x => x.groupId === '01'), t2 = ov.table.find(x => x.groupId === '02');
  assert(t2.clicks >= 2 && t2.clicks < t1.clicks);
  assert.strictEqual(t1.boards, 2);
});

t('รายคลิป: คลิกรวม/ไม่ซ้ำ/ซ้ำ/ยังไม่กด + รายชื่อ', () => {
  const v = homeClips.find(c => !c.isAdmin);
  const d = ok(E.call('adminVideo', { videoId: v.videoId }, C.admTok));
  const x = d.video;
  assert.strictEqual(x.repeat, x.total - x.unique);
  assert.strictEqual(x.notYet, x.audience - x.unique);
  assert.strictEqual(d.notYet.length, x.notYet);
  assert(d.clickers.find(c => c.uid === g1[10].uid).count === 3);
});

t('ปรับยอดต้องมีเหตุผล ไม่แก้คลิกต้นฉบับ และยกเลิกได้', () => {
  const v = homeClips.find(c => !c.isAdmin);
  const clicksBefore = E.main.getSheetByName('Clicks').getLastRow();
  bad(E.call('adminAdjust', { videoId: v.videoId, delta: 5, reason: '' }, C.admTok), /เหตุผล/);
  const a = ok(E.call('adminAdjust', { videoId: v.videoId, delta: 5, reason: 'คนกดผ่านมือถือคนอื่น' }, C.admTok));
  let d = ok(E.call('adminVideo', { videoId: v.videoId }, C.admTok)).video;
  assert.strictEqual(d.adjusted, d.total + 5);
  assert.strictEqual(E.main.getSheetByName('Clicks').getLastRow(), clicksBefore);
  ok(E.call('adminUndoAdjust', { adjId: a.adjId }, C.admTok));
  bad(E.call('adminUndoAdjust', { adjId: a.adjId }, C.admTok), /ยกเลิกไปแล้ว/);
  d = ok(E.call('adminVideo', { videoId: v.videoId }, C.admTok)).video;
  assert.strictEqual(d.adjusted, d.total);
  assert.strictEqual(ok(E.call('adminAdjustments', {}, C.admTok)).items[0].status, 'cancelled');
});

t('พักคลิป → หายจากบอร์ดและเกณฑ์ลด / เปิดคืนได้', () => {
  const m = g1[25];
  const before = ok(E.call('board', {}, m.token));
  const v = before.clips.find(c => !c.isAdmin);
  ok(E.call('adminSetVideoStatus', { videoId: v.videoId, status: 'paused' }, C.admTok));
  const after = ok(E.call('board', {}, m.token));
  assert.strictEqual(after.clips.length, before.clips.length - 1);
  assert.strictEqual(after.progress.target, 54);
  bad(E.call('openClip', { videoId: v.videoId }, m.token), /พักหรือลบ/);
  ok(E.call('adminSetVideoStatus', { videoId: v.videoId, status: 'active' }, C.admTok));
});

t('ภาพรวม/บอร์ด/สมาชิก/กลุ่ม/ตั้งค่า ของแอดมินทำงาน', () => {
  const ov = ok(E.call('adminOverview', { groupId: '01' }, C.admTok));
  assert.strictEqual(ov.hourly.length, 24); assert(ov.hourly[9] > 0);
  assert(ov.least.length > 0);
  const bs = ok(E.call('adminBoards', { groupId: '01' }, C.admTok));
  assert.strictEqual(bs.boards.length, 2); assert.strictEqual(bs.adminClips.length, 6);
  assert.strictEqual(bs.boards[0].clips.length, 50);
  const ms = ok(E.call('adminMembers', { q: 'ga00' }, C.admTok)).items; assert.strictEqual(ms.length, 10);
  const st = ok(E.call('adminSaveSettings', { settings: { target: '55', siteUrl: 'https://porntaned.github.io/Reellife/' } }, C.admTok));
  assert.strictEqual(st.settings.siteUrl, 'https://porntaned.github.io/Reellife/');
  bad(E.call('adminSaveSettings', { settings: { postUntil: '25:00' } }, C.admTok), /ไม่ถูกต้อง/);
  const g = ok(E.call('adminCreateGroup', { name: 'กลุ่มพิเศษ' }, C.admTok)).group;
  assert.strictEqual(g.groupId, '09');
  ok(E.call('adminRenameGroup', { groupId: '09', name: 'กลุ่ม 9' }, C.admTok));
  const old = g.inviteCode; const nw = ok(E.call('adminRotateInvite', { groupId: '09' }, C.admTok)).inviteCode;
  assert.notStrictEqual(old, nw); bad(E.call('inviteInfo', { code: old }));
  // กลุ่มใหม่ได้บอร์ดวันนี้ทันทีเมื่อมีคนเข้าใช้
  ok(E.call('board', {}, g1[0].token));
  assert(ok(E.call('adminBoards', { groupId: '09' }, C.admTok)).boards.length === 1);
});

console.log('\n[เวลาและการตั้งค่าบอร์ด]');
t('หลัง 18:00 ลง/แก้คลิปไม่ได้ แต่ยังกดดูได้ถึง 23:59', () => {
  E.bkk(D1, '18:00');
  bad(E.call('postClip', { url: fb(), productName: 'มาช้า สินค้าใหม่' }, g1[50].token), /ปิดรับคลิป/);
  const my = ok(E.call('board', {}, g1[11].token)).myPosts[0];
  bad(E.call('editClip', { videoId: my.videoId, productName: 'แก้หลังหกโมง' }, g1[11].token), /เลยเวลา/);
  const c = ok(E.call('board', {}, g1[40].token)).clips[0];
  ok(E.call('openClip', { videoId: c.videoId }, g1[40].token));
  E.bkk(D1, '23:59'); ok(E.call('openClip', { videoId: c.videoId }, g1[40].token));
  // Supporter ยังลงได้แม้เลย 18:00 (ถ้ายังไม่ครบโควตา) — ทดสอบแยกในบอร์ดใหม่วันถัดไป
});

t('ปิดก่อนเวลา/เปิดใหม่/ขยาย +1 ชม./แก้เวลา (กลุ่มเดียวและทุกกลุ่ม)', () => {
  E.bkk(D1, '17:00');
  ok(E.call('adminBoardControl', { op: 'close', scope: 'group', groupId: '01' }, C.admTok));
  bad(E.call('postClip', { url: fb(), productName: 'ลองลงตอนปิด สินค้า' }, g1[50].token), /ปิดรับคลิป/);
  const c = ok(E.call('board', {}, g1[40].token)).clips[0];
  bad(E.call('openClip', { videoId: c.videoId }, g1[40].token), /บอร์ดปิด/);
  ok(E.call('postClip', { url: fb(), productName: 'กลุ่มสองยังลงได้ สินค้า' }, g2[2].token));
  ok(E.call('adminBoardControl', { op: 'reopen', scope: 'group', groupId: '01' }, C.admTok));
  ok(E.call('openClip', { videoId: c.videoId }, g1[40].token));
  const r = ok(E.call('adminBoardControl', { op: 'extend', scope: 'all' }, C.admTok));
  assert(r.boards.every(b => b.postUntil === '19:00'));
  E.bkk(D1, '18:30');
  ok(E.call('postClip', { url: fb(), productName: 'ลงช่วงขยายเวลา สินค้า' }, g1[50].token));
  ok(E.call('adminBoardControl', { op: 'set', scope: 'all', postUntil: '18:00', viewUntil: '23:59' }, C.admTok));
  bad(E.call('postClip', { url: fb(), productName: 'หลังตั้งเวลาคืน สินค้า' }, g1[51].token), /ปิดรับคลิป/);
  const log = ok(E.call('adminBoardLog', {}, C.admTok)).items;
  assert(log.some(x => x.action === 'board:close'));
});

t('ลบบอร์ดต้องพิมพ์วันที่ยืนยัน', () => {
  const bs = ok(E.call('adminBoards', { groupId: '09' }, C.admTok)).boards;
  bad(E.call('adminDeleteBoard', { boardId: bs[0].boardId, confirm: 'ok' }, C.admTok), /พิมพ์วันที่ 05\/12\/2569/);
  ok(E.call('adminDeleteBoard', { boardId: bs[0].boardId, confirm: '05/12/2569' }, C.admTok));
  assert.strictEqual(ok(E.call('adminBoards', { groupId: '09' }, C.admTok)).boards.length, 0);
});

console.log('\n[ย้ายกลุ่มข้ามวัน & งานรายวัน]');
const mover = g1[45];
t('ขอย้าย → แอดมินย้าย มีผลวันถัดไป (วันนี้ยังอยู่กลุ่มเดิม)', () => {
  ok(E.call('requestMove', { groupId: '04' }, mover.token));
  const list = ok(E.call('adminMembers', { q: mover.username }, C.admTok)).items;
  assert.strictEqual(list[0].requestedGroupId, '04');
  const r = ok(E.call('adminMoveMember', { uid: mover.uid, groupId: '04' }, C.admTok));
  assert.strictEqual(r.member.groupId, '01');
  assert.strictEqual(r.member.pendingFrom, '2026-12-06');
  const b = ok(E.call('board', {}, mover.token));
  assert.strictEqual(b.me.memberId, mover.memberId);
});

t('dailyJob: สรุปเมื่อวานลง DailyStats ก่อน แล้วค่อยย้ายกลุ่ม + สร้างบอร์ดวันใหม่', () => {
  E.bkk('2026-12-06', '00:05');
  E.run('dailyJob()');
  const ds = E.main.getSheetByName('DailyStats').rows();
  const row = ds.find(r => r[1] === mover.uid);
  assert.strictEqual(row[0], D1); assert.strictEqual(row[3], '01'); assert.strictEqual(row[2], mover.memberId);
  const p20 = ds.find(r => r[1] === g1[20].uid); assert.strictEqual(p20[8], 'ผ่านเกณฑ์');
  // ย้ายแล้ว → รหัสใหม่ในกลุ่ม 4
  const tok = ok(E.call('login', { login: mover.username, password: 'password1' }));
  assert.strictEqual(tok.me.groupId, '04');
  assert.strictEqual(tok.me.memberId, 'RM-04-00001');
  assert.match(tok.me.notice, /รหัสประจำตัวใหม่: RM-04-00001/);
  bad(E.call('login', { login: mover.memberId, password: 'password1' }));
  const boards = E.main.getSheetByName('Boards').rows().filter(r => r[0] === '2026-12-06');
  assert.strictEqual(boards.length, 9);
  assert.strictEqual(E.stats.lockReleasesWithoutHold, 0);
  // รันซ้ำไม่สรุปซ้ำ
  E.run('dailyJob()');
  assert.strictEqual(E.main.getSheetByName('DailyStats').rows().filter(r => r[0] === D1).length, ds.length - 1);
});

t('วันใหม่: คลิปวันก่อนไม่โผล่ / ลงได้ใหม่ / ประวัติ 14 วันมีวันก่อน', () => {
  E.bkk('2026-12-06', '09:00');
  const b = ok(E.call('board', {}, g1[20].token));
  assert.strictEqual(b.home, null); assert.strictEqual(b.myPosts.length, 0); assert.strictEqual(b.postsLeft, 2);
  ok(E.call('postClip', { url: 'https://www.facebook.com/reel/999001', productName: 'ลงซ้ำลิงก์เมื่อวานได้ สินค้า' }, g1[20].token));
  const h = ok(E.call('myHistory', {}, g1[20].token)).days;
  assert.strictEqual(h[0].live, true);
  assert.strictEqual(h[1].date, D1); assert.strictEqual(h[1].status, 'ผ่านเกณฑ์');
  const old = ok(E.call('adminMembersToday', { date: D1, groupId: '01' }, C.admTok));
  assert.strictEqual(old.rows.find(r => r.uid === g1[20].uid).status, 'ผ่านเกณฑ์');
});

t('ไม่มีใครเข้าก่อน trigger → บอร์ดถูกสร้างเองตอนมีคนเข้า', () => {
  E.bkk('2026-12-07', '07:00');
  assert.strictEqual(E.main.getSheetByName('Boards').rows().filter(r => r[0] === '2026-12-07').length, 0);
  ok(E.call('board', {}, g1[0].token));
  assert.strictEqual(E.main.getSheetByName('Boards').rows().filter(r => r[0] === '2026-12-07').length, 9);
});

t('archive: คลิกเก่ากว่า 7 วันย้ายไปไฟล์รายเดือน ระบบยังอ่านได้', () => {
  const clicksBefore = E.main.getSheetByName('Clicks').getLastRow() - 1;
  E.bkk('2026-12-14', '00:05');
  E.run('dailyJob()');
  const left = E.main.getSheetByName('Clicks').rows().slice(1);
  assert(left.every(r => r[0] >= '2026-12-07'));
  const arch = Object.values(E.files).find(f => f.getName() === 'Reellife Archive 2026-12');
  assert(arch, 'archive file');
  assert.strictEqual(arch.getSheetByName('Clicks').getLastRow() - 1, clicksBefore);
  E.bkk('2026-12-14', '09:00');
  assert.strictEqual(bad(E.call('board', {}, g1[3].token)).code, 'AUTH'); // token เกิน 7 วัน
  const tok = ok(E.call('login', { login: g1[20].username, password: 'password1' })).token;
  const b = ok(E.call('board', {}, tok)); assert(b);
  const h = ok(E.call('myHistory', {}, tok)).days;
  assert(h.some(d => d.date === D1));
  // DailyStats ครบทุกวันที่ข้ามไป (06..13)
  const ds = E.main.getSheetByName('DailyStats').rows().slice(1).map(r => r[0]);
  ['2026-12-06', '2026-12-10', '2026-12-13'].forEach(d => assert(ds.includes(d), d));
});

t('ข้อมูลทุกช่องยังเป็นข้อความ (ไม่มี Date/Number ในชีต)', () => {
  E.main.getSheets().forEach(sh => sh.rows().forEach(r => r.forEach(v => assert.strictEqual(typeof v, 'string', sh.getName() + ' ' + v))));
});

t('คลิกบันทึกด้วย appendRow (ปลอดภัยเมื่อกดพร้อมกัน) และอยู่ในแถวที่ตั้งเป็นข้อความแล้ว', () => {
  const sh = E.main.getSheetByName('Clicks');
  assert(sh.appends > 50, 'appends=' + sh.appends);
  assert.strictEqual(sh.appendedBeyond, undefined);
});

t('installTriggers ไม่ซ้ำ', () => {
  E.run('installTriggers()'); E.run('installTriggers()');
  assert.strictEqual(E.triggers.length, 1);
});

console.log(`\n${passed} ผ่าน, ${fails.length} ไม่ผ่าน`);
if (fails.length) { console.log('ไม่ผ่าน:\n - ' + fails.join('\n - ')); process.exit(1); }
