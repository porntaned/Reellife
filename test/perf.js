// วัดจำนวนช่องที่อ่านจากชีตต่อคำสั่ง (ยิ่งน้อยยิ่งเร็วบน Google จริง)
'use strict';
const { createEnv } = require('./gas-mock');
const env = createEnv(); env.bkk('2026-12-05', '08:00');
const tmp = env.run('setup()').join('\n').match(/รหัสชั่วคราว: (\S+)/)[1];
let adm = env.call('login', { login: 'Supporter', password: tmp }).data.token;
env.call('changePassword', { newPassword: 'adminpass123' }, adm);
adm = env.call('login', { login: 'Supporter', password: 'adminpass123' }).data.token;
const groups = env.call('adminGroups', {}, adm).data.items;
const ms = [];
for (let g = 0; g < 4; g++) for (let i = 0; i < 60; i++) {
  const r = env.call('register', { code: groups[g].inviteCode, username: 'u' + g + '_' + i, password: 'password1' }).data;
  env.call('adminDecideSignup', { uid: r.me.uid, approve: true }, adm);
  ms.push(r);
}
env.bkk('2026-12-05', '09:00');
let n = 0;
ms.forEach(m => { env.call('postClip', { url: 'https://www.facebook.com/reel/' + (++n), productName: 'สินค้า ' + n + ' เสื้อยืด Oversize' }, m.token); env.call('postClip', { url: 'https://www.facebook.com/reel/' + (++n), productName: 'สินค้า ' + n + ' เสื้อยืด Oversize' }, m.token); });
// คลิกจำนวนมาก
ms.slice(0, 120).forEach(m => { const b = env.call('board', {}, m.token).data.boards[0]; b.clips.slice(0, 40).forEach(c => env.call('openClip', { videoId: c.videoId }, m.token)); });
const sheets = () => env.main.getSheets();
const reads = () => { const o = {}; sheets().forEach(s => { o[s.getName()] = s.reads; o['#' + s.getName()] = s.calls || 0; }); return o; };
function measure(label, fn) {
  const a = reads(); fn(); const b = reads(); const d = {}; let tot = 0;
  let calls = 0;
  Object.keys(b).forEach(k => { const x = b[k] - (a[k] || 0); if (!x) return; if (k[0] === '#') calls += x; else { d[k] = x; tot += x; } });
  console.log(label.padEnd(34), 'cells', String(tot).padStart(7), ' calls', String(calls).padStart(4), JSON.stringify(d));
  return { cells: tot, calls: calls };
}
const m = ms[150];
const out = {};
env.call('board', {}, m.token); // อุ่น cache
out.board = measure('board (สมาชิกเปิดบอร์ด)', () => env.call('board', {}, m.token));
out.boardAfterPost = measure('board หลังมีคนลงลิงก์ใหม่', () => { env.call('postClip', { url: 'https://www.facebook.com/reel/x1', productName: 'สินค้าใหม่ ทดสอบ' }, ms[239].token); env.call('board', {}, m.token); });
const clip = env.call('board', {}, m.token).data.boards[0].clips.find(c => !c.clicks);
out.open = measure('openClip (กดดูคลิป)', () => env.call('openClip', { videoId: clip.videoId }, m.token));
out.stats = measure('myClipStats', () => env.call('myClipStats', {}, m.token));
env.setTime(env.clock.t + 120000);
out.overview = measure('adminOverview (ครั้งแรก)', () => env.call('adminOverview', {}, adm));
out.overview2 = measure('adminOverview หลังมีคนลงลิงก์', () => { env.call('postClip', { url: 'https://www.facebook.com/reel/x2', productName: 'สินค้าใหม่ ทดสอบ 2' }, ms[238].token); env.call('adminOverview', {}, adm); });
console.log('TOTAL', JSON.stringify(out));
