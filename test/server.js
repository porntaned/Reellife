// เซิร์ฟเวอร์ทดสอบ: เสิร์ฟ index.html และหลังบ้าน (Code.gs จริงบน mock)
// node test/server.js [port]   → http://localhost:PORT/index.html?api=http://localhost:PORT/api
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const { createEnv } = require('./gas-mock');

const PORT = Number(process.argv[2] || 8787);
let env = createEnv();
let info = {};

function seed() {
  env = createEnv();
  env.bkk('2026-12-05', '09:00');
  const tmp = env.run('setup()').join('\n').match(/รหัสชั่วคราว: (\S+)/)[1];
  info = { supporterTemp: tmp };
  // บัญชีแอดมินที่ตั้งรหัสแล้ว
  const adm = env.call('login', { login: 'Supporter', password: tmp }).data.token;
  env.call('changePassword', { newPassword: 'adminpass123' }, adm);
  const admTok = env.call('login', { login: 'Supporter', password: 'adminpass123' }).data.token;
  const groups = env.call('adminGroups', {}, admTok).data.items;
  info.groups = groups.map(g => ({ groupId: g.groupId, inviteCode: g.inviteCode }));
  // สมาชิกกลุ่ม 1 จำนวน 12 คน ลงคลิปแล้ว 10 คน
  const mk = (gi, u) => {
    const r = env.call('register', { code: groups[gi].inviteCode, username: u, password: 'password1' }).data;
    env.call('adminDecideSignup', { uid: r.me.uid, approve: true }, admTok);
    return r;
  };
  for (let i = 0; i < 12; i++) {
    const r = mk(0, 'mem' + String(i).padStart(2, '0'));
    if (i < 10) env.call('postClip', { url: 'https://www.facebook.com/reel/7000' + i, productName: 'สินค้าทดสอบ ' + i + ' เสื้อยืดคอกลม Oversize ผ้าคอตตอน' }, r.token);
  }
  for (let i = 0; i < 3; i++) {
    const r = mk(1, 'two' + String(i).padStart(2, '0'));
    env.call('postClip', { url: 'https://www.instagram.com/reel/IG' + i + '/', productName: 'กระเป๋าผ้าแคนวาส ' + i }, r.token);
  }
  env.call('adminPost', { url: 'https://www.facebook.com/reel/9990001', productName: 'คลิป Supporter แนะนำ ครีมกันแดด SPF50' }, admTok);
  // ผู้สมัครรออนุมัติ 1 คน
  env.call('register', { code: groups[2].inviteCode, username: 'waiting1', password: 'password1' });
  // สมาชิกที่ยังไม่ลงคลิป: mem10, mem11
  return info;
}
seed();

const ROOT = path.join(__dirname, '..');
const QR = path.join('/home/claude/tools/node_modules/qrcodejs/qrcode.min.js');
http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  const cors = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': 'Content-Type' };
  if (req.method === 'OPTIONS') { res.writeHead(400, cors); return res.end('preflight should not happen'); }
  if (url.pathname === '/api' && req.method === 'POST') {
    let body = ''; req.on('data', c => { body += c; });
    req.on('end', () => {
      if (!/^text\/plain/.test(req.headers['content-type'] || '')) { res.writeHead(415, cors); return res.end('wrong content-type'); }
      env.sandbox.__e = { postData: { contents: body } };
      const out = env.run('doPost(__e)').getContent();
      res.writeHead(200, Object.assign({ 'Content-Type': 'application/json' }, cors)); res.end(out);
    });
    return;
  }
  if (url.pathname === '/__seed') { const i = seed(); res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(i)); }
  if (url.pathname === '/__time') { env.bkk(url.searchParams.get('d'), url.searchParams.get('t')); res.writeHead(200); return res.end('ok'); }
  if (url.pathname === '/__job') { env.run('dailyJob()'); res.writeHead(200); return res.end('ok'); }
  if (url.pathname === '/__info') { res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(info)); }
  if (url.pathname === '/qrcode.min.js') { res.writeHead(200, { 'Content-Type': 'text/javascript' }); return res.end(fs.readFileSync(QR)); }
  const f = path.join(ROOT, url.pathname === '/' ? 'index.html' : url.pathname.slice(1));
  if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end('404'); }
  res.writeHead(200, { 'Content-Type': f.endsWith('.html') ? 'text/html; charset=utf-8' : 'text/plain' }); res.end(fs.readFileSync(f));
}).listen(PORT, () => console.log('test server on ' + PORT));
