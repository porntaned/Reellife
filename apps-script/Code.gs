/**
 * Reellife — หลังบ้าน (Google Apps Script)
 * วางไฟล์นี้ใน Extensions > Apps Script ของ Google Sheet ฐานข้อมูล
 * ฟังก์ชันที่รันเองจากหน้า editor: setup(), installTriggers(), resetSupporterPassword(), dailyJob()
 */

const SPREADSHEET_ID = '1GDGH09TLaeiMGbo5GJq5rYaokP2R0-BupPWUBycBpwA';
const TZ = 'Asia/Bangkok';
const APP_VERSION = '4.0.1'; // 4.x = ระบบบอร์ด (ไม่มีกลุ่ม)
const HASH_ITER = 1000;
const TOKEN_DAYS = 7;
const MAX_FAIL = 5;
const LOCK_MIN = 15;

/* ------------------------------------------------------------------ */
/* โครงสร้างชีต — คอลัมน์ใหม่ต้องเพิ่มต่อท้ายเสมอ                      */
/* ------------------------------------------------------------------ */
const SCHEMA = {
  Settings: ['key', 'value', 'updatedAt'],
  Groups: ['groupId', 'name', 'inviteCode', 'status', 'nextSeq', 'createdAt'],
  Members: ['uid', 'memberId', 'username', 'displayName', 'passHash', 'salt', 'role', 'status', 'groupId',
    'requestedGroupId', 'pendingGroupId', 'pendingFrom', 'mustChange', 'failCount', 'lockUntil',
    'createdAt', 'approvedAt', 'idHistory', 'notice', 'signupGroupId', 'lineUserId', 'postLockUntil', 'gateWaive', 'lastBoardDate'],
  Sessions: ['token', 'uid', 'createdAt', 'expiresAt', 'revoked'],
  Boards: ['date', 'boardId', 'groupId', 'boardNo', 'status', 'postUntil', 'viewUntil', 'maxClips', 'closed', 'createdAt'],
  Videos: ['date', 'videoId', 'boardId', 'groupId', 'uid', 'memberId', 'url', 'platform', 'productName',
    'isAdmin', 'slot', 'status', 'createdAt', 'updatedAt', 'normUrl', 'boardDate'],
  Clicks: ['date', 'ts', 'videoId', 'uid', 'viewerGroupId', 'boardId', 'channel', 'boardDate'],
  Visits: ['date', 'ts', 'uid', 'groupId'],
  Proofs: ['date', 'proofId', 'videoId', 'uid', 'text', 'score', 'status', 'ts', 'decidedBy', 'decidedAt'],
  Adjustments: ['date', 'adjId', 'videoId', 'videoDate', 'delta', 'reason', 'by', 'ts', 'status', 'cancelledBy', 'cancelledAt'],
  BoardLog: ['date', 'ts', 'by', 'action', 'detail'],
  DailyStats: ['date', 'uid', 'memberId', 'groupId', 'boardId', 'posts', 'viewed', 'target', 'status', 'clicksMade', 'computedAt'],
};
// ชีตที่เรียงตามวันที่ (คอลัมน์แรกเป็น date และเพิ่มแถวตามเวลา)
const DATED = { Boards: 1, Videos: 1, Clicks: 1, Visits: 1, Proofs: 1, Adjustments: 1, BoardLog: 1, DailyStats: 1 };

const DEFAULT_SETTINGS = {
  postUntil: '18:00',      // เวลาตัดรอบ: ก่อนเวลานี้ลงลิงก์ของวันนี้ ตั้งแต่เวลานี้ลงลิงก์ของวันถัดไป
  viewUntil: '23:59',      // บอร์ดของวันนี้กดดูได้ถึง (รวมนาทีนี้)
  maxClips: '56',          // (เลิกใช้แล้ว)
  maxMembers: '55',        // จำนวนคนสูงสุดต่อบอร์ด
  adminClipsPerDay: '30',  // Supporter ลงได้ต่อวันของบอร์ด
  maxPostsPerDay: '2',     // สมาชิกลงได้ต่อวัน (บอร์ดเดียวกัน)
  lockDays: '5',           // ดูคลิปเพื่อนไม่ครบ → ล็อกการลงลิงก์กี่วัน
  target: '55',            // (เลิกใช้แล้ว: เกณฑ์คือดูคลิปเพื่อนครบทุกคลิป)
  proofSimilarity: '0.8',
  shortNameWarn: '20',
  siteUrl: '',
  seqUid: '0',
  seqMember: '0',         // ลำดับรหัสประจำตัวแบบใหม่ RM-xxxxx
  lastStatsDate: '',
  archiveVersion: '1',
  liffId: '2013001621-EEHH2F9v', // LIFF ID จาก LINE Developers (แก้ได้ในหน้าแอดมิน)
  lineChannelId: '2013001621',    // Channel ID ของ LINE Login
};

const STATUS = {
  PASS: 'ผ่านเกณฑ์', UNDER: 'ส่งงานไม่ครบ', NOPOST: 'ยังไม่ลงคลิป', NOHELP: 'ลงคลิปแต่ไม่ช่วย', ABSENT: 'ไม่เข้าเลย', LOCKED: 'ถูกล็อก',
};

/* ------------------------------------------------------------------ */
/* ยูทิลิตี้                                                           */
/* ------------------------------------------------------------------ */
let MEMO = {};
let HELD = false; // กำลังถือ script lock อยู่หรือไม่
function ss_() {
  if (!MEMO.ss) {
    try { MEMO.ss = SpreadsheetApp.openById(SPREADSHEET_ID); }
    catch (e) { MEMO.ss = SpreadsheetApp.getActiveSpreadsheet(); }
  }
  return MEMO.ss;
}
function cache_() { return CacheService.getScriptCache(); }
function now_() { return new Date(); }
function ymd_(d) { return Utilities.formatDate(d || now_(), TZ, 'yyyy-MM-dd'); }
function hm_(d) { return Utilities.formatDate(d || now_(), TZ, 'HH:mm'); }
function ts_(d) { return Utilities.formatDate(d || now_(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return ymd_(now_()); }
function addDays_(ymd, n) {
  const p = ymd.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)).toISOString().slice(0, 10);
}
function thaiDate_(ymd) { const p = ymd.split('-'); return p[2] + '/' + p[1] + '/' + (Number(p[0]) + 543); }
function pad_(n, w) { n = String(n); while (n.length < w) n = '0' + n; return n; }
function addMin_(hm, m) {
  const p = hm.split(':').map(Number); let t = p[0] * 60 + p[1] + m;
  if (t > 23 * 60 + 59) t = 23 * 60 + 59; if (t < 0) t = 0;
  return pad_(Math.floor(t / 60), 2) + ':' + pad_(t % 60, 2);
}
function isHM_(s) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s || '')); }
function isYmd_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); }
function boardName_(no, date) { return 'บอร์ด ' + pad_(no, 2) + ' - ' + thaiDate_(date); }
/** ชื่อบอร์ดที่แสดง: ชื่อบอร์ด (แท็บ Groups) · วันที่ */
function bName_(b) { return groupName_(b.groupId) + ' · ' + thaiDate_(b.date); }
function rid_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function err_(msg, code) { const e = new Error(msg); e.userMsg = msg; e.code = code || 'ERR'; throw e; }
function clean_(v) {
  v = String(v == null ? '' : v);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // กันสูตรใน Sheets
}
function bytesToHex_(b) {
  let s = ''; for (let i = 0; i < b.length; i++) { const v = (b[i] + 256) % 256; s += (v < 16 ? '0' : '') + v.toString(16); }
  return s;
}

/* ---------- cache ข้อมูลใหญ่ (แบ่งเป็นท่อน) ---------- */
function putBig_(key, obj, ttl) {
  const s = JSON.stringify(obj); const size = 90000; const n = Math.ceil(s.length / size) || 1;
  const map = {}; for (let i = 0; i < n; i++) map[key + ':' + i] = s.slice(i * size, (i + 1) * size);
  map[key] = 'N' + n;
  try { cache_().putAll(map, ttl || 60); } catch (e) { /* ข้ามได้ */ }
}
function getBig_(key) {
  const c = cache_(); const head = c.get(key); if (!head) return null;
  const n = Number(head.slice(1)); const keys = []; for (let i = 0; i < n; i++) keys.push(key + ':' + i);
  const got = c.getAll(keys); let s = '';
  for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return null; s += got[keys[i]]; }
  try { return JSON.parse(s); } catch (e) { return null; }
}
function ver_(name) {
  const k = 'ver:' + name; let v = cache_().get(k);
  if (!v) { v = String(Date.now()) + Math.random().toString(36).slice(2, 6); cache_().put(k, v, 21600); }
  return v;
}
function bump_(name) { cache_().put('ver:' + name, String(Date.now()) + Math.random().toString(36).slice(2, 6), 21600); }

/* ------------------------------------------------------------------ */
/* ชั้นข้อมูล                                                          */
/* ------------------------------------------------------------------ */
function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) err_('ไม่พบชีต ' + name + ' กรุณารัน setup()', 'SETUP');
  return sh;
}
function cols_(name) { return SCHEMA[name]; }
const DATE_COLS = { date: 1, boardDate: 1, videoDate: 1, pendingFrom: 1, postLockUntil: 1, gateWaive: 1, lastStatsDate: 1, lastBoardDate: 1 };
const GROUP_COLS = { groupId: 1, viewerGroupId: 1, signupGroupId: 1, requestedGroupId: 1, pendingGroupId: 1 };
/** แปลงค่าที่ Sheets อาจแปลงเป็นวันที่/ตัวเลขกลับเป็นข้อความรูปแบบที่ระบบใช้ */
function cellStr_(col, v) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, TZ, DATE_COLS[col] ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
  }
  if (typeof v === 'number' && GROUP_COLS[col] && v >= 0 && v < 100) return pad_(v, 2);
  return String(v);
}
function rowToObj_(name, arr, rowNo) {
  const c = cols_(name); const o = { _row: rowNo };
  for (let i = 0; i < c.length; i++) o[c[i]] = cellStr_(c[i], arr[i]);
  return o;
}
function objToRow_(name, o) { return cols_(name).map(k => clean_(o[k])); }
function readAll_(name) {
  if (MEMO['all:' + name]) return MEMO['all:' + name];
  const sh = sheet_(name); const last = sh.getLastRow(); const n = cols_(name).length;
  const out = [];
  if (last >= 2) {
    const vals = sh.getRange(2, 1, last - 1, n).getValues();
    for (let i = 0; i < vals.length; i++) out.push(rowToObj_(name, vals[i], i + 2));
  }
  MEMO['all:' + name] = out;
  return out;
}
function forget_(name) {
  Object.keys(MEMO).forEach(k => { if (k.indexOf(name) >= 0 && k !== 'ss') delete MEMO[k]; });
}
function ensureRows_(sh, need, ncol) {
  const max = sh.getMaxRows();
  if (need > max) {
    const add = need - max + 500;
    sh.insertRowsAfter(max, add);
    sh.getRange(max + 1, 1, add, ncol).setNumberFormat('@');
  }
}
function appendRows_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name); const n = cols_(name).length; const last = sh.getLastRow();
  if (objs.length === 1 && !HELD) {
    // ไม่ได้ถือ lock (เช่น บันทึกคลิก) → appendRow ปลอดภัยเมื่อหลายคนเขียนพร้อมกัน
    ensureRows_(sh, last + 50, n);
    // ใส่ ' นำหน้าทุกค่า ไม่อย่างนั้น appendRow จะแปลง "06" เป็น 6 และวันที่เป็นค่าวันที่
    sh.appendRow(objToRow_(name, objs[0]).map(x => (x === '' || x.charAt(0) === "'") ? x : "'" + x));
    forget_(name);
    return;
  }
  ensureRows_(sh, last + objs.length, n);
  const rng = sh.getRange(last + 1, 1, objs.length, n);
  rng.setNumberFormat('@');
  rng.setValues(objs.map(o => objToRow_(name, o)));
  forget_(name);
}
function updateObj_(name, o) {
  const n = cols_(name).length;
  sheet_(name).getRange(o._row, 1, 1, n).setValues([objToRow_(name, o)]);
  forget_(name);
}
function cellDate_(sh, r) { return cellStr_('date', sh.getRange(r, 1).getValue()); }
/** แถวแรกที่ date >= d (ถ้าไม่มี คืน last+1) — ชีตต้องเรียงตามวันที่ */
function firstRowGE_(name, d) {
  const sh = sheet_(name); const last = sh.getLastRow(); if (last < 2) return 2;
  const ck = 'frg:' + name + ':' + d + ':' + getSetting_('archiveVersion');
  const hit = cache_().get(ck);
  if (hit && Number(hit) <= last) return Number(hit);
  let lo = 2, hi = last + 1;
  while (lo < hi) { const mid = (lo + hi) >> 1; if (cellDate_(sh, mid) < d) lo = mid + 1; else hi = mid; }
  // แถวแรกของวันจะไม่เปลี่ยนเมื่อมีแถวของวันนั้นแล้ว (จนกว่า archive จะลบแถวเก่า → archiveVersion เปลี่ยน)
  if (lo <= last && (d < today_() || cellDate_(sh, lo) === d)) cache_().put(ck, String(lo), 21600);
  return lo;
}
/** อ่านแถวที่ from <= date <= to */
function rowsBetween_(name, from, to, colFrom, colCount) {
  const sh = sheet_(name); const last = sh.getLastRow(); if (last < 2) return [];
  const start = firstRowGE_(name, from); if (start > last) return [];
  let end;
  if (cellDate_(sh, last) <= to) end = last;
  else end = firstRowGE_(name, addDays_(to, 1)) - 1;
  if (end < start) return [];
  const n = cols_(name).length;
  const vals = sh.getRange(start, 1, end - start + 1, n).getValues();
  const out = [];
  for (let i = 0; i < vals.length; i++) out.push(rowToObj_(name, vals[i], start + i));
  return out;
}
function dayRows_(name, d) {
  const k = 'day:' + name + ':' + d;
  if (!MEMO[k]) MEMO[k] = rowsBetween_(name, d, d);
  return MEMO[k];
}

/* ---------- Settings ---------- */
function settings_() {
  if (MEMO.settings) return MEMO.settings;
  let s = null; const c = cache_().get('settings');
  if (c) { try { s = JSON.parse(c); } catch (e) { s = null; } }
  if (!s) {
    s = Object.assign({}, DEFAULT_SETTINGS);
    readAll_('Settings').forEach(r => { s[r.key] = r.value; });
    cache_().put('settings', JSON.stringify(s), 300);
  }
  MEMO.settings = s; return s;
}
function getSetting_(k) { const v = settings_()[k]; return v == null ? DEFAULT_SETTINGS[k] : v; }
function num_(k) { return Number(getSetting_(k)); }
function setSetting_(k, v) {
  const rows = readAll_('Settings'); const r = rows.find(x => x.key === k);
  if (r) { r.value = String(v); r.updatedAt = ts_(); updateObj_('Settings', r); }
  else appendRows_('Settings', [{ key: k, value: String(v), updatedAt: ts_() }]);
  cache_().remove('settings'); delete MEMO.settings;
}
function nextUid_() {
  const n = num_('seqUid') + 1; setSetting_('seqUid', n); return 'U' + pad_(n, 6);
}

/* ---------- Groups ---------- */
function groups_() {
  if (MEMO.groups) return MEMO.groups;
  let g = null; const c = cache_().get('groups');
  if (c) { try { g = JSON.parse(c); } catch (e) { g = null; } }
  if (!g) { g = readAll_('Groups'); cache_().put('groups', JSON.stringify(g), 300); }
  MEMO.groups = g; return g;
}
function group_(gid) { return groups_().find(g => g.groupId === gid) || null; }
function groupName_(gid) { const g = group_(gid); return g ? g.name : gid; }
function forgetGroups_() { cache_().remove('groups'); delete MEMO.groups; forget_('Groups'); }
function inviteCode_() {
  const ch = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let s = '';
  for (let i = 0; i < 6; i++) s += ch[Math.floor(Math.random() * ch.length)];
  return s;
}

/* ---------- Members ---------- */
function members_() { return readAll_('Members'); }
function memberByUid_(uid, fresh) {
  if (!fresh) {
    const c = cache_().get('u:' + uid);
    if (c) { try { return JSON.parse(c); } catch (e) { /* อ่านใหม่ */ } }
  }
  const m = members_().find(x => x.uid === uid) || null;
  if (m) cache_().put('u:' + uid, JSON.stringify(m), 600);
  return m;
}
function saveMember_(m) {
  updateObj_('Members', m);
  cache_().remove('u:' + m.uid);
}
/** รหัสประจำตัวแบบใหม่ไม่ผูกกับบอร์ด (รหัสเดิม RM-xx-xxxxx ยังใช้ได้) */
function nextMemberId_() {
  const n = num_('seqMember') + 1; setSetting_('seqMember', n); return 'RM-' + pad_(n, 5);
}
/** ย้ายสมาชิกไปบอร์ดตามลิงก์ — วันละ 1 บอร์ด: ถ้าลงลิงก์ของวันที่เปิดรับอยู่แล้ว จะย้ายไม่ได้จนรอบถัดไป */
function joinBoard_(m, g) {
  const X = postDate_();
  if (m.groupId === g.groupId) return { ok: true, msg: 'คุณอยู่ ' + g.name + ' แล้ว' };
  const mine = myVideos_(X, m.uid);
  if (mine.length) {
    const hb = boardById_(X, mine[0].boardId);
    return { ok: false, msg: 'วันที่ ' + thaiDate_(X) + ' คุณลงลิงก์ใน ' + (hb ? groupName_(hb.groupId) : 'บอร์ดเดิม') + ' แล้ว (วันละ 1 บอร์ด) ใช้ลิงก์ ' + g.name + ' ได้ในรอบถัดไป' };
  }
  m.groupId = g.groupId; m.requestedGroupId = ''; m.pendingGroupId = ''; m.pendingFrom = '';
  saveMember_(m);
  return { ok: true, msg: 'เข้า ' + g.name + ' แล้ว ลงลิงก์ของวันที่ ' + thaiDate_(X) + ' ได้เลย' };
}
function publicMember_(m) {
  return {
    uid: m.uid, memberId: m.memberId, username: m.displayName || m.username, role: m.role, status: m.status,
    groupId: m.groupId, groupName: groupName_(m.groupId), mustChange: m.mustChange === '1',
    pendingGroupId: m.pendingGroupId, pendingGroupName: m.pendingGroupId ? groupName_(m.pendingGroupId) : '',
    pendingFrom: m.pendingFrom, requestedGroupId: m.requestedGroupId, notice: m.notice,
    createdAt: m.createdAt, approvedAt: m.approvedAt, idHistory: m.idHistory,
    loginName: m.username, hasPassword: !!m.passHash, lineLinked: !!m.lineUserId,
  };
}

/* ---------- รหัสผ่าน ---------- */
function hashPw_(pw, salt) {
  let h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  const saltBytes = Utilities.newBlob(salt).getBytes();
  for (let i = 0; i < HASH_ITER; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h.concat(saltBytes));
  }
  return 'v1$' + HASH_ITER + '$' + bytesToHex_(h);
}
function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }
function tempPassword_() {
  const ch = 'abcdefghjkmnpqrstuvwxyz23456789'; let s = '';
  for (let i = 0; i < 8; i++) s += ch[Math.floor(Math.random() * ch.length)];
  return s;
}
function validUsername_(u) { return /^[a-z0-9_]{4,20}$/.test(u); }

/* ---------- Sessions ---------- */
function createSession_(uid) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const exp = new Date(now_().getTime() + TOKEN_DAYS * 86400000);
  appendRows_('Sessions', [{ token: token, uid: uid, createdAt: ts_(), expiresAt: String(exp.getTime()), revoked: '' }]);
  cache_().put('t:' + token, uid + '|' + exp.getTime(), 21600);
  return token;
}
function sessionUid_(token) {
  if (!token || !/^[a-f0-9]{40,80}$/.test(token)) return null;
  let v = cache_().get('t:' + token);
  if (v === 'X') return null;
  if (!v) {
    const s = readAll_('Sessions').find(x => x.token === token);
    if (!s || s.revoked) { cache_().put('t:' + token, 'X', 600); return null; }
    v = s.uid + '|' + s.expiresAt; cache_().put('t:' + token, v, 21600);
  }
  const p = v.split('|');
  if (Number(p[1]) < now_().getTime()) return null;
  return p[0];
}
function revokeSessions_(uid, exceptToken) {
  readAll_('Sessions').filter(s => s.uid === uid && !s.revoked && s.token !== exceptToken).forEach(s => {
    s.revoked = ts_(); updateObj_('Sessions', s); cache_().put('t:' + s.token, 'X', 21600);
  });
}

/* ------------------------------------------------------------------ */
/* บอร์ดและคลิป                                                        */
/* ------------------------------------------------------------------ */
/** บอร์ดของวัน (cache ร่วมกันทุกคน — การแก้ไขบอร์ดทุกจุดอ่านจากชีตใหม่และ bump เวอร์ชัน) */
function boardsOf_(date) {
  const vk = 'bd:' + date + ':' + ver_('boards:' + date) + ':' + getSetting_('archiveVersion');
  if (MEMO[vk]) return MEMO[vk];
  let v = getBig_(vk);
  if (!v) {
    v = dayRows_('Boards', date).filter(b => b.status !== 'deleted').map(b => { const o = Object.assign({}, b); delete o._row; return o; });
    putBig_(vk, v, 600);
  }
  MEMO[vk] = v; return v;
}
function boardsFresh_(date) { forget_('Boards'); return dayRows_('Boards', date).filter(b => b.status !== 'deleted'); }
/** เวลาตัดรอบ: ก่อนเวลานี้ลงลิงก์ของวันนี้ ตั้งแต่เวลานี้ลงลิงก์ของวันถัดไป */
function cutoff_() { return getSetting_('postUntil'); }
/** วันที่ของบอร์ดที่เปิดรับลิงก์ตอนนี้ */
function postDate_() { return hm_() < cutoff_() ? today_() : addDays_(today_(), 1); }
/** วันที่ของบอร์ดของแถวคลิป/คลิก (ข้อมูลเก่าไม่มี boardDate ใช้ date) */
function vDate_(x) { return x.boardDate || x.date; }
function ensureBoards_(date) {
  const have = {}; boardsOf_(date).forEach(b => { if (b.boardNo === '1') have[b.groupId] = 1; });
  const add = [];
  if (groups_().every(g => g.status !== 'active' || have[g.groupId])) return;
  groups_().filter(g => g.status === 'active' && !have[g.groupId]).forEach(g => add.push(newBoardObj_(date, g.groupId, 1, null)));
  if (add.length) {
    const lock = HELD ? null : LockService.getScriptLock(); if (lock) { lock.waitLock(20000); HELD = true; }
    try {
      const have2 = {}; boardsFresh_(date).forEach(b => { if (b.boardNo === '1') have2[b.groupId] = 1; });
      const add2 = add.filter(b => !have2[b.groupId]);
      if (add2.length) appendRows_('Boards', add2);
    } finally { if (lock) { HELD = false; lock.releaseLock(); } }
    forget_('Boards'); bump_('boards:' + date);
  }
}
function newBoardObj_(date, gid, no, tpl) {
  return {
    date: date, boardId: date + '_' + gid + '_' + pad_(no, 2), groupId: gid, boardNo: String(no), status: 'open',
    postUntil: cutoff_(), viewUntil: tpl ? tpl.viewUntil : getSetting_('viewUntil'),
    maxClips: tpl ? tpl.maxClips : getSetting_('maxMembers'), // คอลัมน์ maxClips = จำนวนคนสูงสุดในบอร์ด
    closed: tpl ? tpl.closed : '', createdAt: ts_(),
  };
}
function boardById_(date, boardId) { return boardsOf_(date).find(b => b.boardId === boardId) || null; }
function groupBoards_(date, gid) {
  return boardsOf_(date).filter(b => b.groupId === gid).sort((a, b) => Number(a.boardNo) - Number(b.boardNo));
}
function memberCap_(b) { return Number(b.maxClips) || num_('maxMembers'); }
function canPostBoard_(b) { return !!b && b.closed !== '1' && b.date === postDate_(); }
/** บอร์ดวันที่ d ดูได้: วันนี้ถึง viewUntil และบอร์ดพรุ่งนี้ตั้งแต่เวลาตัดรอบ */
function canViewDate_(d, viewUntil) {
  const t = today_(); const h = hm_();
  if (d === t) return h <= (viewUntil || getSetting_('viewUntil'));
  if (d === addDays_(t, 1)) return h >= cutoff_();
  return false;
}
function canViewBoard_(b) { return !!b && canViewDate_(b.date, b.viewUntil); }

/** คลิปของบอร์ดวันที่ date (สร้างวันก่อนหน้าหรือวันนั้น) */
function dayVideos_(date, fresh) {
  const k = 'vids:' + date; const vk = k + ':' + ver_(k);
  if (!fresh && MEMO[vk]) return MEMO[vk];
  let v = fresh ? null : getBig_(vk);
  if (!v) {
    forget_('Videos');
    v = rowsBetween_('Videos', addDays_(date, -1), date).filter(x => vDate_(x) === date)
      .map(x => { delete x._row; x.boardDate = vDate_(x); return x; });
    if (!fresh) putBig_(vk, v, 600);
  }
  MEMO[vk] = v; return v;
}
function videoRow_(date, videoId) { return rowsBetween_('Videos', addDays_(date, -1), date).find(x => x.videoId === videoId && vDate_(x) === date) || null; }
/** เพิ่มคลิปใหม่ลง cache ทันที (คนอื่นไม่ต้องอ่านชีต Videos ใหม่) — ใช้หลัง appendRows_ ขณะถือ lock */
function videosAdded_(date, list, v) {
  const nv = Object.assign({}, v); delete nv._row;
  const all = list.map(x => { const o = Object.assign({}, x); delete o._row; return o; }).concat([nv]);
  bump_('vids:' + date); forget_('Videos');
  Object.keys(MEMO).forEach(k => { if (k.indexOf('vids:') === 0) delete MEMO[k]; });
  const vk = 'vids:' + date + ':' + ver_('vids:' + date);
  putBig_(vk, all, 600); MEMO[vk] = all;
}
function videosChanged_(date) { bump_('vids:' + date); forget_('Videos'); Object.keys(MEMO).forEach(k => { if (k.indexOf('vids:') === 0) delete MEMO[k]; }); }
function liveVideos_(date) { return dayVideos_(date).filter(v => v.status === 'active'); }
/** ลิงก์ของสมาชิกในวันนั้น เรียงตามเวลาที่ลง */
function myVideos_(date, uid) {
  return dayVideos_(date).filter(v => v.uid === uid && v.isAdmin !== '1' && v.status !== 'deleted')
    .sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)));
}
function homeBoardId_(date, uid) { const m = myVideos_(date, uid); return m.length ? m[0].boardId : ''; }
/** คลิปแอดมินที่บอร์ดของกลุ่ม gid เห็น */
function adminFor_(date, gid) { return liveVideos_(date).filter(v => v.isAdmin === '1' && (v.groupId === '*' || v.groupId === gid)); }
/** คลิปเพื่อนที่ต้องดูให้ครบ (ไม่รวมของตัวเองและคลิปแอดมิน) */
function watchList_(date, uid, homeId) {
  if (!homeId) return [];
  return liveVideos_(date).filter(v => v.boardId === homeId && v.isAdmin !== '1' && v.uid !== uid);
}
/** จำนวนคนในบอร์ด (นับคนที่มีลิงก์ในบอร์ดนั้น) */
function boardMembers_(vids, boardId) {
  const u = {}; vids.forEach(v => { if (v.boardId === boardId && v.isAdmin !== '1' && v.status !== 'deleted') u[v.uid] = 1; });
  return Object.keys(u).length;
}
/** บอร์ดที่สมาชิกเลือกไว้ (คืน null ถ้าปิดหรือเต็ม) */
function pickBoard_(date, gid, vids, peek) {
  const bs = groupBoards_(date, gid);
  if (!bs.length) return null;
  // ระบบบอร์ด: 1 ลิงก์ = 1 บอร์ดต่อวัน ไม่เปิดบอร์ดล้นอัตโนมัติ
  const b = bs[0];
  if (b.closed === '1') return null;
  const free = memberCap_(b) - boardMembers_(vids, b.boardId);
  if (free <= 0) return null;
  b._free = free; return b;
}
/** ตรวจว่าลงลิงก์ของวันที่ X ได้ไหม (ต้องส่งหลักฐานผ่านครบทุกคลิปในบอร์ดล่าสุดก่อน / ไม่ถูกล็อก) */
function gate_(m, X) {
  if (m.gateWaive && m.gateWaive >= X) return { ok: true };
  if (m.postLockUntil && m.postLockUntil >= X) {
    return { ok: false, code: 'LOCKED', lockUntil: m.postLockUntil, msg: 'ถูกล็อกการลงลิงก์ถึงวันที่ ' + thaiDate_(m.postLockUntil) + ' เพราะดูคลิปเพื่อนไม่ครบ ลงได้อีกครั้งเป็นลิงก์ของวันที่ ' + thaiDate_(addDays_(m.postLockUntil, 1)) };
  }
  const d = pendingDate_(m, X);
  if (!d) return { ok: true };
  const left = workLeft_(m.uid, d);
  return { ok: false, code: 'GATE', missing: left, prev: d, msg: 'ส่งหลักฐานคลิปในบอร์ดวันที่ ' + thaiDate_(d) + ' ให้ผ่านครบก่อน (เหลือ ' + left + ' คลิป) จึงจะลงลิงก์ของวันที่ ' + thaiDate_(X) + ' ได้' };
}
/** งานในบอร์ด = คลิป Supporter ของบอร์ดนั้น + คลิปเพื่อน (ไม่รวมคลิปตัวเอง) */
function workList_(date, uid, homeId) {
  if (!homeId) return [];
  const hb = boardById_(date, homeId); if (!hb) return [];
  return adminFor_(date, hb.groupId).concat(watchList_(date, uid, homeId));
}
function proofOk_(s) { return s === 'auto' || s === 'approved'; }
/** สถานะหลักฐานของสมาชิก สำหรับคลิปของบอร์ดวันที่ date (รวมที่ส่งย้อนหลังจนถึงวันนี้) */
function proofsFor_(uid, date) {
  const t = today_(); const from = addDays_(date, -1);
  if (from >= addDays_(t, -1)) return myProofs_(uid);
  const k = 'prfd:' + uid + ':' + date; const c = cache_().get(k);
  if (c) { try { return JSON.parse(c); } catch (e) { /* อ่านใหม่ */ } }
  const m = {}; rowsBetween_('Proofs', from, t).forEach(p => { if (p.uid === uid) m[p.videoId] = p.status; });
  cache_().put(k, JSON.stringify(m), 120);
  return m;
}
/** จำนวนคลิปที่ยังไม่มีหลักฐานผ่าน ในบอร์ดของสมาชิกวันที่ date */
function workLeft_(uid, date) {
  const hid = homeBoardId_(date, uid); if (!hid) return 0;
  const pr = proofsFor_(uid, date);
  return workList_(date, uid, hid).filter(v => !proofOk_(pr[v.videoId])).length;
}
/** วันที่ของบอร์ดล่าสุด (ก่อนวันที่ X) ที่สมาชิกยังส่งงานไม่ครบ — ไม่มีคืน '' */
function pendingDate_(m, X) {
  let d = m.lastBoardDate || '';
  if (!d) { const p = addDays_(X, -1); if (homeBoardId_(p, m.uid)) d = p; } // สมาชิกที่ยังไม่มีค่านี้
  if (!d || d >= X) return '';
  if (d < addDays_(today_(), -55)) return ''; // ข้อมูลเก่ากว่านี้ถูกย้ายไป archive แล้ว
  if (m.gateWaive && m.gateWaive >= X) return '';
  return workLeft_(m.uid, d) > 0 ? d : '';
}

/* ---------- URL ---------- */
function parseClipUrl_(raw) {
  let s = String(raw || '').trim();
  const m = s.match(/https?:\/\/[^\s]+/i); if (m) s = m[0];
  const mm = s.match(/^(https?):\/\/([^/?#]+)([^?#]*)(\?[^#]*)?/i);
  if (!mm) return null;
  let host = mm[2].toLowerCase().replace(/^(www|m|web|mbasic|l)\./, '');
  let path = mm[3].replace(/\/+$/, '') || '/';
  const query = mm[4] || '';
  let platform = '';
  if (/^(facebook\.com|fb\.watch|fb\.com)$/.test(host)) platform = 'facebook';
  else if (/^(instagram\.com|instagr\.am)$/.test(host)) platform = 'instagram';
  else return null;
  if (platform === 'instagram' && !/^\/(reel|reels|p|tv|share)\//.test(path + '/')) return null;
  if (platform === 'facebook' && host !== 'fb.watch' && path === '/') return null;
  let keep = '';
  if (platform === 'facebook' && query) {
    const ps = query.slice(1).split('&').filter(p => /^(v|story_fbid|id|video_id)=/.test(p));
    if (ps.length) keep = '?' + ps.sort().join('&');
  }
  if (host === 'fb.com') host = 'facebook.com';
  return { url: 'https://' + mm[2].toLowerCase() + mm[3] + query, norm: host + path.toLowerCase() + keep, platform: platform };
}

/* ---------- ชื่อสินค้า / หลักฐาน ---------- */
function normName_(s) {
  s = String(s || '').normalize('NFC').toLowerCase();
  s = s.replace(/\.{3,}|…/g, '');
  s = s.replace(/[()[\]{}（）【】「」『』<>〈〉《》]/g, '');
  try { s = s.replace(/\p{Extended_Pictographic}/gu, ''); } catch (e) { /* ข้าม */ }
  s = s.replace(/[‍️⃣\u{1F1E6}-\u{1F1FF}\u{1F3FB}-\u{1F3FF}]/gu, '');
  s = s.replace(/\s+/g, '');
  return s;
}
function bigramSim_(a, b) {
  if (a === b) return 1; if (a.length < 2 || b.length < 2) return 0;
  const m = {}; for (let i = 0; i < a.length - 1; i++) { const g = a.substr(i, 2); m[g] = (m[g] || 0) + 1; }
  let inter = 0; for (let i = 0; i < b.length - 1; i++) { const g = b.substr(i, 2); if (m[g] > 0) { m[g]--; inter++; } }
  return (2 * inter) / (a.length - 1 + b.length - 1);
}
function matchName_(given, expected) {
  const a = normName_(given), b = normName_(expected);
  if (!a || !b) return { ok: false, score: 0 };
  const sim = bigramSim_(a, b);
  const shorter = Math.min(a.length, b.length);
  if (shorter >= 6 && (a.indexOf(b) >= 0 || b.indexOf(a) >= 0)) return { ok: true, score: Math.max(sim, 0.99) };
  if (a.length >= 20 && b.length >= 20 && a.slice(0, 20) === b.slice(0, 20)) return { ok: true, score: Math.max(sim, 0.95) };
  return { ok: sim >= num_('proofSimilarity'), score: sim };
}

/* ------------------------------------------------------------------ */
/* คลิก                                                               */
/* ------------------------------------------------------------------ */
/** คลิกของบอร์ดวันที่ date (คลิกได้ตั้งแต่เย็นวันก่อนหน้า) */
function dayClicks_(date) {
  const k = 'clk:' + date;
  if (!MEMO[k]) MEMO[k] = rowsBetween_('Clicks', addDays_(date, -1), date < today_() ? today_() : date).filter(c => vDate_(c) === date);
  return MEMO[k];
}
function myClicks_(date, uid) {
  const k = 'myc:' + date + ':' + uid; const c = cache_().get(k);
  if (c) { try { return JSON.parse(c); } catch (e) { /* อ่านใหม่ */ } }
  const map = {}; const t = {};
  dayClicks_(date).forEach(x => { if (x.uid === uid) { map[x.videoId] = (map[x.videoId] || 0) + 1; if (!t[x.videoId] || x.ts > t[x.videoId]) t[x.videoId] = x.ts; } });
  cache_().put(k, JSON.stringify(map), 21600);
  cache_().put('myt:' + date + ':' + uid, JSON.stringify(t), 21600);
  return map;
}
/** เวลาที่สมาชิกกดแต่ละคลิปล่าสุด (ใช้เรียงคลิปที่ดูแล้วไว้ท้ายรายการ) */
function myTimes_(date, uid) {
  const k = 'myt:' + date + ':' + uid; const c = cache_().get(k);
  if (c) { try { return JSON.parse(c); } catch (e) { /* อ่านใหม่ */ } }
  cache_().remove('myc:' + date + ':' + uid); myClicks_(date, uid);
  const c2 = cache_().get(k); try { return c2 ? JSON.parse(c2) : {}; } catch (e) { return {}; }
}
/** จำนวนคนดูไม่ซ้ำของทุกคลิปในวันนั้น (คำนวณครั้งเดียวแล้วใช้ร่วมกันทุกคน 60 วินาที) */
function videoViewers_(date) {
  const k = 'vv:' + date; const hit = getBig_(k); if (hit) return hit;
  const m = {}; dayClicks_(date).forEach(c => { (m[c.videoId] = m[c.videoId] || {})[c.uid] = 1; });
  const out = {}; Object.keys(m).forEach(v => { out[v] = Object.keys(m[v]).length; });
  putBig_(k, out, 60);
  return out;
}
function recordVisit_(m) {
  const d = today_(); const k = 'vis:' + d + ':' + m.uid;
  if (cache_().get(k)) return;
  cache_().put(k, '1', 21600);
  appendRows_('Visits', [{ date: d, ts: ts_(), uid: m.uid, groupId: m.groupId }]);
}

/* ------------------------------------------------------------------ */
/* คำนวณผลรายวัน (ตามวันของบอร์ด)                                      */
/* ------------------------------------------------------------------ */
/** ผลรายวันแบบยอมช้าได้ 60 วินาที (สำหรับหน้าสมาชิก ไม่ต้องคำนวณใหม่ทุกครั้งที่มีคนลงลิงก์) */
function computeDayLoose_(date) {
  const k = 'dayL:' + date; const hit = getBig_(k); if (hit) return hit;
  const d = computeDay_(date); putBig_(k, d, 60); return d;
}
function computeDay_(date, nocache) {
  const ck = 'day:' + date + ':' + ver_('vids:' + date) + ':' + ver_('boards:' + date);
  if (!nocache) { const hit = getBig_(ck); if (hit) return hit; }
  const vids = dayVideos_(date, true);
  const live = vids.filter(v => v.status === 'active');
  const clicks = dayClicks_(date);
  const cut = cutoff_(); const prev = addDays_(date, -1);
  const visits = rowsBetween_('Visits', prev, date).filter(v => v.date === date || String(v.ts).slice(11, 16) >= cut);
  const boards = boardsOf_(date);
  const adjs = readAll_('Adjustments').filter(a => a.videoDate === date && a.status === 'active');
  const visited = {}; visits.forEach(v => { visited[v.uid] = 1; });

  const home = {}; const postsBy = {};
  vids.filter(v => v.isAdmin !== '1' && v.status !== 'deleted').sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt))).forEach(v => {
    postsBy[v.uid] = (postsBy[v.uid] || 0) + 1;
    if (!home[v.uid]) home[v.uid] = v.boardId;
  });
  const boardLive = {}; live.filter(v => v.isAdmin !== '1').forEach(v => { (boardLive[v.boardId] = boardLive[v.boardId] || []).push(v); });

  const byUser = {}; const vstat = {}; const hourly = {};
  vids.forEach(v => { vstat[v.videoId] = { total: 0, viewers: {}, byGroup: {}, copy: 0 }; });
  clicks.forEach(c => {
    (byUser[c.uid] = byUser[c.uid] || {})[c.videoId] = 1;
    const s = vstat[c.videoId];
    if (s) {
      s.total++; s.viewers[c.uid] = (s.viewers[c.uid] || 0) + 1;
      const g = s.byGroup[c.viewerGroupId] = s.byGroup[c.viewerGroupId] || { total: 0, viewers: {} };
      g.total++; g.viewers[c.uid] = 1; if (c.channel === 'copy') s.copy++;
    }
    const h = c.date === date ? String(c.ts).slice(11, 13) : 'p'; const gk = c.viewerGroupId + '|' + h; hourly[gk] = (hourly[gk] || 0) + 1;
  });
  const clickCount = {}; clicks.forEach(c => { clickCount[c.uid] = (clickCount[c.uid] || 0) + 1; });

  const proofBy = {}; rowsBetween_('Proofs', prev, date > today_() ? date : today_()).forEach(p => { (proofBy[p.uid] = proofBy[p.uid] || {})[p.videoId] = p.status; });
  const mem = [];
  members_().filter(m => m.role === 'member' && m.status === 'active' && m.approvedAt && m.approvedAt.slice(0, 10) <= date)
    .forEach(m => {
      const hb = home[m.uid] || '';
      const hbo = hb ? boards.find(x => x.boardId === hb) : null;
      const watch = hb ? live.filter(v => v.isAdmin === '1' && hbo && (v.groupId === '*' || v.groupId === hbo.groupId)).concat((boardLive[hb] || []).filter(v => v.uid !== m.uid)) : [];
      const okp = proofBy[m.uid] || {};
      let viewed = 0; const miss = [];
      watch.forEach(v => { if (proofOk_(okp[v.videoId])) viewed++; else miss.push(v.videoId); });
      const t = watch.length;
      let st;
      if (hb) st = viewed >= t ? STATUS.PASS : (viewed === 0 ? STATUS.NOHELP : STATUS.UNDER);
      else if (m.postLockUntil && m.postLockUntil >= date && !(m.gateWaive && m.gateWaive >= date)) st = STATUS.LOCKED;
      else st = (visited[m.uid] || clickCount[m.uid]) ? STATUS.NOPOST : STATUS.ABSENT;
      const b = hb ? boards.find(x => x.boardId === hb) : null;
      mem.push({
        uid: m.uid, memberId: m.memberId, username: m.displayName || m.username, groupId: b ? b.groupId : m.groupId,
        boardId: hb, boardNo: b ? b.boardNo : '', posts: postsBy[m.uid] || 0, viewed: viewed, target: t, missing: t - viewed,
        status: st, clicksMade: clickCount[m.uid] || 0, lockUntil: m.postLockUntil || '',
      });
    });

  const homeMembers = {}; mem.forEach(x => { if (x.boardId) (homeMembers[x.boardId] = homeMembers[x.boardId] || []).push(x.uid); });
  const boardGroup = {}; boards.forEach(b => { boardGroup[b.boardId] = b.groupId; });
  const adjSum = {}; adjs.forEach(a => { adjSum[a.videoId] = (adjSum[a.videoId] || 0) + Number(a.delta); });
  const vlist = vids.map(v => {
    const s = vstat[v.videoId]; const uniq = Object.keys(s.viewers).length;
    let audience;
    if (v.isAdmin === '1') audience = mem.filter(x => x.boardId && (v.groupId === '*' || boardGroup[x.boardId] === v.groupId)).length;
    else audience = (homeMembers[v.boardId] || []).filter(u => u !== v.uid).length;
    const byGroup = {}; Object.keys(s.byGroup).forEach(g => { byGroup[g] = { total: s.byGroup[g].total, unique: Object.keys(s.byGroup[g].viewers).length }; });
    return {
      videoId: v.videoId, boardId: v.boardId, groupId: v.groupId, uid: v.uid, memberId: v.memberId,
      productName: v.productName, platform: v.platform, isAdmin: v.isAdmin === '1', status: v.status, slot: v.slot,
      url: v.url, createdAt: v.createdAt, total: s.total, unique: uniq, repeat: s.total - uniq, copy: s.copy,
      notYet: Math.max(0, audience - uniq), audience: audience, adjust: adjSum[v.videoId] || 0,
      adjusted: s.total + (adjSum[v.videoId] || 0), byGroup: byGroup, boardDate: date,
    };
  });
  const res = { date: date, computedAt: ts_(), members: mem, videos: vlist, boards: boards.map(b => { const o = Object.assign({}, b); delete o._row; return o; }), hourly: hourly };
  putBig_(ck, res, 60);
  return res;
}

/* ------------------------------------------------------------------ */
/* Web App                                                             */
/* ------------------------------------------------------------------ */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'Reellife', version: APP_VERSION, time: ts_() }))
    .setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  MEMO = {}; HELD = false;
  try { autoMigrate_(); } catch (mx) { console.error('autoMigrate', mx && mx.stack); }
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, data: route_(body) };
  } catch (ex) {
    out = { ok: false, error: ex.userMsg || ('ระบบขัดข้อง: ' + (ex && ex.message)), code: ex.code || 'ERR' };
    if (!ex.userMsg) console.error(ex && ex.stack);
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

const PUBLIC = { ping: 1, config: 1, inviteInfo: 1, register: 1, login: 1, lineLogin: 1 };
const ALLOW_MUSTCHANGE = { me: 1, changePassword: 1, logout: 1 };
const PENDING_OK = { me: 1, changePassword: 1, logout: 1, linkLine: 1 };

function route_(b) {
  const a = String(b.action || '');
  const H = HANDLERS[a];
  if (!H) err_('ไม่รู้จักคำสั่ง ' + a);
  if (PUBLIC[a]) return H(null, b);
  const uid = sessionUid_(String(b.token || ''));
  if (!uid) err_('กรุณาเข้าสู่ระบบใหม่', 'AUTH');
  const me = memberByUid_(uid);
  if (!me) err_('ไม่พบบัญชี', 'AUTH');
  if (me.status === 'suspended') err_('บัญชีถูกระงับ ติดต่อแอดมิน', 'AUTH');
  if (me.status === 'rejected') err_('การสมัครไม่ได้รับอนุมัติ', 'AUTH');
  if (me.mustChange === '1' && !ALLOW_MUSTCHANGE[a]) err_('กรุณาตั้งรหัสผ่านใหม่ก่อน', 'MUSTCHANGE');
  if (me.status === 'pending' && !PENDING_OK[a]) err_('บัญชีรออนุมัติจากแอดมิน', 'PENDING');
  if (a.indexOf('admin') === 0 && me.role !== 'admin') err_('ไม่มีสิทธิ์', 'FORBIDDEN');
  me._token = String(b.token);
  return H(me, b);
}
function needAdmin_(me) { if (me.role !== 'admin') err_('ไม่มีสิทธิ์', 'FORBIDDEN'); }
function logBoard_(by, action, detail) {
  appendRows_('BoardLog', [{ date: today_(), ts: ts_(), by: by, action: action, detail: typeof detail === 'string' ? detail : JSON.stringify(detail) }]);
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) err_('ระบบกำลังยุ่ง กรุณาลองใหม่อีกครั้ง', 'BUSY');
  HELD = true;
  try { MEMO = { ss: MEMO.ss }; return fn(); } finally { HELD = false; lock.releaseLock(); }
}

/* ------------------------------------------------------------------ */
/* Handlers                                                            */
/* ------------------------------------------------------------------ */
const HANDLERS = {
  ping: () => ({ pong: true, time: ts_(), version: APP_VERSION }),

  config: () => ({ liffId: getSetting_('liffId') || '', siteUrl: getSetting_('siteUrl') || '', version: APP_VERSION }),

  /** สมัคร/เข้าสู่ระบบด้วยบัญชี LINE (LIFF) — ส่ง idToken จาก liff.getIDToken() */
  lineLogin: (_, b) => {
    const info = verifyLine_(String(b.idToken || ''));
    const code = String(b.code || '').toUpperCase().trim();
    return withLock_(() => {
      let m = members_().find(x => x.lineUserId === info.sub && x.status !== 'rejected');
      if (m) {
        if (m.status === 'suspended') err_('บัญชีถูกระงับ ติดต่อแอดมิน');
        m.failCount = '0'; m.lockUntil = ''; saveMember_(m);
        let joinMsg = '';
        if (code && m.role === 'member') { const g0 = readAll_('Groups').find(x => x.inviteCode === code && x.status === 'active'); if (g0) joinMsg = joinBoard_(m, g0).msg; }
        const token = createSession_(m.uid);
        if (m.status === 'active' && m.role === 'member') recordVisit_(m);
        return { token: token, me: publicMember_(m), created: false, joinMsg: joinMsg };
      }
      if (!code) err_('บัญชี LINE นี้ยังไม่ได้สมัคร กดลิงก์บอร์ดที่แอดมินส่งให้', 'NEED_INVITE');
      const g = readAll_('Groups').find(x => x.inviteCode === code && x.status === 'active');
      if (!g) err_('ลิงก์บอร์ดไม่ถูกต้องหรือปิดแล้ว');
      const all = members_();
      let base = 'line_' + info.sub.slice(-8).toLowerCase().replace(/[^a-z0-9]/g, '0'); let username = base; let k = 1;
      while (all.some(x => x.username === username)) { username = base.slice(0, 17) + '_' + (k++); }
      const display = String(info.name || '').replace(/[\u0000-\u001f]/g, '').trim().slice(0, 40) || username;
      m = {
        uid: nextUid_(), memberId: nextMemberId_(), username: username, displayName: display,
        passHash: '', salt: newSalt_(), role: 'member', status: 'active', groupId: g.groupId,
        requestedGroupId: '', pendingGroupId: '', pendingFrom: '', mustChange: '', failCount: '0', lockUntil: '',
        createdAt: ts_(), approvedAt: ts_(), idHistory: '', notice: '', signupGroupId: g.groupId, lineUserId: info.sub,
      };
      appendRows_('Members', [m]);
      const token = createSession_(m.uid);
      return { token: token, memberId: m.memberId, groupName: g.name, me: publicMember_(m), created: true };
    });
  },

  linkLine: (me, b) => {
    const info = verifyLine_(String(b.idToken || ''));
    return withLock_(() => {
      const other = members_().find(x => x.lineUserId === info.sub && x.uid !== me.uid && x.status !== 'rejected');
      if (other) err_('บัญชี LINE นี้ผูกกับรหัส ' + other.memberId + ' อยู่แล้ว');
      const m = memberByUid_(me.uid, true);
      m.lineUserId = info.sub; saveMember_(m);
      return { me: publicMember_(m) };
    });
  },


  inviteInfo: (_, b) => {
    const code = String(b.code || '').toUpperCase().trim();
    const g = groups_().find(x => x.inviteCode === code && x.status === 'active');
    if (!g) err_('ลิงก์บอร์ดไม่ถูกต้องหรือปิดแล้ว');
    return { groupId: g.groupId, groupName: g.name };
  },

  /** สมาชิกที่มีบัญชีแล้วกดลิงก์บอร์ด → ย้ายไปบอร์ดนั้น (วันละ 1 บอร์ด) */
  joinBoard: (me, b) => {
    if (me.role !== 'member') err_('บัญชีแอดมินไม่ต้องเข้าบอร์ด');
    const code = String(b.code || '').toUpperCase().trim();
    return withLock_(() => {
      const g = readAll_('Groups').find(x => x.inviteCode === code && x.status === 'active');
      if (!g) err_('ลิงก์บอร์ดไม่ถูกต้องหรือปิดแล้ว');
      const m = memberByUid_(me.uid, true);
      const r = joinBoard_(m, g);
      if (!r.ok) err_(r.msg, 'BOARD_TAKEN');
      return { me: publicMember_(m), boardName: g.name, msg: r.msg };
    });
  },

  register: (_, b) => {
    const code = String(b.code || '').toUpperCase().trim();
    const display = String(b.username || '').trim();
    const username = display.toLowerCase();
    const pw = String(b.password || '');
    if (!validUsername_(username)) err_('ชื่อผู้ใช้ใช้ได้เฉพาะตัวอักษรภาษาอังกฤษ ตัวเลข หรือ _ ยาว 4–20 ตัว');
    if (pw.length < 8) err_('รหัสผ่านต้องมีอย่างน้อย 8 ตัว');
    return withLock_(() => {
      const g = readAll_('Groups').find(x => x.inviteCode === code && x.status === 'active');
      if (!g) err_('ลิงก์บอร์ดไม่ถูกต้องหรือปิดแล้ว');
      if (members_().some(m => m.username === username && m.status !== 'rejected')) err_('ชื่อผู้ใช้นี้มีคนใช้แล้ว');
      const salt = newSalt_();
      const m = {
        uid: nextUid_(), memberId: nextMemberId_(), username: username, displayName: display,
        passHash: hashPw_(pw, salt), salt: salt, role: 'member', status: 'active', groupId: g.groupId,
        requestedGroupId: '', pendingGroupId: '', pendingFrom: '', mustChange: '', failCount: '0', lockUntil: '',
        createdAt: ts_(), approvedAt: ts_(), idHistory: '', notice: '', signupGroupId: g.groupId,
      };
      appendRows_('Members', [m]);
      const token = createSession_(m.uid);
      return { token: token, memberId: m.memberId, groupName: g.name, me: publicMember_(m) };
    });
  },

  login: (_, b) => {
    const login = String(b.login || '').trim();
    const pw = String(b.password || '');
    if (!login || !pw) err_('กรอกชื่อผู้ใช้และรหัสผ่าน');
    return withLock_(() => {
      const key = login.toLowerCase(); const idKey = login.toUpperCase();
      const m = members_().find(x => x.status !== 'rejected' && (x.username === key || x.memberId === idKey));
      if (!m) err_('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
      const nowMs = now_().getTime();
      if (m.lockUntil && Number(m.lockUntil) > nowMs) {
        const left = Math.ceil((Number(m.lockUntil) - nowMs) / 60000);
        err_('ใส่รหัสผิดหลายครั้ง บัญชีถูกล็อก อีก ' + left + ' นาทีลองใหม่', 'LOCKED');
      }
      if (hashPw_(pw, m.salt) !== m.passHash) {
        const f = Number(m.failCount || 0) + 1;
        if (f >= MAX_FAIL) { m.failCount = '0'; m.lockUntil = String(nowMs + LOCK_MIN * 60000); }
        else { m.failCount = String(f); }
        saveMember_(m);
        if (f >= MAX_FAIL) err_('ใส่รหัสผิด ' + MAX_FAIL + ' ครั้ง บัญชีถูกล็อก ' + LOCK_MIN + ' นาที', 'LOCKED');
        err_('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง (เหลืออีก ' + (MAX_FAIL - f) + ' ครั้ง)');
      }
      if (m.status === 'suspended') err_('บัญชีถูกระงับ ติดต่อแอดมิน');
      m.failCount = '0'; m.lockUntil = ''; saveMember_(m);
      const token = createSession_(m.uid);
      if (m.status === 'active' && m.role === 'member') recordVisit_(m);
      return { token: token, me: publicMember_(m) };
    });
  },

  logout: (me) => {
    const s = readAll_('Sessions').find(x => x.token === me._token);
    if (s) { s.revoked = ts_(); updateObj_('Sessions', s); }
    cache_().put('t:' + me._token, 'X', 21600);
    return { done: true };
  },

  me: (me) => {
    const d = today_();
    return { me: publicMember_(me), today: d, todayThai: thaiDate_(d), time: hm_(), postDate: postDate_(), settings: publicSettings_() };
  },

  changePassword: (me, b) => {
    const np = String(b.newPassword || '');
    if (np.length < 8) err_('รหัสผ่านใหม่ต้องมีอย่างน้อย 8 ตัว');
    return withLock_(() => {
      const m = memberByUid_(me.uid, true);
      if (m.mustChange !== '1' && m.passHash && hashPw_(String(b.oldPassword || ''), m.salt) !== m.passHash) err_('รหัสผ่านเดิมไม่ถูกต้อง');
      if (hashPw_(np, m.salt) === m.passHash) err_('รหัสผ่านใหม่ต้องไม่ซ้ำรหัสเดิม');
      m.salt = newSalt_(); m.passHash = hashPw_(np, m.salt); m.mustChange = '';
      saveMember_(m);
      revokeSessions_(m.uid, me._token);
      return { me: publicMember_(m) };
    });
  },

  dismissNotice: (me) => withLock_(() => { const m = memberByUid_(me.uid, true); m.notice = ''; saveMember_(m); return { ok: 1 }; }),

  requestMove: (me, b) => withLock_(() => {
    const gid = String(b.groupId || '');
    const m = memberByUid_(me.uid, true);
    if (gid && (!group_(gid) || gid === m.groupId)) err_('เลือกกลุ่มไม่ถูกต้อง');
    m.requestedGroupId = gid; saveMember_(m);
    return { me: publicMember_(m) };
  }),

  /* ---------- สมาชิก: บอร์ด ---------- */
  board: (me) => {
    const today = today_(); const tmr = addDays_(today, 1); const X = postDate_();
    ensureBoards_(X);
    if (me.role === 'member') recordVisit_(me);
    const m = me; // มาจาก cache ที่ล้างทุกครั้งที่บันทึกสมาชิก
    const pend = pendingDate_(m, X); // บอร์ดที่ยังส่งงานไม่ครบ (เปิดให้ทำต่อ)
    const view = d => {
      const proofs = proofsFor_(me.uid, d);
      const hid = homeBoardId_(d, me.uid); if (!hid) return null;
      const hb = boardById_(d, hid); if (!hb) return null;
      const myc = myClicks_(d, me.uid); const myt = myTimes_(d, me.uid);
      const peers = watchList_(d, me.uid, hid);
      const adm = adminFor_(d, hb.groupId);
      const clip = v => ({ videoId: v.videoId, memberId: v.isAdmin === '1' ? 'Supporter' : v.memberId, productName: v.productName, platform: v.platform, isAdmin: v.isAdmin === '1', clicks: myc[v.videoId] || 0, lastAt: myt[v.videoId] || '', proof: proofs[v.videoId] || '', date: d });
      const work = adm.concat(peers);
      const viewed = work.filter(v => proofOk_(proofs[v.videoId])).length; // จำนวนคลิปที่ส่งหลักฐานผ่านแล้ว
      return {
        date: d, dateThai: thaiDate_(d), isToday: d === today, boardId: hid, name: bName_(hb), groupName: groupName_(hb.groupId),
        canView: canViewBoard_(hb) || d === pend, catchUp: !!pend && d === pend && d < today, viewUntil: d === today ? hb.viewUntil : '23:59',
        clips: adm.map(clip).concat(peers.map(clip)),
        progress: { viewed: viewed, target: work.length, missing: work.length - viewed },
        members: boardMembers_(dayVideos_(d), hid), cap: memberCap_(hb),
      };
    };
    const boards = [pend && pend < today ? view(pend) : null, view(today), hm_() >= cutoff_() ? view(tmr) : null].filter(Boolean);
    const mine = myVideos_(X, me.uid);
    const g = gate_(m, X);
    const maxPosts = num_('maxPostsPerDay');
    const vidsX = dayVideos_(X);
    let target = null;
    if (mine.length) { const hb = boardById_(X, mine[0].boardId); if (hb) target = { name: bName_(hb), free: null }; }
    else { const ob = pickBoard_(X, me.groupId, vidsX, true); if (ob) target = { name: bName_(ob), free: ob._free }; }
    const first = groupBoards_(X, me.groupId)[0];
    const posts = [today, tmr].map(d => myVideos_(d, me.uid).map(v => {
      const b = boardById_(d, v.boardId);
      return {
        videoId: v.videoId, date: d, dateThai: thaiDate_(d), url: v.url, productName: v.productName, platform: v.platform,
        boardName: b ? bName_(b) : '', status: v.status,
        canEdit: canPostBoard_(b), canEditUrl: canPostBoard_(b) && !cache_().get('hc:' + v.videoId), // editClip ตรวจซ้ำจากชีต
      };
    })).reduce((a, b) => a.concat(b), []);
    return {
      today: today, todayThai: thaiDate_(today), time: hm_(), cutoff: cutoff_(), me: publicMember_(m),
      post: {
        date: X, dateThai: thaiDate_(X), maxPosts: maxPosts, count: mine.length, left: Math.max(0, maxPosts - mine.length),
        open: !!first && first.closed !== '1', gate: g, target: target,
        canPost: g.ok && mine.length < maxPosts && !!target && !!first && first.closed !== '1',
      },
      boards: boards, myPosts: posts,
      myBoard: groupName_(me.groupId),
      groupBoards: boardsOf_(X).slice().sort((a, c) => a.groupId.localeCompare(c.groupId)).map(b => {
        const vd = dayVideos_(b.date);
        return { name: bName_(b), members: boardMembers_(vd, b.boardId), cap: memberCap_(b) };
      }),
      groups: groups_().filter(g => g.status === 'active' && g.groupId !== me.groupId).map(g => ({ groupId: g.groupId, name: g.name })),
      shortNameWarn: num_('shortNameWarn'),
    };
  },

  /** คลิปของฉันมีคนดูแล้วกี่คน (อัปเดตทุก 1 นาที) */
  myClipStats: (me) => {
    const today = today_(); const out = [];
    [today, addDays_(today, 1)].forEach(d => {
      const mine = myVideos_(d, me.uid); if (!mine.length) return;
      const vv = videoViewers_(d); const vids = dayVideos_(d);
      mine.forEach(v => {
        const audience = Math.max(0, boardMembers_(vids, v.boardId) - 1);
        out.push({ videoId: v.videoId, date: d, dateThai: thaiDate_(d), productName: v.productName, viewers: vv[v.videoId] || 0, audience: audience, status: v.status });
      });
    });
    return { items: out, updatedAt: hm_() };
  },

  postClip: (me, b) => {
    if (me.role !== 'member') err_('ใช้หน้าลงคลิปของแอดมิน');
    const pu = parseClipUrl_(b.url);
    if (!pu) err_('ลิงก์ไม่ถูกต้อง ต้องเป็นลิงก์ Facebook หรือ Instagram (Reel)');
    const name = String(b.productName || '').trim().replace(/\s+/g, ' ');
    if (name.length < 3) err_('กรุณาวางชื่อสินค้าจากตะกร้า Shopee');
    if (name.length > 300) err_('ชื่อสินค้ายาวเกินไป');
    return withLock_(() => {
      const X = postDate_();
      ensureBoards_(X);
      const m = me; // cache สมาชิกถูกล้างทุกครั้งที่บันทึก จึงเป็นข้อมูลล่าสุด
      const g = gate_(m, X);
      if (!g.ok) err_(g.msg, g.code);
      const vids = dayVideos_(X); // cache ถูกเขียนทับทุกครั้งที่ลงคลิป (อยู่ใน lock)
      const mine = vids.filter(v => v.uid === me.uid && v.isAdmin !== '1' && v.status !== 'deleted').sort((a, c) => String(a.createdAt).localeCompare(String(c.createdAt)));
      if (mine.length >= num_('maxPostsPerDay')) err_('ลงลิงก์ของวันที่ ' + thaiDate_(X) + ' ครบ ' + num_('maxPostsPerDay') + ' ลิงก์แล้ว');
      if (vids.some(v => v.normUrl === pu.norm && v.status !== 'deleted')) err_(mine.some(v => v.normUrl === pu.norm) ? 'ลงลิงก์นี้ไปแล้ว' : 'ลิงก์นี้มีคนลงไว้แล้วในวันนี้');
      const first = groupBoards_(X, m.groupId)[0];
      if (!first || first.closed === '1') err_('แอดมินปิดรับลิงก์ชั่วคราว');
      let board;
      if (mine.length) {
        board = boardById_(X, mine[0].boardId);
        if (!canPostBoard_(board)) err_('บอร์ดของคุณปิดรับลิงก์แล้ว');
      } else {
        board = pickBoard_(X, m.groupId, vids, false);
        if (!board) err_(groupName_(m.groupId) + ' เต็มแล้ว ขอลิงก์บอร์ดอื่นจากแอดมิน');
      }
      const v = {
        date: today_(), videoId: rid_('V'), boardId: board.boardId, groupId: board.groupId, uid: me.uid, memberId: m.memberId,
        url: pu.url, platform: pu.platform, productName: name, isAdmin: '0', slot: String(mine.length + 1),
        status: 'active', createdAt: ts_(), updatedAt: '', normUrl: pu.norm, boardDate: X,
      };
      appendRows_('Videos', [v]);
      videosAdded_(X, vids, v);
      if (m.lastBoardDate !== X) { const mm = memberByUid_(me.uid, true); mm.lastBoardDate = X; saveMember_(mm); }
      const warn = normName_(name).length < num_('shortNameWarn') ? 'ชื่อสินค้าสั้นผิดปกติ อาจพิมพ์เอง ควรคัดลอกจากตะกร้า Shopee' : '';
      return { videoId: v.videoId, date: X, dateThai: thaiDate_(X), boardName: bName_(board), groupName: groupName_(board.groupId), slot: v.slot, warning: warn };
    });
  },

  editClip: (me, b) => withLock_(() => {
    const id = String(b.videoId || '');
    const dates = isYmd_(b.date) ? [b.date] : [today_(), addDays_(today_(), 1)];
    let date = null, row = null;
    for (let i = 0; i < dates.length && !row; i++) { row = videoRow_(dates[i], id); if (row) date = dates[i]; }
    if (!row || row.status === 'deleted') err_('ไม่พบคลิป');
    if (row.uid !== me.uid && me.role !== 'admin') err_('แก้ได้เฉพาะคลิปของตัวเอง');
    const bd = row.isAdmin === '1' ? null : boardById_(date, row.boardId);
    if (me.role !== 'admin' && !canPostBoard_(bd)) err_('เลยเวลาแก้ไขลิงก์แล้ว');
    const vids = dayVideos_(date, true);
    if (b.productName != null) {
      const name = String(b.productName).trim().replace(/\s+/g, ' ');
      if (name.length < 3 || name.length > 300) err_('ชื่อสินค้าไม่ถูกต้อง');
      row.productName = name;
    }
    if (b.url != null && String(b.url).trim()) {
      const pu = parseClipUrl_(b.url); if (!pu) err_('ลิงก์ไม่ถูกต้อง ต้องเป็นลิงก์ Facebook หรือ Instagram');
      if (pu.norm !== row.normUrl) {
        if (me.role !== 'admin' && hasClicks_(date, row.videoId)) err_('มีคนกดดูคลิปนี้แล้ว แก้ลิงก์ไม่ได้ ติดต่อแอดมิน');
        if (vids.some(x => x.normUrl === pu.norm && x.videoId !== row.videoId && x.status !== 'deleted')) err_('ลิงก์นี้มีคนลงไว้แล้วในวันนี้');
        row.url = pu.url; row.normUrl = pu.norm; row.platform = pu.platform;
      }
    }
    row.updatedAt = ts_(); updateObj_('Videos', row);
    videosChanged_(date);
    if (me.role === 'admin') logBoard_(me.memberId, 'editClip', { videoId: row.videoId, memberId: row.memberId, date: date });
    return { videoId: row.videoId };
  }),

  openClip: (me, b) => {
    const id = String(b.videoId || '');
    const channel = b.channel === 'copy' ? 'copy' : 'open';
    const today = today_(); const dates = isYmd_(b.date) ? [b.date] : [today, addDays_(today, 1)];
    let v = null, D = null;
    for (let i = 0; i < dates.length && !v; i++) { v = dayVideos_(dates[i]).find(x => x.videoId === id) || null; if (v) D = dates[i]; }
    if (!v || v.status !== 'active') err_('คลิปนี้ถูกพักหรือลบแล้ว');
    if (me.role === 'admin') return { url: v.url, counted: false };
    const homeId = homeBoardId_(D, me.uid);
    if (!homeId) err_('ลงลิงก์ของคุณก่อน แล้วจึงดูบอร์ดได้');
    if (v.uid === me.uid) err_('นี่คือคลิปของคุณเอง');
    const hb = boardById_(D, homeId);
    if (v.boardId !== homeId && !(v.isAdmin === '1' && hb && (v.groupId === '*' || v.groupId === hb.groupId))) err_('ดูได้เฉพาะคลิปในบอร์ดของคุณ');
    if (!canViewBoard_(hb) && pendingDate_(me, postDate_()) !== D) err_('หมดเวลาดูคลิปของบอร์ดนี้แล้ว');
    appendRows_('Clicks', [{ date: today, ts: ts_(), videoId: v.videoId, uid: me.uid, viewerGroupId: me.groupId, boardId: homeId, channel: channel, boardDate: D }]);
    const k = 'myc:' + D + ':' + me.uid;
    const map = myClicks_(D, me.uid); map[v.videoId] = (map[v.videoId] || 0) + 1;
    cache_().put(k, JSON.stringify(map), 21600);
    const tm = myTimes_(D, me.uid); tm[v.videoId] = ts_(); cache_().put('myt:' + D + ':' + me.uid, JSON.stringify(tm), 21600);
    cache_().put('hc:' + v.videoId, '1', 21600);
    return { url: v.url, counted: true, clicks: map[v.videoId], date: D };
  },

  submitProof: (me, b) => {
    const today = today_();
    const id = String(b.videoId || ''); const text = String(b.text || '').trim();
    if (text.length < 3) err_('วางชื่อสินค้าที่คัดลอกจากตะกร้า');
    if (text.length > 400) err_('ข้อความยาวเกินไป');
    let v = null, D = null;
    const dts = [today, addDays_(today, 1)]; if (isYmd_(b.date) && b.date < today) dts.unshift(b.date);
    dts.forEach(d => { if (!v) { v = dayVideos_(d).find(x => x.videoId === id) || null; if (v) D = d; } });
    if (!v || v.status !== 'active') err_('ไม่พบคลิป');
    if (D < today && pendingDate_(me, postDate_()) !== D) err_('หมดเวลาส่งหลักฐานของบอร์ดนี้แล้ว');
    const homeId = homeBoardId_(D, me.uid); const hb = homeId ? boardById_(D, homeId) : null;
    if (!hb || v.uid === me.uid || (v.boardId !== homeId && !(v.isAdmin === '1' && (v.groupId === '*' || v.groupId === hb.groupId)))) err_('ส่งหลักฐานได้เฉพาะคลิปในบอร์ดของคุณ');
    if (!myClicks_(D, me.uid)[id]) err_('กดดูคลิปก่อนส่งหลักฐาน');
    return withLock_(() => {
      const ex = rowsBetween_('Proofs', addDays_(D < today ? D : today, -1), today).find(p => p.uid === me.uid && p.videoId === id && p.status !== 'rejected');
      if (ex) err_('ส่งหลักฐานคลิปนี้แล้ว (' + proofLabel_(ex.status) + ')');
      const r = matchName_(text, v.productName);
      const st = r.ok ? 'auto' : 'pending';
      appendRows_('Proofs', [{ date: today, proofId: rid_('P'), videoId: id, uid: me.uid, text: text, score: r.score.toFixed(3), status: st, ts: ts_(), decidedBy: '', decidedAt: '' }]);
      cache_().remove('prf:' + me.uid); cache_().remove('prfd:' + me.uid + ':' + D);
      return { status: st, label: proofLabel_(st), date: D, left: workLeft_(me.uid, D) };
    });
  },

  myHistory: (me) => {
    const d = today_(); const from = addDays_(d, -13);
    const rows = rowsBetween_('DailyStats', from, addDays_(d, -1)).filter(r => r.uid === me.uid);
    const out = rows.map(r => ({ date: r.date, dateThai: thaiDate_(r.date), memberId: r.memberId, viewed: Number(r.viewed), target: Number(r.target), posts: Number(r.posts), status: r.status, groupName: groupName_(r.groupId) }));
    const live = computeDayLoose_(d).members.find(x => x.uid === me.uid);
    if (live) out.push({ date: d, dateThai: thaiDate_(d), memberId: live.memberId, viewed: live.viewed, target: live.target, posts: live.posts, status: live.status, groupName: groupName_(live.groupId), live: true });
    const m = memberByUid_(me.uid, true);
    return { days: out.reverse(), lockUntil: m && m.postLockUntil >= d ? m.postLockUntil : '' };
  },

  /* ---------- แอดมิน ---------- */
  adminOverview: (me, b) => {
    const date = isYmd_(b.date) ? b.date : today_();
    if (date === today_()) ensureBoards_(date);
    const day = computeDay_(date);
    const gid = String(b.groupId || '');
    const stats = date < today_() ? rowsBetween_('DailyStats', date, date) : [];
    const memRows = stats.length ? stats.map(s => ({ uid: s.uid, groupId: s.groupId, status: s.status, posts: Number(s.posts) })) : day.members;
    const table = groups_().filter(g => g.status === 'active').map(g => {
      const ms = memRows.filter(x => x.groupId === g.groupId);
      const cnt = st => ms.filter(x => x.status === st).length;
      const gv = day.videos.filter(v => v.groupId === g.groupId && v.status === 'active');
      let clicks = 0; day.videos.forEach(v => { const bg = v.byGroup[g.groupId]; if (bg) clicks += bg.total; });
      return {
        groupId: g.groupId, name: g.name, members: ms.length, posted: ms.filter(x => Number(x.posts) > 0).length,
        pass: cnt(STATUS.PASS), under: cnt(STATUS.UNDER), nopost: cnt(STATUS.NOPOST), nohelp: cnt(STATUS.NOHELP), absent: cnt(STATUS.ABSENT), locked: cnt(STATUS.LOCKED),
        clips: gv.length, clicks: clicks, boards: day.boards.filter(x => x.groupId === g.groupId).length,
      };
    });
    const hours = []; for (let h = 0; h < 24; h++) { const hh = pad_(h, 2); let n = 0; Object.keys(day.hourly).forEach(k => { const p = k.split('|'); if (p[1] === hh && (!gid || p[0] === gid)) n += day.hourly[k]; }); hours.push(n); }
    let early = 0; Object.keys(day.hourly).forEach(k => { const p = k.split('|'); if (p[1] === 'p' && (!gid || p[0] === gid)) early += day.hourly[k]; });
    const pool = day.videos.filter(v => v.status === 'active' && !v.isAdmin && (!gid || v.groupId === gid));
    const least = pool.slice().sort((a, b2) => a.unique - b2.unique).slice(0, 10).map(v => ({ videoId: v.videoId, memberId: v.memberId, productName: v.productName, unique: v.unique, audience: v.audience, board: boardLabel_(day, v.boardId), date: date }));
    const sel = gid ? table.find(t => t.groupId === gid) : table.reduce((acc, t) => { Object.keys(t).forEach(k => { if (typeof t[k] === 'number') acc[k] = (acc[k] || 0) + t[k]; }); return acc; }, { name: 'ทุกกลุ่ม' });
    const pend = members_().filter(m => m.status === 'pending').length;
    const pp = rowsBetween_('Proofs', addDays_(today_(), -1), today_()).filter(p => p.status === 'pending').length;
    return { date: date, dateThai: thaiDate_(date), time: hm_(), postDate: postDate_(), postDateThai: thaiDate_(postDate_()), table: table, selected: sel, hourly: hours, earlyClicks: early, least: least, pendingSignups: pend, pendingProofs: pp, archived: date < addDays_(today_(), -3) };
  },

  adminBoards: (me, b) => {
    const date = isYmd_(b.date) ? b.date : today_();
    const gid = String(b.groupId || '');
    const day = computeDay_(date);
    const bs = day.boards.filter(x => !gid || x.groupId === gid).sort((a, c) => (a.groupId + pad_(a.boardNo, 3)).localeCompare(c.groupId + pad_(c.boardNo, 3)));
    const admin = day.videos.filter(v => v.isAdmin && v.status !== 'deleted' && (!gid || v.groupId === '*' || v.groupId === gid));
    return {
      date: date, dateThai: thaiDate_(date), postDate: postDate_(),
      boards: bs.map(bd => ({
        boardId: bd.boardId, groupId: bd.groupId, groupName: groupName_(bd.groupId), name: bName_(bd),
        viewUntil: bd.viewUntil, maxClips: bd.maxClips, closed: bd.closed === '1', cap: memberCap_(bd),
        members: day.members.filter(m => m.boardId === bd.boardId).length,
        clips: day.videos.filter(v => v.boardId === bd.boardId && v.status !== 'deleted').map(slimVideo_),
      })),
      adminClips: admin.map(v => Object.assign(slimVideo_(v), { scope: v.groupId === '*' ? 'ทุกกลุ่ม' : groupName_(v.groupId) })),
    };
  },

  adminPost: (me, b) => {
    const pu = parseClipUrl_(b.url);
    if (!pu) err_('ลิงก์ไม่ถูกต้อง ต้องเป็นลิงก์ Facebook หรือ Instagram');
    const name = String(b.productName || '').trim().replace(/\s+/g, ' ');
    if (name.length < 3 || name.length > 300) err_('กรุณาวางชื่อสินค้า');
    const gid = String(b.groupId || '*') || '*';
    if (gid !== '*' && !group_(gid)) err_('ไม่พบกลุ่ม');
    const today = today_();
    const date = isYmd_(b.date) ? b.date : postDate_();
    if (date !== today && date !== addDays_(today, 1)) err_('ลงคลิปได้เฉพาะบอร์ดวันนี้หรือพรุ่งนี้');
    return withLock_(() => {
      ensureBoards_(date);
      const vids = dayVideos_(date);
      const mine = vids.filter(v => v.isAdmin === '1' && v.status !== 'deleted');
      if (mine.length >= num_('adminClipsPerDay')) err_('วันนี้ลงคลิปแอดมินครบ ' + num_('adminClipsPerDay') + ' คลิปแล้ว');
      if (vids.some(v => v.normUrl === pu.norm && v.status !== 'deleted' && (v.isAdmin !== '1' || v.groupId === gid || gid === '*' || v.groupId === '*'))) err_('ลิงก์นี้ลงไว้แล้วในวันนั้น');
      const v = {
        date: today, videoId: rid_('A'), boardId: '*', groupId: gid, uid: me.uid, memberId: 'Supporter', url: pu.url,
        platform: pu.platform, productName: name, isAdmin: '1', slot: String(mine.length + 1), status: 'active',
        createdAt: ts_(), updatedAt: '', normUrl: pu.norm, boardDate: date,
      };
      appendRows_('Videos', [v]); videosAdded_(date, vids, v);
      logBoard_(me.memberId, 'adminPost', { videoId: v.videoId, groupId: gid, date: date });
      return { videoId: v.videoId, date: date, dateThai: thaiDate_(date), scope: gid === '*' ? 'ทุกกลุ่ม' : groupName_(gid), left: num_('adminClipsPerDay') - mine.length - 1 };
    });
  },

  adminVideo: (me, b) => {
    const date = isYmd_(b.date) ? b.date : today_();
    const day = computeDay_(date, true);
    const v = day.videos.find(x => x.videoId === String(b.videoId || ''));
    if (!v) err_('ไม่พบคลิป');
    const gid = String(b.groupId || '');
    const clicks = dayClicks_(date).filter(c => c.videoId === v.videoId);
    const per = {};
    clicks.forEach(c => { const p = per[c.uid] = per[c.uid] || { uid: c.uid, count: 0, last: '', copy: 0, groupId: c.viewerGroupId }; p.count++; p.last = c.ts; if (c.channel === 'copy') p.copy++; });
    const mm = {}; members_().forEach(m => { mm[m.uid] = m; });
    const bg = {}; day.boards.forEach(x => { bg[x.boardId] = x.groupId; });
    let audience;
    if (v.isAdmin) audience = day.members.filter(x => x.boardId && (v.groupId === '*' || bg[x.boardId] === v.groupId) && (!gid || x.groupId === gid));
    else audience = day.members.filter(x => x.boardId === v.boardId && x.uid !== v.uid);
    const clickers = Object.keys(per).map(u => Object.assign(per[u], { memberId: mm[u] ? mm[u].memberId : u, username: mm[u] ? (mm[u].displayName || mm[u].username) : '' }))
      .filter(p => !gid || p.groupId === gid).sort((a, c) => c.count - a.count);
    const notYet = audience.filter(x => !per[x.uid]).map(x => ({ uid: x.uid, memberId: x.memberId, username: x.username, groupId: x.groupId }));
    const adjs = readAll_('Adjustments').filter(a => a.videoId === v.videoId).map(a => { const o = Object.assign({}, a); delete o._row; return o; });
    const proofs = rowsBetween_('Proofs', addDays_(date, -1), date).filter(p => p.videoId === v.videoId).map(p => ({ proofId: p.proofId, memberId: mm[p.uid] ? mm[p.uid].memberId : p.uid, text: p.text, score: p.score, status: p.status, label: proofLabel_(p.status) }));
    const byGroup = Object.keys(v.byGroup).map(g => ({ groupId: g, name: groupName_(g), total: v.byGroup[g].total, unique: v.byGroup[g].unique }));
    return { date: date, dateThai: thaiDate_(date), video: Object.assign({}, v, { board: boardLabel_(day, v.boardId), groupName: v.isAdmin ? (v.groupId === '*' ? 'ทุกกลุ่ม' : groupName_(v.groupId)) : groupName_(v.groupId) }), byGroup: byGroup, clickers: clickers, notYet: notYet, adjustments: adjs, proofs: proofs };
  },

  adminSetVideoStatus: (me, b) => withLock_(() => {
    const date = isYmd_(b.date) ? b.date : today_();
    const st = String(b.status || '');
    if (['active', 'paused', 'deleted'].indexOf(st) < 0) err_('สถานะไม่ถูกต้อง');
    const row = videoRow_(date, String(b.videoId || ''));
    if (!row) err_('ไม่พบคลิป');
    row.status = st; row.updatedAt = ts_(); updateObj_('Videos', row); videosChanged_(date);
    logBoard_(me.memberId, 'videoStatus', { videoId: row.videoId, memberId: row.memberId, status: st, date: date });
    return { videoId: row.videoId, status: st };
  }),

  adminAdjust: (me, b) => withLock_(() => {
    const delta = Math.trunc(Number(b.delta));
    const reason = String(b.reason || '').trim();
    if (!delta) err_('ใส่จำนวนที่ต้องการปรับ (บวกหรือลบ)');
    if (reason.length < 3) err_('ต้องใส่เหตุผลทุกครั้ง');
    const date = isYmd_(b.date) ? b.date : today_();
    const v = videoRow_(date, String(b.videoId || ''));
    if (!v) err_('ไม่พบคลิป');
    const a = { date: today_(), adjId: rid_('J'), videoId: v.videoId, videoDate: date, delta: String(delta), reason: reason, by: me.memberId, ts: ts_(), status: 'active', cancelledBy: '', cancelledAt: '' };
    appendRows_('Adjustments', [a]); videosChanged_(date);
    return { adjId: a.adjId };
  }),

  adminUndoAdjust: (me, b) => withLock_(() => {
    const a = readAll_('Adjustments').find(x => x.adjId === String(b.adjId || ''));
    if (!a) err_('ไม่พบรายการ');
    if (a.status !== 'active') err_('รายการนี้ยกเลิกไปแล้ว');
    a.status = 'cancelled'; a.cancelledBy = me.memberId; a.cancelledAt = ts_(); updateObj_('Adjustments', a);
    videosChanged_(a.videoDate);
    return { adjId: a.adjId };
  }),

  adminAdjustments: () => {
    const rows = readAll_('Adjustments').slice(-300).reverse();
    return { items: rows.map(a => { const o = Object.assign({}, a); delete o._row; o.videoDateThai = thaiDate_(a.videoDate); return o; }) };
  },

  adminMembersToday: (me, b) => {
    const date = isYmd_(b.date) ? b.date : today_();
    const gid = String(b.groupId || '');
    let rows;
    if (date < today_()) {
      rows = rowsBetween_('DailyStats', date, date).map(s => ({ uid: s.uid, memberId: s.memberId, groupId: s.groupId, boardId: s.boardId, posts: Number(s.posts), viewed: Number(s.viewed), target: Number(s.target), status: s.status }));
      const mm = {}; members_().forEach(m => { mm[m.uid] = m; });
      rows.forEach(r => { r.username = mm[r.uid] ? (mm[r.uid].displayName || mm[r.uid].username) : ''; r.missing = r.target - r.viewed; });
      if (!rows.length) rows = computeDay_(date).members;
    } else rows = computeDay_(date).members;
    const day = computeDay_(date);
    rows = rows.filter(r => !gid || r.groupId === gid).map(r => Object.assign({}, r, { board: r.boardId ? boardLabel_(day, r.boardId) : '-', groupName: groupName_(r.groupId) }));
    const order = [STATUS.ABSENT, STATUS.NOPOST, STATUS.NOHELP, STATUS.UNDER, STATUS.PASS, STATUS.LOCKED];
    rows.sort((a, c) => order.indexOf(a.status) - order.indexOf(c.status) || a.memberId.localeCompare(c.memberId));
    const counts = {}; order.forEach(s => { counts[s] = rows.filter(r => r.status === s).length; });
    return { date: date, dateThai: thaiDate_(date), rows: rows, counts: counts, statuses: order };
  },

  adminSignups: () => {
    const rows = members_().filter(m => m.status === 'pending');
    return { items: rows.map(m => ({ uid: m.uid, memberId: m.memberId, username: m.username, groupId: m.groupId, groupName: groupName_(m.groupId), createdAt: m.createdAt })) };
  },

  adminDecideSignup: (me, b) => withLock_(() => {
    const m = memberByUid_(String(b.uid || ''), true);
    if (!m || m.status !== 'pending') err_('ไม่พบผู้สมัครที่รออนุมัติ');
    if (b.approve) {
      const gid = String(b.groupId || m.groupId);
      if (!group_(gid)) err_('ไม่พบกลุ่ม');
      m.groupId = gid;
      m.status = 'active'; m.approvedAt = ts_();
    } else {
      m.status = 'rejected';
      revokeSessions_(m.uid);
    }
    saveMember_(m); videosChanged_(today_());
    return { member: publicMember_(m) };
  }),

  adminProofs: (me, b) => {
    const status = String(b.status || 'pending');
    const from = addDays_(today_(), -2);
    const rows = rowsBetween_('Proofs', from, today_()).filter(p => status === 'all' || p.status === status).reverse().slice(0, 300);
    const mm = {}; members_().forEach(m => { mm[m.uid] = m; });
    const vmap = {}; [from, addDays_(from, 1), today_(), addDays_(today_(), 1)].forEach(d => dayVideos_(d).forEach(v => { vmap[v.videoId] = v; }));
    return {
      items: rows.map(p => ({
        proofId: p.proofId, date: p.date, dateThai: thaiDate_(p.date), memberId: mm[p.uid] ? mm[p.uid].memberId : p.uid, text: p.text,
        expected: vmap[p.videoId] ? vmap[p.videoId].productName : '', owner: vmap[p.videoId] ? vmap[p.videoId].memberId : '',
        score: p.score, status: p.status, label: proofLabel_(p.status), ts: p.ts,
      })),
    };
  },

  adminDecideProof: (me, b) => withLock_(() => {
    const id = String(b.proofId || '');
    const from = addDays_(today_(), -2);
    const p = rowsBetween_('Proofs', from, today_()).find(x => x.proofId === id);
    if (!p) err_('ไม่พบหลักฐาน');
    p.status = b.approve ? 'approved' : 'rejected'; p.decidedBy = me.memberId; p.decidedAt = ts_();
    updateObj_('Proofs', p); cache_().remove('prf:' + p.uid);
    return { proofId: id, status: p.status, label: proofLabel_(p.status) };
  }),

  adminMembers: (me, b) => {
    const gid = String(b.groupId || ''); const q = String(b.q || '').trim().toLowerCase();
    const st = String(b.status || '');
    const rows = members_().filter(m => m.role === 'member' && m.status !== 'rejected' && (!gid || m.groupId === gid) && (!st || m.status === st)
      && (!q || m.username.indexOf(q) >= 0 || String(m.displayName).toLowerCase().indexOf(q) >= 0 || m.memberId.toLowerCase().indexOf(q) >= 0 || (m.idHistory || '').toLowerCase().indexOf(q) >= 0));
    const pd = postDate_();
    return {
      items: rows.map(m => ({
        uid: m.uid, memberId: m.memberId, username: m.displayName || m.username, status: m.status, groupId: m.groupId, groupName: groupName_(m.groupId),
        requestedGroupId: m.requestedGroupId, requestedGroupName: m.requestedGroupId ? groupName_(m.requestedGroupId) : '',
        pendingGroupId: m.pendingGroupId, pendingGroupName: m.pendingGroupId ? groupName_(m.pendingGroupId) : '', pendingFrom: m.pendingFrom,
        locked: !!(m.lockUntil && Number(m.lockUntil) > now_().getTime()), idHistory: m.idHistory, createdAt: m.createdAt,
        line: !!m.lineUserId, loginName: m.username,
        postLockUntil: m.postLockUntil && m.postLockUntil >= pd && !(m.gateWaive && m.gateWaive >= pd) ? m.postLockUntil : '',
      })),
    };
  },

  adminUnlockMember: (me, b) => withLock_(() => {
    const m = memberByUid_(String(b.uid || ''), true);
    if (!m || m.role !== 'member') err_('ไม่พบสมาชิก');
    const pd = postDate_();
    m.postLockUntil = ''; m.gateWaive = pd; saveMember_(m);
    logBoard_(me.memberId, 'unlockMember', { uid: m.uid, memberId: m.memberId, from: pd });
    return { member: publicMember_(m), postDate: pd, postDateThai: thaiDate_(pd) };
  }),

  /** ย้ายกลุ่มทันที: ลิงก์ที่ลงแล้วอยู่บอร์ดเดิม สิทธิ์ลงลิงก์ของวันนั้นไม่รีเซ็ต */
  adminMoveMember: (me, b) => withLock_(() => {
    const m = memberByUid_(String(b.uid || ''), true);
    if (!m || m.role !== 'member') err_('ไม่พบสมาชิก');
    const gid = String(b.groupId || '');
    if (gid === '') { m.pendingGroupId = ''; m.pendingFrom = ''; saveMember_(m); return { member: publicMember_(m), cancelled: true }; }
    if (!group_(gid)) err_('ไม่พบกลุ่ม');
    if (gid === m.groupId) err_('สมาชิกอยู่กลุ่มนี้อยู่แล้ว');
    const old = m.memberId; const oldGroup = m.groupId;
    m.groupId = gid; // ระบบบอร์ด: ย้ายบอร์ดแล้วรหัสประจำตัวไม่เปลี่ยน
    m.pendingGroupId = ''; m.pendingFrom = ''; m.requestedGroupId = '';
    const X = postDate_(); const hb = homeBoardId_(X, m.uid);
    m.notice = 'คุณถูกย้ายไป ' + groupName_(gid) + ' แล้ว' +
      (hb ? ' ลิงก์ที่ลงไว้แล้วยังอยู่บอร์ดเดิม ลิงก์ถัดไปของวันที่ ' + thaiDate_(X) + ' จะอยู่บอร์ดเดิมด้วย' : '');
    saveMember_(m); revokeSessionsCacheOnly_(m.uid);
    logBoard_(me.memberId, 'moveMember', { uid: m.uid, from: oldGroup, to: gid, oldId: old, newId: m.memberId });
    return { member: publicMember_(m), keptBoard: !!hb };
  }),

  adminResetPassword: (me, b) => withLock_(() => {
    const m = memberByUid_(String(b.uid || ''), true);
    if (!m) err_('ไม่พบสมาชิก');
    const tmp = tempPassword_();
    m.salt = newSalt_(); m.passHash = hashPw_(tmp, m.salt); m.mustChange = '1'; m.failCount = '0'; m.lockUntil = '';
    saveMember_(m); revokeSessions_(m.uid);
    logBoard_(me.memberId, 'resetPassword', { uid: m.uid, memberId: m.memberId });
    return { memberId: m.memberId, username: m.username, tempPassword: tmp };
  }),

  adminSetMemberStatus: (me, b) => withLock_(() => {
    const m = memberByUid_(String(b.uid || ''), true);
    if (!m || m.role !== 'member') err_('ไม่พบสมาชิก');
    const st = String(b.status || '');
    if (['active', 'suspended'].indexOf(st) < 0) err_('สถานะไม่ถูกต้อง');
    m.status = st; if (st === 'active' && !m.approvedAt) m.approvedAt = ts_();
    if (st === 'active') { m.failCount = '0'; m.lockUntil = ''; }
    saveMember_(m);
    if (st === 'suspended') revokeSessions_(m.uid);
    videosChanged_(today_());
    logBoard_(me.memberId, 'memberStatus', { uid: m.uid, status: st });
    return { member: publicMember_(m) };
  }),

  adminGroups: () => {
    const ms = members_();
    return {
      siteUrl: getSetting_('siteUrl'), liffId: getSetting_('liffId') || '',
      items: readAll_('Groups').map(g => ({
        groupId: g.groupId, name: g.name, inviteCode: g.inviteCode, status: g.status,
        members: ms.filter(m => m.groupId === g.groupId && m.status === 'active' && m.role === 'member').length,
        pending: ms.filter(m => m.groupId === g.groupId && m.status === 'pending').length,
      })),
    };
  },

  adminCreateGroup: (me, b) => withLock_(() => {
    const name = String(b.name || '').trim();
    const gs = readAll_('Groups');
    const n = gs.reduce((mx, g) => Math.max(mx, Number(g.groupId)), 0) + 1;
    if (n > 99) err_('สร้างกลุ่มได้สูงสุด 99 กลุ่ม');
    const g = { groupId: pad_(n, 2), name: name || ('บอร์ด ' + n), inviteCode: inviteCode_(), status: 'active', nextSeq: '1', createdAt: ts_() };
    appendRows_('Groups', [g]); forgetGroups_();
    logBoard_(me.memberId, 'createGroup', g.groupId);
    return { group: g };
  }),

  adminRenameGroup: (me, b) => withLock_(() => {
    const g = readAll_('Groups').find(x => x.groupId === String(b.groupId || ''));
    const name = String(b.name || '').trim();
    if (!g) err_('ไม่พบกลุ่ม'); if (!name || name.length > 40) err_('ชื่อกลุ่มต้องยาว 1–40 ตัว');
    g.name = name; updateObj_('Groups', g); forgetGroups_();
    return { groupId: g.groupId, name: name };
  }),

  adminRotateInvite: (me, b) => withLock_(() => {
    const g = readAll_('Groups').find(x => x.groupId === String(b.groupId || ''));
    if (!g) err_('ไม่พบกลุ่ม');
    g.inviteCode = inviteCode_(); updateObj_('Groups', g); forgetGroups_();
    logBoard_(me.memberId, 'rotateInvite', g.groupId);
    return { groupId: g.groupId, inviteCode: g.inviteCode };
  }),

  adminSettings: () => ({ settings: publicSettings_(true) }),

  adminSaveSettings: (me, b) => withLock_(() => {
    const s = b.settings || {};
    const allowed = { postUntil: isHM_, viewUntil: isHM_, maxClips: intRange_(2, 500), maxMembers: intRange_(2, 500), lockDays: intRange_(0, 60), adminClipsPerDay: intRange_(0, 200), maxPostsPerDay: intRange_(1, 5), target: intRange_(1, 500), proofSimilarity: v => Number(v) > 0 && Number(v) <= 1, shortNameWarn: intRange_(0, 200), siteUrl: v => v === '' || /^https:\/\/\S+$/.test(v), liffId: v => v === '' || /^\d{6,12}-[A-Za-z0-9]{4,20}$/.test(v), lineChannelId: v => v === '' || /^\d{6,12}$/.test(v) };
    const changed = {};
    Object.keys(s).forEach(k => {
      if (!allowed[k]) return; const v = String(s[k]).trim();
      if (!allowed[k](v)) err_('ค่า ' + k + ' ไม่ถูกต้อง');
      if (v !== getSetting_(k)) { setSetting_(k, v); changed[k] = v; }
    });
    if (Object.keys(changed).length) logBoard_(me.memberId, 'settings', changed);
    return { settings: publicSettings_(true), changed: changed };
  }),

  /** ควบคุมบอร์ดที่เปิดรับลิงก์อยู่ตอนนี้: ปิดรับ/เปิดรับ/แก้จำนวนคนต่อบอร์ด */
  adminBoardControl: (me, b) => withLock_(() => {
    const date = postDate_();
    ensureBoards_(date);
    const op = String(b.op || '');
    const scope = b.scope === 'all' ? 'all' : 'group';
    const gid = String(b.groupId || '');
    if (scope === 'group' && !group_(gid)) err_('เลือกกลุ่มก่อน');
    forget_('Boards');
    const rows = rowsBetween_('Boards', date, date).filter(x => x.status !== 'deleted' && (scope === 'all' || x.groupId === gid));
    if (!rows.length) err_('ไม่พบบอร์ดที่เปิดรับลิงก์');
    rows.forEach(r => {
      if (op === 'close') r.closed = '1';
      else if (op === 'reopen') r.closed = '';
      else if (op === 'set') {
        if (b.maxMembers != null) { if (!intRange_(2, 500)(String(b.maxMembers))) err_('จำนวนคนต่อบอร์ดไม่ถูกต้อง'); r.maxClips = String(b.maxMembers); }
      } else err_('คำสั่งไม่ถูกต้อง');
      updateObj_('Boards', r);
    });
    forget_('Boards'); bump_('boards:' + date); videosChanged_(date);
    logBoard_(me.memberId, 'board:' + op, { date: date, scope: scope, groupId: gid, maxMembers: b.maxMembers });
    return { date: date, dateThai: thaiDate_(date), updated: rows.length, boards: rows.map(r => ({ boardId: r.boardId, maxMembers: r.maxClips, closed: r.closed === '1' })) };
  }),

  adminDeleteBoard: (me, b) => withLock_(() => {
    const id = String(b.boardId || '');
    const date = id.slice(0, 10);
    if (!isYmd_(date)) err_('ไม่พบบอร์ด');
    const confirm = String(b.confirm || '').trim();
    if (confirm !== thaiDate_(date) && confirm !== date) err_('พิมพ์วันที่ ' + thaiDate_(date) + ' เพื่อยืนยันการลบ');
    const r = rowsBetween_('Boards', date, date).find(x => x.boardId === id && x.status !== 'deleted');
    if (!r) err_('ไม่พบบอร์ด');
    r.status = 'deleted'; updateObj_('Boards', r);
    const vs = rowsBetween_('Videos', addDays_(date, -1), date).filter(v => vDate_(v) === date && v.boardId === id && v.status !== 'deleted');
    vs.forEach(v => { v.status = 'deleted'; v.updatedAt = ts_(); updateObj_('Videos', v); });
    forget_('Boards'); bump_('boards:' + date); videosChanged_(date);
    logBoard_(me.memberId, 'deleteBoard', { boardId: id, clips: vs.length });
    return { boardId: id, clipsRemoved: vs.length };
  }),

  adminBoardLog: () => {
    const rows = readAll_('BoardLog').slice(-200).reverse();
    return { items: rows.map(r => ({ ts: r.ts, by: r.by, action: r.action, detail: r.detail })) };
  },
};

/** ไม่ทำอะไรกับ session (สมาชิกยังล็อกอินอยู่ได้) แค่ล้าง cache ข้อมูลสมาชิก */
function revokeSessionsCacheOnly_(uid) { cache_().remove('u:' + uid); }
/** ยืนยัน ID token กับ LINE แล้วคืน { sub, name } */
function verifyLine_(idToken) {
  const ch = getSetting_('lineChannelId');
  if (!ch || !getSetting_('liffId')) err_('ยังไม่ได้ตั้งค่า LINE ในหน้าแอดมิน', 'LINE_OFF');
  if (!idToken || idToken.length > 4000) err_('เข้าสู่ระบบด้วย LINE ไม่สำเร็จ ลองใหม่อีกครั้ง', 'LINE_EXPIRED');
  const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', { method: 'post', payload: { id_token: idToken, client_id: ch }, muteHttpExceptions: true });
  let body = {}; try { body = JSON.parse(res.getContentText()); } catch (e) { body = {}; }
  if (res.getResponseCode() !== 200 || !body.sub) {
    if (/expired/i.test(String(body.error_description || ''))) err_('การยืนยันตัวตนกับ LINE หมดเวลา', 'LINE_EXPIRED');
    err_('ยืนยันตัวตนกับ LINE ไม่สำเร็จ (' + (body.error_description || res.getResponseCode()) + ')', 'LINE_FAIL');
  }
  if (String(body.aud) !== String(ch)) err_('ยืนยันตัวตนกับ LINE ไม่สำเร็จ (ช่องทางไม่ตรง)', 'LINE_FAIL');
  return { sub: String(body.sub), name: String(body.name || '') };
}
function intRange_(a, b) { return v => /^\d+$/.test(v) && Number(v) >= a && Number(v) <= b; }
function proofLabel_(s) { return { auto: 'ผ่านอัตโนมัติ', pending: 'รอแอดมินตรวจ', approved: 'แอดมินอนุมัติ', rejected: 'ไม่ผ่าน' }[s] || s; }
/** สถานะหลักฐานของฉัน (เมื่อวาน+วันนี้) เก็บใน cache ต่อคน */
function myProofs_(uid) {
  const t = today_(); const k = 'prf:' + uid; const c = cache_().get(k);
  if (c) { try { const o = JSON.parse(c); if (o.d === t) return o.m; } catch (e) { /* อ่านใหม่ */ } }
  const m = {}; rowsBetween_('Proofs', addDays_(t, -1), t).forEach(p => { if (p.uid === uid) m[p.videoId] = p.status; });
  cache_().put(k, JSON.stringify({ d: t, m: m }), 21600);
  return m;
}
function hasClicks_(date, videoId) {
  if (cache_().get('hc:' + videoId)) return true;
  return dayClicks_(date).some(c => c.videoId === videoId);
}
function slimVideo_(v) {
  return { videoId: v.videoId, memberId: v.memberId, productName: v.productName, platform: v.platform, isAdmin: v.isAdmin, status: v.status, url: v.url, total: v.total, unique: v.unique, repeat: v.repeat, notYet: v.notYet, adjusted: v.adjusted, slot: v.slot, groupId: v.groupId };
}
function boardLabel_(day, boardId) {
  if (boardId === '*') return 'ทุกบอร์ด';
  const b = day.boards.find(x => x.boardId === boardId);
  return b ? bName_(b) : boardId;
}
function publicSettings_(all) {
  const s = settings_(); const keys = ['postUntil', 'viewUntil', 'maxMembers', 'adminClipsPerDay', 'maxPostsPerDay', 'lockDays', 'siteUrl'];
  keys.push('liffId');
  if (all) keys.push('proofSimilarity', 'shortNameWarn', 'lineChannelId');
  const o = {}; keys.forEach(k => { o[k] = s[k] == null ? DEFAULT_SETTINGS[k] : s[k]; }); return o;
}
/* ------------------------------------------------------------------ */
/* งานรายวัน                                                            */
/* ------------------------------------------------------------------ */
function dailyJob() {
  MEMO = {}; HELD = false;
  try { autoMigrate_(); } catch (mx) { console.error('autoMigrate', mx && mx.stack); }
  MEMO = {};
  const lock = LockService.getScriptLock(); lock.waitLock(60000); HELD = true;
  const log = [];
  try {
    const today = today_();
    // 1) สรุปผลวันที่ผ่านมาลง DailyStats
    let last = getSetting_('lastStatsDate') || addDays_(today, -2);
    if (last < addDays_(today, -4)) last = addDays_(today, -4); // ย้อนได้ไม่เกิน 3 วัน (ก่อนคลิกถูกย้ายไป archive)
    for (let d = addDays_(last, 1); d < today; d = addDays_(d, 1)) {
      MEMO = { ss: MEMO.ss };
      const day = computeDay_(d, true);
      const rows = day.members.map(m => ({ date: d, uid: m.uid, memberId: m.memberId, groupId: m.groupId, boardId: m.boardId, posts: String(m.posts), viewed: String(m.viewed), target: String(m.target), status: m.status, clicksMade: String(m.clicksMade), computedAt: ts_() }));
      appendRows_('DailyStats', rows);
      // ระบบบอร์ด: ไม่ล็อกเป็นวันแล้ว — gate_ บังคับให้ส่งหลักฐานบอร์ดที่ค้างให้ครบก่อนลงลิงก์ใหม่
      const nlock = 0;
      setSetting_('lastStatsDate', d);
      log.push('stats ' + d + ': ' + rows.length + ' locked ' + nlock);
    }
    // 2) ย้ายกลุ่มที่ถึงกำหนด
    MEMO = { ss: MEMO.ss };
    log.push('moves: ' + applyMoves_(today));
    // 3) ย้ายข้อมูลเก่าไป archive
    log.push(archiveOld_(today));
    // 4) ลบ session หมดอายุ (ทำเครื่องหมาย) และสร้างบอร์ดวันนี้
    MEMO = { ss: MEMO.ss };
    const nowMs = now_().getTime();
    const ss = readAll_('Sessions'); const keep = ss.filter(s => Number(s.expiresAt) > nowMs && !s.revoked);
    if (keep.length < ss.length) {
      const sh = sheet_('Sessions'); const n = cols_('Sessions').length;
      sh.getRange(2, 1, ss.length, n).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, n).setValues(keep.map(o => objToRow_('Sessions', o)));
      forget_('Sessions');
      log.push('sessions removed: ' + (ss.length - keep.length));
    }
  } finally { HELD = false; lock.releaseLock(); }
  MEMO = { ss: MEMO.ss };
  ensureBoards_(today_());
  log.push('boards ok');
  console.log(log.join(' | '));
  return log;
}

function applyMoves_(today) {
  let n = 0;
  members_().filter(m => m.pendingGroupId && m.pendingFrom && m.pendingFrom <= today).forEach(m0 => {
    const m = memberByUid_(m0.uid, true);
    const old = m.memberId;
    m.groupId = m.pendingGroupId;
    m.notice = 'คุณถูกย้ายไป ' + groupName_(m.groupId) + ' ตั้งแต่ ' + thaiDate_(today) + (old ? '' : '');
    m.pendingGroupId = ''; m.pendingFrom = ''; m.requestedGroupId = '';
    saveMember_(m); n++;
  });
  return n;
}

function archiveOld_(today) {
  const plan = [['Clicks', 3], ['Visits', 7], ['Videos', 60], ['Proofs', 60], ['Boards', 60], ['DailyStats', 120], ['BoardLog', 120]];
  const out = [];
  plan.forEach(p => {
    MEMO = { ss: MEMO.ss };
    const name = p[0]; const cutoff = addDays_(today, -p[1]);
    const sh = sheet_(name); const last = sh.getLastRow(); if (last < 2) return;
    const end = firstRowGE_(name, cutoff) - 1; // แถวสุดท้ายที่เก่ากว่า cutoff
    if (end < 2) return;
    const nrow = Math.min(end - 1, 40000);
    const n = cols_(name).length;
    const vals = sh.getRange(2, 1, nrow, n).getValues();
    const byMonth = {};
    vals.forEach(r => { const mo = String(r[0]).slice(0, 7); (byMonth[mo] = byMonth[mo] || []).push(r.map(String)); });
    Object.keys(byMonth).forEach(mo => {
      const ash = archiveSheet_(mo, name);
      const al = ash.getLastRow();
      ensureRows_(ash, al + byMonth[mo].length, n);
      const rg = ash.getRange(al + 1, 1, byMonth[mo].length, n); rg.setNumberFormat('@');
      rg.setValues(byMonth[mo].map(r => r.map(clean_)));
    });
    sh.deleteRows(2, nrow);
    out.push(name + ':' + nrow);
  });
  if (out.length) setSetting_('archiveVersion', String(num_('archiveVersion') + 1));
  return 'archive ' + (out.join(',') || 'none');
}
function archiveSheet_(month, name) {
  const key = 'archive_' + month;
  let id = getSetting_(key); let file = null;
  if (id) { try { file = SpreadsheetApp.openById(id); } catch (e) { file = null; } }
  if (!file) {
    file = SpreadsheetApp.create('Reellife Archive ' + month);
    setSetting_(key, file.getId());
    try {
      const parent = DriveApp.getFileById(ss_().getId()).getParents();
      if (parent.hasNext()) DriveApp.getFileById(file.getId()).moveTo(parent.next());
    } catch (e) { /* ไม่ย้ายโฟลเดอร์ก็ได้ */ }
  }
  let sh = file.getSheetByName(name);
  if (!sh) {
    sh = file.insertSheet(name);
    sh.getRange(1, 1, 1, cols_(name).length).setValues([cols_(name)]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ------------------------------------------------------------------ */
/* ติดตั้ง                                                              */
/* ------------------------------------------------------------------ */
/** สร้าง/อัปเกรดชีตทั้งหมด (รันซ้ำได้ ไม่ลบข้อมูล) */
function ensureSheets_() {
  const ss = ss_(); const report = [];
  Object.keys(SCHEMA).forEach(name => {
    const want = SCHEMA[name];
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      report.push('สร้างชีต ' + name);
    }
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String).filter(x => x !== '');
    for (let i = 0; i < have.length; i++) {
      if (have[i] !== want[i]) throw new Error('ชีต ' + name + ' คอลัมน์ที่ ' + (i + 1) + ' คือ "' + have[i] + '" แต่ควรเป็น "' + want[i] + '" — ห้ามสลับคอลัมน์');
    }
    if (have.length < want.length) {
      if (sh.getMaxColumns() < want.length) sh.insertColumnsAfter(sh.getMaxColumns(), want.length - sh.getMaxColumns());
      sh.getRange(1, have.length + 1, 1, want.length - have.length).setValues([want.slice(have.length)]);
      if (have.length) report.push('เพิ่มคอลัมน์ ' + name + ': ' + want.slice(have.length).join(','));
    }
    sh.getRange(1, 1, sh.getMaxRows(), want.length).setNumberFormat('@');
    sh.setFrozenRows(1);
  });
  return report;
}

/** ซ่อมช่องที่ถูก Sheets แปลงเป็นตัวเลข/วันที่ ให้กลับเป็นข้อความ (รันซ้ำได้) */
function repairSheets_() {
  const out = [];
  Object.keys(SCHEMA).forEach(name => {
    const sh = ss_().getSheetByName(name); if (!sh) return;
    const last = sh.getLastRow(); if (last < 2) return;
    const c = cols_(name); const rng = sh.getRange(2, 1, last - 1, c.length);
    const vals = rng.getValues(); let n = 0;
    const fixed = vals.map(r => r.map((v, j) => {
      if (typeof v === 'string' || v === '' || v == null) return v == null ? '' : clean_(v);
      n++; return "'" + cellStr_(c[j], v);
    }));
    if (n) { rng.setNumberFormat('@'); rng.setValues(fixed); out.push('ซ่อม ' + name + ' ' + n + ' ช่อง'); }
  });
  return out;
}

function setup() {
  MEMO = {};
  const report = ensureSheets_().concat(repairSheets_());
  const lock = LockService.getScriptLock(); lock.waitLock(30000); HELD = true;
  let tmp = '';
  try {
    MEMO = { ss: MEMO.ss };
    const have = {}; readAll_('Settings').forEach(r => { have[r.key] = 1; });
    const add = Object.keys(DEFAULT_SETTINGS).filter(k => !have[k]).map(k => ({ key: k, value: DEFAULT_SETTINGS[k], updatedAt: ts_() }));
    appendRows_('Settings', add);
    cache_().remove('settings'); delete MEMO.settings;
    if (!readAll_('Groups').length) {
      const gs = []; for (let i = 1; i <= 8; i++) gs.push({ groupId: pad_(i, 2), name: 'บอร์ด ' + i, inviteCode: inviteCode_(), status: 'active', nextSeq: '1', createdAt: ts_() });
      appendRows_('Groups', gs); report.push('สร้าง 8 กลุ่ม');
    }
    forgetGroups_();
    if (!members_().some(m => m.role === 'admin')) {
      tmp = tempPassword_(); const salt = newSalt_();
      appendRows_('Members', [{
        uid: nextUid_(), memberId: 'SUPPORTER', username: 'supporter', displayName: 'Supporter', passHash: hashPw_(tmp, salt), salt: salt,
        role: 'admin', status: 'active', groupId: '', requestedGroupId: '', pendingGroupId: '', pendingFrom: '', mustChange: '1',
        failCount: '0', lockUntil: '', createdAt: ts_(), approvedAt: ts_(), idHistory: '', notice: '', signupGroupId: '',
      }]);
      report.push('สร้างบัญชี Supporter');
    }
  } finally { HELD = false; lock.releaseLock(); }
  MEMO = { ss: MEMO.ss };
  ensureBoards_(today_());
  const msg = report.concat(tmp ? ['ชื่อผู้ใช้: Supporter  รหัสชั่วคราว: ' + tmp + '  (ล็อกอินแล้วระบบจะให้ตั้งรหัสใหม่)'] : ['มีบัญชี Supporter อยู่แล้ว']);
  console.log(msg.join('\n'));
  return msg;
}

/* ------------------------------------------------------------------ */
/* อัปเกรดชีตเป็นระบบบอร์ดอัตโนมัติ (ไม่ต้องรันเอง)                      */
/* ------------------------------------------------------------------ */
const MIGRATION = '4.0';
/** ทำครั้งเดียว: เพิ่มคอลัมน์ lastBoardDate, เปลี่ยนชื่อ "กลุ่ม N" เป็น "บอร์ด N", เปิดใช้บัญชีที่รออนุมัติ */
function autoMigrate_() {
  if (cache_().get('mig') === MIGRATION) return;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('migration') === MIGRATION) { cache_().put('mig', MIGRATION, 21600); return; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return; // มีคนอื่นกำลังทำอยู่ ครั้งหน้าค่อยทำ
  HELD = true;
  try {
    if (props.getProperty('migration') === MIGRATION) return;
    MEMO = { ss: MEMO.ss };
    const log = [];
    // 1) คอลัมน์ใหม่ต่อท้ายชีต Members
    const sh = sheet_('Members'); const want = cols_('Members');
    const have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String).filter(x => x !== '');
    if (have.length < want.length) {
      if (sh.getMaxColumns() < want.length) sh.insertColumnsAfter(sh.getMaxColumns(), want.length - sh.getMaxColumns());
      sh.getRange(1, have.length + 1, 1, want.length - have.length).setValues([want.slice(have.length)]);
      sh.getRange(1, have.length + 1, sh.getMaxRows(), want.length - have.length).setNumberFormat('@');
      log.push('เพิ่มคอลัมน์ ' + want.slice(have.length).join(','));
    }
    // 2) ชื่อบอร์ด
    readAll_('Groups').slice().forEach(g => {
      const mm = String(g.name).match(/^กลุ่ม\s*(\d+)$/);
      if (mm) { g.name = 'บอร์ด ' + Number(mm[1]); updateObj_('Groups', g); log.push(g.groupId + '=' + g.name); }
    });
    forgetGroups_();
    // 3) ระบบใหม่สมัครแล้วใช้ได้ทันที → เปิดใช้บัญชีที่ค้างรออนุมัติ
    members_().filter(m => m.status === 'pending').map(m => m.uid).forEach(uid => {
      const m = memberByUid_(uid, true); m.status = 'active'; if (!m.approvedAt) m.approvedAt = ts_(); saveMember_(m);
      log.push('เปิดใช้ ' + m.memberId);
    });
    props.setProperty('migration', MIGRATION);
    cache_().put('mig', MIGRATION, 21600);
    console.log('อัปเกรดเป็นระบบบอร์ด ' + MIGRATION + ': ' + (log.join(' | ') || 'ไม่มีอะไรต้องเปลี่ยน'));
  } finally { HELD = false; lock.releaseLock(); MEMO = { ss: MEMO.ss }; }
}
/** (ไม่จำเป็นต้องรัน) สั่งอัปเกรดชีตทันทีจากหน้า editor */
function migrateToBoards() { MEMO = {}; HELD = false; cache_().remove('mig'); autoMigrate_(); return 'ok'; }

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'dailyJob') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(0).nearMinute(5).inTimezone(TZ).create();
  console.log('ตั้งงานรายวัน dailyJob ทุกวันเวลา ~00:05 แล้ว');
  return 'ok';
}

function resetSupporterPassword() {
  MEMO = {};
  const lock = LockService.getScriptLock(); lock.waitLock(30000); HELD = true;
  try {
    const m = members_().find(x => x.role === 'admin');
    if (!m) { console.log('ไม่พบบัญชี Supporter — รัน setup() ก่อน'); return; }
    const tmp = tempPassword_();
    m.salt = newSalt_(); m.passHash = hashPw_(tmp, m.salt); m.mustChange = '1'; m.failCount = '0'; m.lockUntil = ''; m.status = 'active';
    saveMember_(m); revokeSessions_(m.uid);
    console.log('ชื่อผู้ใช้: Supporter  รหัสชั่วคราวใหม่: ' + tmp);
    return tmp;
  } finally { HELD = false; lock.releaseLock(); }
}
