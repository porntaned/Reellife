# ทดสอบหน้าเว็บจริงด้วย Playwright: python3 -I test/e2e.py  (ต้องรัน node test/server.js 8787 ไว้ก่อน)
import json, re, sys, os, urllib.request
from playwright.sync_api import sync_playwright, expect

BASE = 'http://127.0.0.1:8787'           # หน้าเว็บ
API = 'http://localhost:8787/api'        # หลังบ้านคนละ origin → ทดสอบว่าไม่มี CORS preflight
QR = '/home/claude/tools/node_modules/qrcodejs/qrcode.min.js'
SHOTS = '/home/claude/shots'
os.makedirs(SHOTS, exist_ok=True)
DEVICES = [
    ('iphone', dict(viewport={'width': 390, 'height': 844}, device_scale_factor=3, is_mobile=True, has_touch=True,
                    user_agent='Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1')),
    ('android360', dict(viewport={'width': 360, 'height': 740}, device_scale_factor=3, is_mobile=True, has_touch=True,
                        user_agent='Mozilla/5.0 (Linux; Android 13; SM-A135F) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Mobile Safari/537.36')),
]
passed, fails = 0, []
# LIFF SDK จำลอง: เก็บสถานะใน localStorage, login() พาไปหน้า redirectUri พร้อม code/state เหมือนของจริง
FAKE_LIFF = """
window.liff = {
  init: async (o) => { window.__liffId = o.liffId; },
  isLoggedIn: () => !!localStorage.getItem('fake_line_sub'),
  isInClient: () => !!localStorage.getItem('fake_line_client'),
  login: (o) => { localStorage.setItem('fake_line_sub', localStorage.getItem('fake_line_next') || 'Ufake0000000000000000000000000001');
    const u = new URL((o && o.redirectUri) || location.href); u.searchParams.set('code', 'abc'); u.searchParams.set('state', 'xyz'); location.href = u.toString(); },
  logout: () => localStorage.removeItem('fake_line_sub'),
  getIDToken: () => { const s = localStorage.getItem('fake_line_sub'); return s ? 'tok:' + s + ':' + (localStorage.getItem('fake_line_name') || 'น้องไลน์') : null; },
};
"""
def api_call(action, **kw):
    body = json.dumps(dict(action=action, **kw)).encode()
    return json.loads(urllib.request.urlopen(urllib.request.Request(API, data=body, headers={'Content-Type': 'text/plain'})).read())

def get(path):
    return urllib.request.urlopen('http://127.0.0.1:8787' + path).read().decode()

def step(name, fn):
    global passed
    try:
        fn(); passed += 1; print('  ✓', name)
    except Exception as e:
        import traceback
        ln = [f.lineno for f in traceback.extract_tb(e.__traceback__) if f.filename.endswith('e2e.py')]
        fails.append(name); print('  ✗', name, '(line', ln[-1] if ln else '?', ')\n    ', str(e).split('\n')[0][:300])

def run_device(p, dname, opts):
    info = json.loads(get('/__seed'))
    browser = p.chromium.launch()
    ctx = browser.new_context(**opts, permissions=['clipboard-read', 'clipboard-write'])
    errors = []
    def route(r):
        u = r.request.url
        if 'cdnjs.cloudflare.com' in u and 'qrcode' in u:
            return r.fulfill(path=QR, content_type='text/javascript')
        if 'static.line-scdn.net/liff' in u:
            return r.fulfill(body=FAKE_LIFF, content_type='text/javascript')
        if 'fonts.googleapis.com' in u or 'fonts.gstatic.com' in u:
            return r.fulfill(status=200, body='', content_type='text/css')
        if u.startswith('https://www.facebook.com') or u.startswith('https://www.instagram.com'):
            return r.fulfill(status=200, body='<html><body>clip</body></html>', content_type='text/html')
        return r.continue_()
    ctx.route('**/*', route)
    page = ctx.new_page()
    page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
    page.on('console', lambda m: errors.append('console: ' + m.text) if m.type == 'error' else None)
    page.on('request', lambda r: errors.append('PREFLIGHT ' + r.url) if r.method == 'OPTIONS' else None)
    url = BASE + '/index.html?api=' + API
    shot = lambda n: page.screenshot(path=f'{SHOTS}/{dname}-{n}.png', full_page=False)

    def no_hscroll(where):
        w = page.evaluate('[document.documentElement.scrollWidth, window.innerWidth]')
        assert w[0] <= w[1], f'{where}: หน้าเลื่อนออกด้านข้าง {w}'

    def toast_has(text):
        try:
            expect(page.locator('.toast').filter(has_text=text).first).to_be_visible(timeout=5000)
        except AssertionError:
            raise AssertionError(f'ไม่เห็น toast "{text}" — toast ที่มี: {page.locator(".toast").all_inner_texts()}')

    print(f'\n[{dname} {opts["viewport"]["width"]}px]')

    def login_page():
        page.goto(url)
        expect(page.get_by_role('heading', name='เข้าสู่ระบบ')).to_be_visible()
        page.get_by_role('button', name='ลืมรหัสผ่าน').click()
        expect(page.locator('.modal')).to_contain_text('รหัสชั่วคราว')
        page.get_by_role('button', name='เข้าใจแล้ว').click()
        page.fill('input[name=login]', 'mem00'); page.fill('input[name=password]', 'wrongpass')
        page.get_by_role('button', name='เข้าสู่ระบบ').click()
        toast_has('ไม่ถูกต้อง')
        no_hscroll('login'); shot('01-login')
    step('หน้าเข้าสู่ระบบ + ลืมรหัส + รหัสผิด', login_page)

    def member_board():
        page.fill('input[name=password]', 'password1')
        page.get_by_role('button', name='เข้าสู่ระบบ').click()
        expect(page.locator('.hero .big')).to_contain_text('0/9')  # คลิปเพื่อน 9 (คลิป Supporter ไม่นับ)
        expect(page.locator('li.clip')).to_have_count(10)
        no_hscroll('board'); shot('02-board')
    step('สมาชิกเข้าบอร์ด เห็นความคืบหน้าและคลิป', member_board)

    def open_clip():
        first = page.locator('li.clip').nth(1)  # คลิปแรกเป็นของ Supporter
        opened = first.locator('.name').inner_text()
        with ctx.expect_page() as pinfo:
            first.get_by_role('button', name='ดูคลิป').click()
        pop = pinfo.value
        pop.wait_for_url(re.compile(r'facebook\.com/reel/'), timeout=8000)
        pop.close()
        expect(page.locator('.hero .big')).to_contain_text('1/9')
        expect(page.locator('#missText')).to_have_text('ยังไม่ได้ดู 8 คลิป')
        expect(page.get_by_role('button', name=re.compile('^ยังไม่ดู'))).to_contain_text('9')  # รวมคลิปแอดมิน
        expect(page.locator('li.clip').last).to_contain_text('ดูแล้ว 1 ครั้ง')  # คลิปที่ดูแล้วย้ายไปท้ายรายการ
        expect(page.locator('li.clip').last.locator('.name')).to_have_text(opened)
    step('กดดูคลิป → เปิดแท็บใหม่แล้วใส่ลิงก์ + นับคลิก', open_clip)

    def copy_link():
        page.locator('li.clip').nth(1).get_by_role('button', name='คัดลอกลิงก์').click()
        toast_has('คัดลอกลิงก์แล้ว')
        clip = page.evaluate('navigator.clipboard.readText()')
        assert 'facebook.com/reel/' in clip, clip
        expect(page.locator('.hero .big')).to_contain_text('2/9')
    step('คัดลอกลิงก์นับเป็นคลิก', copy_link)

    def filters():
        page.get_by_role('button', name=re.compile('^ยังไม่ดู')).click()
        expect(page.locator('li.clip')).to_have_count(8)  # รวมคลิปแอดมิน
        page.get_by_role('button', name=re.compile('^ดูแล้ว')).click()
        expect(page.locator('li.clip')).to_have_count(2)
        assert page.get_by_role('button', name=re.compile('^คลิปแอดมิน')).count() == 0
        page.get_by_role('button', name=re.compile('^ทั้งหมด')).click()
        expect(page.locator('li.clip').first).to_contain_text('Supporter')  # ยังไม่ดู → อยู่บน
        expect(page.locator('li.clip').last).to_contain_text('ดูแล้ว')
        page.fill('input[type=search]', 'สินค้าทดสอบ 5')
        expect(page.locator('li.clip')).to_have_count(1)
        page.fill('input[type=search]', '')
        expect(page.locator('li.clip')).to_have_count(10)
    step('ตัวกรอง (คลิปแอดมินรวมในทั้งหมด) / คลิปที่ดูแล้วอยู่ท้าย / ค้นหา', filters)

    def my_stats():
        expect(page.locator('#myStats')).to_contain_text('มีคนดูแล้ว')
        expect(page.locator('#myStats')).to_contain_text('/9 คน')
    step('สมาชิกเห็นว่าคลิปของตัวเองมีคนดูกี่คน', my_stats)

    def proof():
        seen = page.locator('li.clip.seen').first
        name = seen.locator('.name').inner_text()
        seen.locator('input[name=text]').fill('🔥 ' + name + ' ...')
        seen.get_by_role('button', name='ส่งหลักฐาน').click()
        toast_has('ผ่านอัตโนมัติ')
        expect(page.locator('li.clip.seen').first).to_contain_text('หลักฐาน: ผ่าน')
    step('ส่งหลักฐานชื่อสินค้า ผ่านอัตโนมัติ', proof)

    def second_post():
        page.locator('.tabbar').get_by_role('button', name='ลงลิงก์').click()
        expect(page.get_by_role('heading', name='ลงลิงก์ของวันที่ 05/12/2569')).to_be_visible()
        page.fill('input[name=url]', 'https://www.instagram.com/reel/XYZ' + dname + '/')
        page.fill('textarea[name=productName]', 'สั้น')
        expect(page.locator('#nameHint')).to_contain_text('สั้นผิดปกติ')
        page.fill('textarea[name=productName]', 'เสื้อยืดคอกลม Oversize ผ้าคอตตอน 100%')
        page.get_by_role('button', name='ส่งลิงก์').click()
        toast_has('ส่งลิงก์แล้ว: บอร์ด 01')
        expect(page.locator('.note')).to_contain_text('ครบ 2 ลิงก์')
        no_hscroll('post'); shot('03-post')
    step('ลงลิงก์ที่ 2 (บอร์ดเดียวกัน)', second_post)

    def edit_mine():
        page.get_by_role('button', name='แก้ไข').first.click()
        page.fill('.modal textarea[name=productName]', 'ชื่อสินค้าที่แก้ไขแล้ว ยาวพอสมควร')
        page.locator('.modal').get_by_role('button', name='บันทึก').click()
        toast_has('บันทึกการแก้ไขแล้ว')
        expect(page.locator('#main')).to_contain_text('ชื่อสินค้าที่แก้ไขแล้ว')
    step('แก้ไขคลิปของฉัน', edit_mine)

    def history_acc():
        page.locator('.tabbar').get_by_role('button', name='ประวัติ').click()
        expect(page.locator('table')).to_contain_text('วันนี้')
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click()
        expect(page.locator('.idcard .id')).to_have_text('RM-01-00001')
        page.get_by_role('button', name='คัดลอกรหัส').click(); toast_has('คัดลอกรหัสแล้ว')
        page.get_by_role('button', name='บันทึกเป็นรูป').click()
        expect(page.locator('.modal img')).to_be_visible()
        page.locator('.modal').get_by_role('button', name='ปิด').click()
        page.select_option('form[data-form=requestMove] select', '03')
        page.get_by_role('button', name='ส่งคำขอ').click(); toast_has('ส่งคำขอย้ายกลุ่มแล้ว')
        page.fill('input[name=old]', 'password1'); page.fill('form[data-form=changePw] input[name=p1]', 'password2'); page.fill('form[data-form=changePw] input[name=p2]', 'password2')
        page.get_by_role('button', name='เปลี่ยนรหัสผ่าน').click(); toast_has('เปลี่ยนรหัสผ่านแล้ว')
        no_hscroll('account'); shot('04-account')
        page.get_by_role('button', name='ออกจากระบบ').click()
        expect(page.get_by_role('heading', name='เข้าสู่ระบบ')).to_be_visible()
    step('ประวัติ + บัญชี (คัดลอก/รูป/ขอย้าย/เปลี่ยนรหัส/ออก)', history_acc)

    def not_posted():
        page.fill('input[name=login]', 'RM-01-00011'); page.fill('input[name=password]', 'password1')
        page.get_by_role('button', name='เข้าสู่ระบบ').click()
        expect(page.locator('.hero')).to_contain_text('ลงลิงก์ของคุณก่อน')
        shot('05-noboard')
        page.locator('.hero').get_by_role('button', name='ลงลิงก์ของฉัน').click()
        page.fill('input[name=url]', 'https://www.facebook.com/reel/55511' + dname[-1])
        page.fill('textarea[name=productName]', 'หมวกบักเก็ตผ้าฝ้าย สีครีม ใส่ได้ทุกเพศ')
        page.get_by_role('button', name='ส่งลิงก์').click()
        toast_has('บอร์ด 01')
        expect(page.locator('.hero .big')).to_contain_text('/')
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click()
        page.get_by_role('button', name='ออกจากระบบ').click()
    step('คนยังไม่ลงคลิป → ลงคลิปแรก แล้วบอร์ดเปิด', not_posted)

    def register():
        code = info['groups'][3]['inviteCode']
        page.goto(BASE + '/index.html?api=' + API + '&join=' + code)
        try:
            expect(page.get_by_role('heading', name='สมัครเข้า กลุ่ม 4')).to_be_visible()
        except AssertionError:
            raise AssertionError('หน้าที่เห็น: ' + page.locator('#app').inner_text()[:200].replace('\n', ' | ') + ' url=' + page.url)
        page.get_by_text('หรือตั้งชื่อผู้ใช้และรหัสผ่านเอง').click()
        page.fill('input[name=username]', 'Newbie' + dname[:3].upper()); page.fill('input[name=p1]', '23456789'); page.fill('input[name=p2]', '23456780')
        page.get_by_role('button', name='สมัครสมาชิก').click(); toast_has('ไม่ตรงกัน')
        page.fill('input[name=p2]', '23456789')
        page.get_by_role('button', name='สมัครสมาชิก').click()
        expect(page.locator('#newId')).to_have_text('RM-04-00001')
        no_hscroll('registered'); shot('06-registered')
        page.get_by_role('button', name='ไปต่อ').click()
        expect(page.locator('.note')).to_contain_text('รอแอดมินอนุมัติ')
        page.get_by_role('button', name='ตรวจสถานะอีกครั้ง').click(); toast_has('ยังรออนุมัติ')
        page.get_by_role('button', name='ออกจากระบบ').click()
    step('สมัครผ่านลิงก์เชิญ → ได้รหัสทันที → รออนุมัติ', register)

    def bad_join():
        page.goto(BASE + '/index.html?api=' + API + '&join=NOPE99')
        expect(page.locator('#app')).to_contain_text('ลิงก์สมัครใช้ไม่ได้')
    step('ลิงก์เชิญผิด แสดงทางไปต่อ', bad_join)

    def admin_login():
        page.goto(url)
        page.fill('input[name=login]', 'Supporter'); page.fill('input[name=password]', 'adminpass123')
        page.get_by_role('button', name='เข้าสู่ระบบ').click()
        expect(page.get_by_role('heading', name=re.compile('^ภาพรวม'))).to_be_visible()
        expect(page.locator('table').first).to_contain_text('กลุ่ม 1')
        no_hscroll('admin-overview'); shot('07-admin-overview')
    step('แอดมินเข้าภาพรวม', admin_login)

    def atab(name):
        page.locator('.atop').get_by_role('tab', name=re.compile('^' + name)).click()

    def admin_tabs():
        for t in ['บอร์ด', 'ลงคลิป', 'ตั้งค่าบอร์ด', 'รายคลิป', 'สมาชิกวันนี้', 'ผู้สมัครใหม่', 'ตรวจหลักฐาน', 'สมาชิกทั้งหมด', 'ปรับยอด', 'จัดการกลุ่ม', 'บัญชี', 'ภาพรวม']:
            atab(t)
            expect(page.locator('#main h1')).to_be_visible(timeout=6000)
            assert 'ระบบขัดข้อง' not in page.locator('#main').inner_text(), t
            no_hscroll('admin ' + t)
    step('แอดมินเปิดได้ทุกแท็บ ไม่มีหน้าล้น', admin_tabs)

    def admin_flow():
        page.select_option('[data-input=group]', '01')
        atab('บอร์ด'); expect(page.locator('#main')).to_contain_text('กลุ่ม 1 · บอร์ด 01')
        shot('08-admin-boards')
        page.locator('#main tr.click').nth(1).click()
        expect(page.locator('#main')).to_contain_text('คนยังไม่กด')
        page.get_by_role('button', name='แก้ไขลิงก์').click()
        page.fill('.modal textarea[name=productName]', 'แอดมินแก้ชื่อให้ สินค้าทดสอบ')
        page.locator('.modal').get_by_role('button', name='บันทึก').click(); toast_has('บันทึกการแก้ไขแล้ว')
        expect(page.locator('#main h2')).to_contain_text('แอดมินแก้ชื่อให้')
        page.fill('input[name=delta]', '3'); page.fill('input[name=reason]', 'ทดสอบปรับยอด')
        page.get_by_role('button', name='บันทึกการปรับยอด').click(); toast_has('บันทึกการปรับยอดแล้ว')
        page.locator('#main').get_by_role('button', name='ยกเลิก').first.click(); toast_has('ยกเลิกการปรับยอดแล้ว')
        page.get_by_role('button', name='พักคลิป').click(); toast_has('พักคลิปแล้ว')
        page.get_by_role('button', name='เปิดคลิปอีกครั้ง').click(); toast_has('เปิดคลิปแล้ว')
        shot('09-admin-video')
        atab('สมาชิกวันนี้')
        page.locator('.chip', has_text='ไม่เข้าเลย').click()
        page.get_by_role('button', name=re.compile('คัดลอกรายชื่อ')).click(); toast_has('รายชื่อแล้ว')
        clip = page.evaluate('navigator.clipboard.readText()'); assert 'RM-01' in clip, clip
        shot('10-admin-today')
        page.select_option('[data-input=group]', '')
        atab('ผู้สมัครใหม่')
        expect(page.locator('#main')).to_contain_text('waiting1')
        page.locator('#main div[data-u]').filter(has_text='waiting1').get_by_role('button', name='อนุมัติ').click()
        toast_has('อนุมัติ RM-03-')
        atab('ลงคลิป')
        page.fill('input[name=url]', 'https://www.facebook.com/reel/888' + dname[-1]); page.fill('textarea[name=productName]', 'คลิปแอดมิน ทดสอบจากหน้าเว็บ')
        page.select_option('form[data-form=adminPost] select[name=groupId]', '02')
        page.locator('form[data-form=adminPost]').get_by_role('button', name='ลงคลิป').click(); toast_has('ลงคลิปแล้ว: กลุ่ม 2')
        expect(page.locator('#main')).to_contain_text('เฉพาะ' if False else 'กลุ่ม 2')
        atab('ตั้งค่าบอร์ด')
        page.get_by_role('button', name='ปิดรับลิงก์', exact=True).click(); page.get_by_role('button', name='ยืนยัน').click(); toast_has('ปิดรับลิงก์แล้ว')
        page.get_by_role('button', name='เปิดรับลิงก์อีกครั้ง').click(); toast_has('เปิดรับลิงก์แล้ว')
        page.locator('#main').get_by_role('button', name='ลบ').last.click()
        page.locator('.modal').get_by_role('button', name='ลบบอร์ด').click(); toast_has('พิมพ์วันที่')
        page.fill('.modal input[name=confirm]', '05/12/2569'); page.locator('.modal').get_by_role('button', name='ลบบอร์ด').click(); toast_has('ลบบอร์ดแล้ว')
        page.get_by_role('button', name='บันทึกค่าระบบ').click(); toast_has('ค่า')
        shot('11-admin-bset')
        atab('สมาชิกทั้งหมด')
        page.fill('input[name=q]', 'mem03'); page.locator('form[data-form=mq] button').click()
        expect(page.locator('#main .list>div')).to_have_count(1)
        page.get_by_role('button', name='รีเซ็ตรหัส').click(); page.get_by_role('button', name='ยืนยัน').click()
        expect(page.locator('#tmpPw')).to_have_text(re.compile(r'^[a-z0-9]{8}$'))
        page.locator('.modal').get_by_role('button', name='ปิด').click()
        page.select_option('[id^=mv-]', '05'); page.get_by_role('button', name='ย้าย', exact=True).click(); page.get_by_role('button', name='ยืนยัน').click(); toast_has('ย้ายไป กลุ่ม 5 แล้ว รหัสใหม่ RM-05-')
        page.get_by_role('button', name='ระงับ').click(); page.get_by_role('button', name='ยืนยัน').click(); toast_has('ระงับบัญชีแล้ว')
        page.get_by_role('button', name='เปิดบัญชี').click(); toast_has('เปิดบัญชีแล้ว')
        atab('จัดการกลุ่ม')
        expect(page.locator('.qrbox canvas, .qrbox img').first).to_be_attached(timeout=6000)
        page.get_by_role('button', name='บันทึกรูป QR').first.click()
        expect(page.locator('.modal img')).to_be_visible()
        page.locator('.modal').get_by_role('button', name='ปิด').click()
        page.fill('input[name=siteUrl]', 'https://porntaned.github.io/Reellife/'); page.get_by_role('button', name='บันทึกลิงก์หน้าเว็บ').click(); toast_has('บันทึกลิงก์หน้าเว็บแล้ว')
        expect(page.locator('#main')).to_contain_text('https://liff.line.me/2013001621-EEHH2F9v?join=')
        page.fill('form[data-form=addGroup] input', 'กลุ่ม 9'); page.get_by_role('button', name='เพิ่มกลุ่ม').click(); toast_has('เพิ่ม กลุ่ม 9 แล้ว')
        no_hscroll('groups'); shot('12-admin-groups')
        atab('ภาพรวม'); page.locator('#main tr.click', has_text='กลุ่ม 2').first.click()
        expect(page.locator('#main h3').first).to_have_text('กลุ่ม 2')
    step('แอดมิน: รายคลิป/ปรับยอด/พัก/ทวงงาน/อนุมัติ/ลงคลิป/ตั้งค่า/ลบบอร์ด/รีเซ็ต/ย้าย/ระงับ/QR/เพิ่มกลุ่ม', admin_flow)

    def suspended_kick():
        # สมาชิกโดนระงับระหว่างใช้งาน → ถูกพาออกไปหน้าเข้าสู่ระบบ
        p2 = ctx.new_page(); p2.on('pageerror', lambda e: errors.append('pageerror2: ' + str(e)))
        p2.goto(url); p2.evaluate('localStorage.clear()'); p2.reload()
        p2.fill('input[name=login]', 'mem05'); p2.fill('input[name=password]', 'password1'); p2.get_by_role('button', name='เข้าสู่ระบบ').click()
        expect(p2.locator('.hero')).to_be_visible()
        uid = None
        page.evaluate('1')
        # แอดมินระงับผ่าน API ด้วย token ของหน้าแอดมิน
        tok = page.evaluate("localStorage.getItem('rl_token')")
        # p2 ใช้ localStorage เดียวกัน (context เดียว) จึงเปลี่ยน token ของ page ด้วย ให้แอดมินใช้ API ตรง
        res = json.loads(urllib.request.urlopen(urllib.request.Request(API, data=json.dumps({'action': 'login', 'login': 'Supporter', 'password': 'adminpass123'}).encode(), headers={'Content-Type': 'text/plain'})).read())
        at = res['data']['token']
        ms = json.loads(urllib.request.urlopen(urllib.request.Request(API, data=json.dumps({'action': 'adminMembers', 'token': at, 'q': 'mem05'}).encode(), headers={'Content-Type': 'text/plain'})).read())
        uid = ms['data']['items'][0]['uid']
        urllib.request.urlopen(urllib.request.Request(API, data=json.dumps({'action': 'adminSetMemberStatus', 'token': at, 'uid': uid, 'status': 'suspended'}).encode(), headers={'Content-Type': 'text/plain'})).read()
        p2.locator('.tabbar').get_by_role('button', name='บอร์ด', exact=True).click()
        expect(p2.get_by_role('heading', name='เข้าสู่ระบบ')).to_be_visible()
        p2.close()
    step('ระงับบัญชีระหว่างใช้งาน → ถูกพาออกทันที', suspended_kick)

    def after_six():
        get('/__time?d=2026-12-05&t=18:30')
        page.goto(url); page.evaluate('localStorage.clear()'); page.reload()
        page.fill('input[name=login]', 'mem01'); page.fill('input[name=password]', 'password1'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        expect(page.locator('.hero')).to_contain_text('ดูได้ถึง')
        expect(page.locator('.note.warnbox').filter(has_text='ยังลงลิงก์ของวันที่ 06/12/2569 ไม่ได้')).to_be_visible()
        page.locator('.tabbar').get_by_role('button', name='ลงลิงก์').click()
        expect(page.locator('#main')).to_contain_text('ดูคลิปเพื่อนในบอร์ดวันที่ 05/12/2569 ให้ครบก่อน')
        page.get_by_role('button', name='ไปดูคลิปที่ยังไม่ดู').click()
        expect(page.get_by_role('button', name=re.compile('^ยังไม่ดู')).first).to_have_class(re.compile('on'))
        no_hscroll('gate'); shot('14-gate')
        # ดูคลิปที่เหลือทั้งหมดผ่านปุ่ม "คัดลอกลิงก์" (นับเป็นคลิกเหมือนกัน)
        for _ in range(20):
            btn = page.locator('li.clip').filter(has_not=page.locator('.seenmark')).first
            if btn.count() == 0: break
            btn.get_by_role('button', name='คัดลอกลิงก์').click()
            page.wait_for_timeout(250)
        toast_has('ดูคลิปเพื่อนครบแล้ว')
        page.locator('.tabbar').get_by_role('button', name='ลงลิงก์').click()
        expect(page.get_by_role('heading', name='ลงลิงก์ของวันที่ 06/12/2569')).to_be_visible()
        page.fill('input[name=url]', 'https://www.facebook.com/reel/1830' + dname[-1]); page.fill('textarea[name=productName]', 'ลิงก์ของพรุ่งนี้ ลงหลังหกโมงเย็น')
        page.get_by_role('button', name='ส่งลิงก์').click(); toast_has('บอร์ด 01 - 06/12/2569')
        expect(page.get_by_role('button', name=re.compile('บอร์ดพรุ่งนี้'))).to_be_visible()
        page.get_by_role('button', name=re.compile('บอร์ดพรุ่งนี้')).click()
        expect(page.locator('.hero h2')).to_contain_text('06/12/2569')
        no_hscroll('two boards'); shot('15-two-boards')
        # แอดมินกด "บอร์ดพรุ่งนี้" แล้วเห็นลิงก์ที่ลงหลัง 18:00
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click(); page.get_by_role('button', name='ออกจากระบบ').click()
        page.fill('input[name=login]', 'Supporter'); page.fill('input[name=password]', 'adminpass123'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        page.locator('.atop').get_by_role('tab', name=re.compile('^บอร์ด$')).click()
        expect(page.locator('#main')).not_to_contain_text('ลิงก์ของพรุ่งนี้ ลงหลังหกโมงเย็น')
        page.locator('.atop').get_by_role('button', name=re.compile('บอร์ดพรุ่งนี้')).click()
        expect(page.locator('#main')).to_contain_text('ลิงก์ของพรุ่งนี้ ลงหลังหกโมงเย็น')
        shot('15b-admin-tomorrow')
        page.locator('.atop').get_by_role('tab', name='บัญชี').click(); page.get_by_role('button', name='ออกจากระบบ').click()
    step('หลัง 18:00: ต้องดูบอร์ดวันนี้ครบก่อน → ลงลิงก์ของพรุ่งนี้ → เห็น 2 บอร์ด', after_six)

    def lock_unlock():
        get('/__time?d=2026-12-06&t=00:05'); get('/__job'); get('/__time?d=2026-12-06&t=09:00')
        page.goto(url); page.evaluate('localStorage.clear()'); page.reload()
        page.fill('input[name=login]', 'mem02'); page.fill('input[name=password]', 'password1'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        expect(page.locator('.note.warnbox').filter(has_text='ถูกล็อกการลงลิงก์ถึงวันที่ 10/12/2569')).to_be_visible()
        page.locator('.tabbar').get_by_role('button', name='ประวัติ').click()
        expect(page.locator('#main')).to_contain_text('ถูกล็อกการลงลิงก์ถึงวันที่ 10/12/2569')
        shot('16-locked')
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click(); page.get_by_role('button', name='ออกจากระบบ').click()
        page.fill('input[name=login]', 'Supporter'); page.fill('input[name=password]', 'adminpass123'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        expect(page.locator('#main h1')).to_be_visible()
        page.locator('.atop').get_by_role('tab', name=re.compile('^สมาชิกทั้งหมด')).click()
        page.fill('input[name=q]', 'mem02'); page.locator('form[data-form=mq] button').click()
        expect(page.locator('#main')).to_contain_text('ล็อกลงลิงก์ถึง 10/12/2569')
        page.get_by_role('button', name='ปลดล็อกลงลิงก์').click(); page.get_by_role('button', name='ยืนยัน').click()
        toast_has('ปลดล็อกแล้ว')
        expect(page.locator('#main')).not_to_contain_text('ล็อกลงลิงก์ถึง')
        page.locator('.atop').get_by_role('tab', name=re.compile('^สมาชิกวันนี้')).click()
        expect(page.locator('#main')).to_be_visible()
        page.locator('.atop').get_by_role('tab', name='บัญชี').click(); page.get_by_role('button', name='ออกจากระบบ').click()
    step('เที่ยงคืนล็อกคนดูไม่ครบ 5 วัน → แอดมินปลดล็อก', lock_unlock)

    def must_change():
        page.goto(url); page.evaluate('localStorage.clear()'); page.reload()
        page.fill('input[name=login]', 'Supporter'); page.fill('input[name=password]', 'adminpass123'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        expect(page.locator('#main h1')).to_be_visible()
        page.locator('.atop').get_by_role('tab', name=re.compile('^สมาชิกทั้งหมด')).click()
        page.fill('input[name=q]', 'mem07'); page.locator('form[data-form=mq] button').click()
        page.get_by_role('button', name='รีเซ็ตรหัส').click(); page.get_by_role('button', name='ยืนยัน').click()
        tmp = page.locator('#tmpPw').inner_text()
        page.locator('.modal').get_by_role('button', name='ปิด').click()
        page.locator('.atop').get_by_role('tab', name='บัญชี').click(); page.get_by_role('button', name='ออกจากระบบ').click()
        page.fill('input[name=login]', 'mem07'); page.fill('input[name=password]', tmp); page.get_by_role('button', name='เข้าสู่ระบบ').click()
        expect(page.get_by_role('heading', name='ตั้งรหัสผ่านใหม่')).to_be_visible()
        page.fill('input[name=p1]', 'brandnew1'); page.fill('input[name=p2]', 'brandnew1'); page.get_by_role('button', name='บันทึกรหัสผ่าน').click()
        expect(page.locator('.hero')).to_be_visible()
        shot('13-after-reset')
    step('รีเซ็ตรหัส → บังคับตั้งรหัสใหม่ → ใช้งานต่อ', must_change)

    def line_flow():
        at = api_call('login', login='Supporter', password='adminpass123')['data']['token']
        r = api_call('adminSaveSettings', token=at, settings={'liffId': '2001234567-AbCdEfGh', 'lineChannelId': '2001234567'}); assert r['ok'], r
        code = info['groups'][4]['inviteCode']
        page.goto(url); page.evaluate("localStorage.clear(); sessionStorage.clear(); localStorage.setItem('fake_line_next','Uline" + dname + "000000000000000000000001'); localStorage.setItem('fake_line_name','มะลิ " + dname + "')")
        page.goto(BASE + '/index.html?api=' + API + '&join=' + code)
        page.get_by_role('button', name='สมัครด้วย LINE').click()
        expect(page.locator('#newId')).to_have_text(re.compile(r'^RM-05-\d{5}$'))
        expect(page.locator('.idcard')).to_contain_text('ชื่อ LINE มะลิ')
        assert 'code=' not in page.url and 'join=' not in page.url, page.url
        shot('15-line-registered')
        page.get_by_role('button', name='ไปต่อ').click()
        expect(page.locator('.note')).to_contain_text('รอแอดมินอนุมัติ')
        uid = api_call('adminSignups', token=at)['data']['items']; uid = [x for x in uid if x['groupId'] == '05'][0]['uid']
        api_call('adminDecideSignup', token=at, uid=uid, approve=True)
        # เข้าใหม่จากเบราว์เซอร์ธรรมดา → ปุ่มเข้าด้วย LINE
        page.evaluate("localStorage.removeItem('rl_token')"); page.goto(url)
        page.get_by_role('button', name='เข้าด้วย LINE').click()
        expect(page.locator('.hero')).to_contain_text('ลงลิงก์ของคุณก่อน')
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click()
        expect(page.locator('#main')).to_contain_text('ผูกแล้ว')
        page.fill('form[data-form=setPw] input[name=p1]', '23456789'); page.fill('form[data-form=setPw] input[name=p2]', '23456789')
        page.get_by_role('button', name='ตั้งรหัสผ่านสำรอง').click(); toast_has('ตั้งรหัสผ่านสำรองแล้ว')
        expect(page.locator('form[data-form=changePw]')).to_be_visible()
        no_hscroll('line account'); shot('16-line-account')
        # เปิดในแอป LINE (user agent มี Line/) โดยไม่มี token → เข้าอัตโนมัติ
        page.evaluate("localStorage.removeItem('rl_token'); localStorage.setItem('fake_line_client','1')")
        lo = dict(opts); lo['user_agent'] = opts['user_agent'] + ' Line/14.19.0'
        ctxL = browser.new_context(**lo, storage_state=ctx.storage_state()); ctxL.route('**/*', route)
        pl = ctxL.new_page(); pl.on('pageerror', lambda e: errors.append('pageerrorL: ' + str(e)))
        pl.goto(url)
        expect(pl.locator('.hero')).to_be_visible()
        # บัญชี LINE ที่ยังไม่สมัคร เปิดในแอป LINE → แจ้งให้ใช้ลิงก์สมัคร
        pl.evaluate("localStorage.removeItem('rl_token'); localStorage.setItem('fake_line_sub','Unot" + dname + "registered000000000000001')"); pl.goto(url)
        expect(pl.locator('.note')).to_contain_text('ยังไม่ได้สมัคร')
        ctxL.close()
        page.evaluate("localStorage.removeItem('fake_line_client')")
    step('สมัครด้วย LINE → รหัสทันที → อนุมัติ → เข้าด้วย LINE / อัตโนมัติในแอป LINE / ตั้งรหัสสำรอง', line_flow)

    def link_line():
        page.evaluate("localStorage.clear(); sessionStorage.clear(); localStorage.setItem('fake_line_next','Ulink" + dname + "0000000000000000000000001')")
        page.goto(url)
        page.fill('input[name=login]', 'mem08'); page.fill('input[name=password]', 'password1'); page.get_by_role('button', name='เข้าสู่ระบบ', exact=True).click()
        page.locator('.tabbar').get_by_role('button', name='บัญชี').click()
        page.get_by_role('button', name='ผูกบัญชี LINE').click()
        toast_has('ผูกบัญชี LINE แล้ว')
        expect(page.locator('#main')).to_contain_text('ผูกแล้ว')
    step('สมาชิกเดิมผูกบัญชี LINE', link_line)

    real_errors = [e for e in errors if 'favicon' not in e]
    step('ไม่มี JavaScript error และไม่มี CORS preflight', lambda: (_ for _ in ()).throw(AssertionError('; '.join(real_errors[:5]))) if real_errors else None)
    browser.close()

with sync_playwright() as p:
    for d in DEVICES:
        run_device(p, *d)
print(f'\n{passed} ผ่าน, {len(fails)} ไม่ผ่าน')
if fails:
    print('ไม่ผ่าน:\n - ' + '\n - '.join(fails)); sys.exit(1)
