#!/usr/bin/env python3
"""
สร้างไฟล์หน้าเว็บใหม่จากไฟล์ Excel ของ AppSheet
ไม่เก็บชื่อสถานที่ พิกัด เบอร์โทร และชื่อคนลงในไฟล์
แก้คำพิมพ์ผิดและช่องว่างที่เกิน และตัดเคสพยากรณ์อากาศออก

ติดตั้งครั้งเดียว:   pip install pandas openpyxl cryptography

วิธีใช้:
    python make_site.py ไฟล์ข้อมูล.xlsx index.html ผลลัพธ์.html
    (สคริปต์จะถามรหัสเปิดเว็บ ข้อมูลเคสจะถูกเข้ารหัสด้วยรหัสนี้)
    (ใช้ไฟล์ .csv แทน .xlsx ได้)

    ไฟล์ข้อมูล.xlsx  ไฟล์ Excel ข้อมูลเคสล่าสุด
    index.html       ไฟล์หน้าเว็บปัจจุบัน ใช้เป็นต้นแบบ โค้ดและหน้าตาจะไม่เปลี่ยน
    ผลลัพธ์.html     ไฟล์ใหม่ที่ใช้อัปโหลดขึ้น GitHub แทนไฟล์เดิม
"""
import sys
import re
import json
import gzip
import base64
import hashlib
import os
import getpass
import pandas as pd

SEV = {'แดง': 'r', 'เหลือง': 'y', 'เขียว': 'g'}
BLOB = re.compile(r'(<div id="data-blob" style="display:none"(?: data-enc="1")?>)([A-Za-z0-9+/=]+)(</div>)')
BLOB_OPEN = '<div id="data-blob" style="display:none" data-enc="1">'
ITERATIONS = 600000  # must match the page


# Phone numbers are removed from case text before it goes on the web
PHONE = re.compile(r'(?<![\d/.])(?:\+66[\s-]?|0)(?:\d{1,2}[\s.-]?\d{3}[\s.-]?\d{3,4}|\d[\s.-]?\d{4}[\s.-]?\d{4})(?![\d/])')
PHONE_AFTER_WORD = re.compile(r'(โทร\S{0,4}[\s.]*)0(?:[\s.-]?\d){8,9}')
PHONE_MASK = '[ลบเบอร์โทร]'


def strip_phones(s):
    s = PHONE_AFTER_WORD.sub(lambda m: m.group(1) + PHONE_MASK, s)
    return PHONE.sub(PHONE_MASK, s)


# Typo fixes: only words that are clearly mistyped, nothing else is reworded
FIXES = [
    (r'ประสารถรพยาบาล', 'ประสานรถพยาบาล'),
    (r'สัญญาน', 'สัญญาณ'), (r'ปฎิบัติ', 'ปฏิบัติ'), (r'สังเกตุ', 'สังเกต'),
    (r'ซ็อต', 'ช็อต'), (r'ช๊อต', 'ช็อต'), (r'ใหม้', 'ไหม้'),
    (r'สามารภ', 'สามารถ'), (r'สามาถ', 'สามารถ'), (r'ประมาน', 'ประมาณ'), (r'อนุญาติ', 'อนุญาต'),
    (r'ตรวสอบ', 'ตรวจสอบ'), (r'ตรวจสบ', 'ตรวจสอบ'), (r'เข้าตรวจสอ(?=\s)', 'เข้าตรวจสอบ'),
    (r'ผู้พักอาสัย', 'ผู้พักอาศัย'), (r'ผู้พักอศัย', 'ผู้พักอาศัย'), (r'ผู้พักอาศับ', 'ผู้พักอาศัย'), (r'พักอาศํย', 'พักอาศัย'),
    (r'เรียบร้อบ', 'เรียบร้อย'), (r'เรีบยร้อย', 'เรียบร้อย'), (r'เรียบรอย', 'เรียบร้อย'), (r'เรียนร้อย', 'เรียบร้อย'),
    (r'เหตการณ์', 'เหตุการณ์'), (r'ศรีษะ', 'ศีรษะ'), (r'ชำรุต', 'ชำรุด'),
    (r'ดำเนนการ', 'ดำเนินการ'), (r'ดำเนิการ', 'ดำเนินการ'), (r'ดำเนิดการ', 'ดำเนินการ'), (r'ดำเนินกาาร', 'ดำเนินการ'),
    (r'แก้ใข', 'แก้ไข'), (r'แก้ไข้', 'แก้ไข'), (r'เบื่องต้น', 'เบื้องต้น'), (r'เบื้องตัน', 'เบื้องต้น'),
    (r'ชั่วครวาว', 'ชั่วคราว'), (r'ชั่วครวา', 'ชั่วคราว'), (r'ประสาร', 'ประสาน'), (r'ประสาณ', 'ประสาน'),
    (r'ซ่อมแซ่ม', 'ซ่อมแซม'), (r'ภาในห้อง', 'ภายในห้อง'), (r'สาเหต(?=\s)', 'สาเหตุ'), (r'ประตูู+', 'ประตู'),
]
FIXES = [(re.compile(a), b) for a, b in FIXES]


def fix_text(s):
    """Fix typos and spacing only: extra spaces, and spaces at the start or end of a line."""
    if not isinstance(s, str):
        return s
    for a, b in FIXES:
        s = a.sub(b, s)
    s = re.sub(r'[ \t\u00a0\u2000-\u200a\u3000]{2,}', ' ', s)
    s = re.sub(r'[ \t\u00a0\u2000-\u200a\u3000]+(?=\r?\n)', '', s)
    s = re.sub(r'(?<=\n)[ \t\u00a0\u2000-\u200a\u3000]+', '', s)
    return s.strip(" \t\u00a0\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u3000")


def is_forecast(detail):
    """Weather forecast posts are not kept on the web."""
    return isinstance(detail, str) and 'พยากรณ์อากาศ' in detail


# Person names are removed from case text: names after "คุณ", and the same names elsewhere
NAME_MASK = '***'
# Staff codes such as HCM3, SHCM8, OMS14 lose their number so they don't point to one person
ROLE_NUM = re.compile(r'(?<![A-Za-z])(SHCM|HCM|OMS)[ .]?\d{1,3}(?!\d)([ก-๙])?')
NOT_NAME = (r'(?:ภาพ|สมบัติ|ค่า|ประโยชน์|ลักษณะ|ธรรม(?![ก-๙])|แม่|เเม่|พ่อ|ยาย|ตา(?![ก-๙])|ลุง|ป้า|ครู|หมอ|หนู|น้า|อา(?![ก-๙])'
            r'|ปู่|ย่า|พี่|น้อง|ผู้|สามารถ|ข้อมูล|ภรรยา|สามี|ลูก|ทหาร|แฟน|เจ้าของ|ตำรวจ|หญิง|ชาย|ผจก|ฝจก|จนท|รปภ|แม(?=จขร)|\[|\*)')
NAME_AFTER_KHUN = re.compile(r'(?<!ขอบ)(?<!บุญ)(?<!พระ)(คุณ|คณ(?=[ก-๙]{4}))([.\s]?)(?!' + NOT_NAME + r')([ก-๙A-Za-z]{2,30})')
NAME_END = ['รับทราบ', 'เข้าสนับสนุน', 'เข้า', 'ได้', 'แจ้ง', 'ผจก', 'ฝจก', 'ฝ่าย', 'แผนก', 'จาก', 'และ', 'ซึ่ง', 'ที่', 'ให้', 'ว่า',
            'เป็น', 'ประสาน', 'ทราบ', 'ช่าง', 'กับ', 'พร้อม', 'ผู้', 'ลงมา', 'ขึ้น', 'ยัง', 'ไม่', 'จึง', 'ส่ง', 'โทร', 'ติดต่อ', 'ดำเนิน', 'อยู่']
COMMON_WORDS = {'อาทิตย์', 'อรุณ', 'มงคล', 'สมบูรณ์', 'ประเสริฐ', 'เจริญ', 'ทอง', 'แก้ว', 'เพชร', 'สุวรรณ', 'ประสิทธิ์', 'พิทักษ์', 'สวัสดิ์',
                'อุดม', 'ไพบูลย์', 'นิรันดร์', 'อนันต์', 'จันทร์', 'อำนาจ', 'ปรีชา', 'เมตตา', 'สายฟ้า', 'วันชัย', 'สุนทร', 'กาญจนา', 'ปาริชาติ', 'วันใหม่'}
# Extra names to hide, stored only as short SHA-256 prefixes so the names themselves are not in this public file
EXTRA_NAME_HASHES = {
    '0ebd2965a8fd1489',
    '1f97230322049842',
    '4f8597870f374652',
    '516aced49f177b44',
    '77ba6a6023ef4b40',
    '80ef32a45cc4ad8f',
    '8f434e6b568fc78c',
    '92124d3d525c92b1',
    '9677033c034aad46',
    '97e2607181f3f2c8',
    'c36a293869154227',
    'c46d5a7d60826180',
    'eb37bb04ea33432b',
    'f55430124d053b2d',
    'f8044e521b3fe307',
    'fb44cef7d89db481',
}


def _split_name(tok):
    cut = len(tok)
    for w in NAME_END:
        i = tok.find(w, 2)
        if i != -1 and i < cut:
            cut = i
    return tok[:cut], tok[cut:]


def collect_names(texts):
    names = set()
    for t in texts:
        if isinstance(t, str):
            for m in NAME_AFTER_KHUN.finditer(t):
                names.add(_split_name(m.group(3))[0])
    extra = set()
    seen = set()
    for t in texts:
        if isinstance(t, str):
            for run in re.findall(r'[ก-๙\u200b]{4,}', t):
                for k in range(4, min(len(run), 14) + 1):
                    for part in (run[:k], run[-k:]):
                        if part in seen:
                            continue
                        seen.add(part)
                        if hashlib.sha256(part.encode()).hexdigest()[:16] in EXTRA_NAME_HASHES:
                            extra.add(part)
    lex = {n for n in names if len(n) >= 4 and n not in COMMON_WORDS} | extra
    if not lex:
        return None
    alt = '|'.join(re.escape(n) for n in sorted(lex, key=len, reverse=True))
    before = r'(?:(?<![ก-๙])|(?<=และ)|(?<=คุร)|(?<=ช่าง)|(?<=ผจก\.)|(?<=ฝจก\.)|(?<=จนท\.)|(?<=รปภ\.)|(?<=ธ\.)|(?<=พ\.ต\.ท\.))'
    after_role = r'(?:(?<=ช่าง)|(?<=ผจก\.)|(?<=ฝจก\.)|(?<=จนท\.)|(?<=รปภ\.))'
    pat = before + '(?:' + alt + r')(?![ก-๙])|' + after_role + '(?:' + alt + ')'
    if extra:
        # the extra names can be glued to the word before them
        pat += r'|(?<!อาจ)(?:' + '|'.join(re.escape(n) for n in sorted(extra, key=len, reverse=True)) + r')(?![ก-๙])'
    return re.compile(pat)


def mask_names(s, lex=None):
    def rep(m):
        name, rest = _split_name(m.group(3))
        return m.group(1) + NAME_MASK + rest
    s = NAME_AFTER_KHUN.sub(rep, s)
    s = ROLE_NUM.sub(lambda m: m.group(1) + (' ' + m.group(2) if m.group(2) else ''), s)
    if lex is not None:
        s = lex.sub(NAME_MASK, s)
    return s


# Other private details: full names after นาย/นาง, room and unit numbers, car plates, company names
ZW = '​'
TITLE_NAME = re.compile(r'(?<![ก-๙\d])(?<!\d )(นางสาว|นาย|นาง|น\.ส\.|เด็กชาย|เด็กหญิง|ด\.ช\.|ด\.ญ\.)\s?'
                        r'(?!จ้าง|หน้า|ช่าง|ชาง|ทหาร|ตำรวจ|กรัฐ|กฯ|ก |พยาบาล|ฯ|เจ้า|ดังกล่าว|ใน|เข้า|พร้อม|นอก|อำเภอ|แพทย์|ด่าน|ประกัน|ทุน|ท่า|อายุ|มี|ได้|ถูก|เป็น|และ|ที่)'
                        r'([ก-๙' + ZW + r']{2,30})'
                        r'(?:(\s)(?!อายุ|อดีต|ผลัด|บริษัท|บ\.|มี|เป็น|ขณะ|อธิบดี|ได้|ซึ่ง|และ|ที่|ตำแหน่ง|พนักงาน|ช่าง|หัวหน้า|หน\.|รปภ|จนท|แจ้ง|เข้า|ไม่|ยัง|จึง|ถูก|ล้ม|ลื่น|ประจำ|ผู้|เสีย|หมด|ชัก|ห้อง|ยูนิต|อาคาร|ชั้น|ทำ|ขับ|นำ|พร้อม|รอง|ผู้|โดย|กับ|ใน|จาก|อยู่|ถึง|ไป|มา|ว่า|เพื่อ|หรือ)'
                        r'([ก-๙' + ZW + r']{3,25})(?![ก-๙]))?')
ROOM = re.compile(r'((?:จขบ|จขร)\.?\s?เลขที่\s?|ห้อง\s?เลขที่\s?|ห้อง(?:เลขที่|ชุด)?\s?|ยูนิต\s?|บ้านเลขที่\s?|เลขที่ห้อง\s?)'
                  r'(?:[A-Za-z]{0,2}\d{0,2}[-–]?)?\d{1,5}(?:\s?/\s?\d{1,5})?(?:[A-Za-z](?![A-Za-z]))?')
UNIT = re.compile(r"((?:'|เลขที่|"
                  r'เลขที\s?่|เตือนที่|ไหม้ที่|ผู้เช่า|ผู้พักอาศัย|จขร\.?|จขบ\.?|เจ้าของร่วม|บ้าน|หอง|ห้องว|ข้างเคียง|ออกจาก|ต่างชาติ|\(แฟนกัน\)|\*\*\*|,|และ)\s?(?:ชาย|หญิง)?\s?)'
                  r'(?<![\d/])\d{1,4}/\d{1,5}(?![\d/])')
PLATE = re.compile(r'(?<!ลง)((?:ป้าย)?ทะเบียน(?:รถ(?:ยนต์)?)?\s?:?\s?)'
                   r'(?:\d{1,2}-\d{4}|\d?\s?[ก-ฮ]{0,3}\.?\s?[ก-ฮ]?\.?\s?(?:กทม\.?\s?)?-?\d{1,6})(?!\d)')
COMPANY = re.compile(r'(?i)(?<![A-Za-z])(?:LSS|LPC|LPP|LPN|G4S)(?![A-Za-z])'
                     r'|(?<!สวน)(?<!สน\.)(?<!แขวง)(?<!น้ำ)(?<!อาคาร)(?<!ถนน)(?<!ถ\.)(?<!แยก)(?<!เขต)ลุมพินี(?!\s?เซ็นเตอร์|\s?ทาวน์เวอร์)')


def mask_private(s):
    s = TITLE_NAME.sub(lambda m: m.group(1) + '***', s)
    s = ROOM.sub(lambda m: m.group(1) + '***', s)
    s = UNIT.sub(lambda m: m.group(1) + '***', s)
    s = UNIT.sub(lambda m: m.group(1) + '***', s)
    s = PLATE.sub(lambda m: m.group(1) + '***', s)
    s = COMPANY.sub('***', s)
    return s


def clean(s, lex=None):
    if not isinstance(s, str):
        return ''
    s = mask_private(mask_names(strip_phones(s), lex))
    s = s.replace('\\n', '\n').replace('\r\n', '\n').replace('\r', '\n')
    s = fix_text(s)
    s = re.sub(r'\n{3,}', '\n\n', s)
    return s.strip()


def dic(vals):
    items, index, out = [], {}, []
    for v in vals:
        if v not in index:
            index[v] = len(items)
            items.append(v)
        out.append(index[v])
    return items, out


def build(xlsx):
    if xlsx.lower().endswith('.csv'):
        df = pd.read_csv(xlsx, dtype=str, keep_default_na=False, encoding='utf-8-sig').replace('', None)
    else:
        df = pd.read_excel(xlsx, dtype=str)
    total = len(df)
    df = df.dropna(subset=['ระดับความรุนแรง', 'หมวดหลัก', 'รายละเอียดของเหตุการณ์'], how='all')
    junk = (df['หมวดหลัก'] == 'หมวดหลัก') | (df['ระดับความรุนแรง'] == 'รอยืนยันสถานะ')
    df = df[~junk]
    forecast = df['รายละเอียดของเหตุการณ์'].map(is_forecast)
    print(f'ตัดพยากรณ์อากาศออก {int(forecast.sum())} เคส')
    df = df[~forecast].reset_index(drop=True)

    unknown = set(df['ระดับความรุนแรง']) - set(SEV)
    if unknown:
        raise SystemExit(f'พบระดับความรุนแรงที่ไม่รู้จัก: {unknown}')

    cats, cat_idx = dic(df['หมวดหลัก'])
    subs, sub_idx = dic(df['หมวดรอง'].fillna(''))

    lex = collect_names(list(df['รายละเอียดของเหตุการณ์']) + list(df['แนวทาง และผลดำเนินการแก้ไข']))
    rows = []
    for k in range(len(df)):
        rows.append([
            SEV[df.loc[k, 'ระดับความรุนแรง']],
            cat_idx[k],
            sub_idx[k],
            0,  # place index 0 = no place (locations are not stored)
            1 if str(df.loc[k, 'สถานะดำเนินการ']).startswith('2') else 0,
            clean(df.loc[k, 'รายละเอียดของเหตุการณ์'], lex),
            clean(df.loc[k, 'แนวทาง และผลดำเนินการแก้ไข'], lex),
            '',  # no row-level location
        ])

    print(f'อ่านได้ {len(rows)} เคส (ตัดแถวว่างหรือแถวหัวตารางออก {total - len(rows)} แถว)')
    data = {'c': cats, 's': subs, 'p': [['ALL', '', '']], 'r': rows}
    raw = json.dumps(data, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    return gzip.compress(raw, 9)


def encrypt(data, code):
    """Encrypt the gzipped data with AES-GCM, key from the site code (PBKDF2-SHA256)."""
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    salt, iv = os.urandom(16), os.urandom(12)
    key = hashlib.pbkdf2_hmac('sha256', code.encode('utf-8'), salt, ITERATIONS, 32)
    return base64.b64encode(salt + iv + AESGCM(key).encrypt(iv, data, None)).decode('ascii')


def main():
    if len(sys.argv) != 4:
        print(__doc__)
        sys.exit(1)
    xlsx, template, out = sys.argv[1:]
    code = os.environ.get('SITE_CODE') or getpass.getpass('รหัสเปิดเว็บ: ')
    if not code:
        raise SystemExit('ต้องใส่รหัสเปิดเว็บ')
    blob = encrypt(build(xlsx), code)
    html = open(template, encoding='utf-8').read()
    m = BLOB.search(html)
    if not m:
        raise SystemExit('ไม่พบส่วนข้อมูลในไฟล์ index.html ที่ใช้เป็นต้นแบบ')
    html = html[:m.start(1)] + BLOB_OPEN + blob + html[m.end(2):]
    open(out, 'w', encoding='utf-8').write(html)
    print('เขียนไฟล์แล้ว:', out)


if __name__ == '__main__':
    main()
