# -*- coding: utf-8 -*-
"""ค่าคงที่ของรายงาน (แก้ได้ที่นี่ หรือสร้างไฟล์ config.json ไว้ข้าง build_report.py เพื่อ override)"""
import json, os

TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
             'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม']
TH_ABBR = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.']

CONFIG = {
    'font': 'TH Sarabun New',
    'company': 'บริษัท เอเอ็มอาร์ เอเชีย จำกัด (มหาชน)',
    'client': 'สำนักการระบายน้ำ กรุงเทพมหานคร',
    'contract_no': 'กสน.สนน. 5/2568',
    'contract_date': '27 ธันวาคม 2567',
    'header_title': 'สรุปรายงานผลการปฏิบัติงานบำรุงซ่อมแซม',
    'main_title': 'รายงานสรุปผลการปฏิบัติงานบำรุงรักษาศูนย์ควบคุมระบบป้องกันน้ำท่วม กรุงเทพมหานคร',
    'toc_main_title': 'สรุปรายงานผลการปฏิบัติงานบำรุงรักษาศูนย์ควบคุมระบบป้องกันน้ำท่วม กรุงเทพมหานคร',
    # ไฟล์ตัวอักษรไทยสำหรับเขียนเลขหน้าทับ (ใช้เฉพาะกรณีเลขหน้าในไฟล์รูปไม่ตรง) และกราฟ
    'font_files': [
        r'C:\Windows\Fonts\THSarabunNew.ttf', r'C:\Windows\Fonts\THSarabun.ttf',
        '/usr/share/fonts/truetype/thai/THSarabunNew.ttf',
        '/usr/share/fonts/opentype/tlwg/Loma.otf',
    ],
    'certificate_text': (
        'บริษัทฯ ได้ชำระค่าใช้บริการส่งข้อมูล (ค่าบริการ GPRS และค่าวงจรเช่าและค่าบริการเครือข่ายอินเตอร์เน็ต) '
        'ซึ่งเป็นค่าบริการรายเดือนที่ผู้ให้บริการจาการเรียกเก็บจากการรับส่งข้อมูลของระบบต่างๆ '
        'ของศูนย์ควบคุมระบบป้องกันน้ำท่วมกรุงเทพมหานคร ตามกำหนด โดยระบบต่างๆสามารถทำงานได้ปกติ'),
}

# ระบบงานตามลำดับในรายงาน (ตารางที่ 1-7 / ผนวก ก.)
#   key      : ชื่อย่อ (ใช้จับคู่ชื่อไฟล์ Excel และไฟล์ PDF รูปภาพ)
#   chart    : ชื่อที่ใช้ในกราฟที่ 1
#   cover    : ข้อความหน้าปกของแต่ละระบบ
#   table    : หัวข้อตารางที่ N ในเนื้อหารายงาน
SYSTEMS = [
    dict(key='water', xlsx='Water', chart='Water level', cover='ระบบตรวจวัดระดับน้ำ',
         table='ระบบตรวจวัดระดับน้ำในคลอง', toc='ระบบตรวจวัดระดับน้ำ', header_row_hint=5),
    dict(key='rain', xlsx='Rain', chart='Rain gauge', cover='ระบบตรวจวัดปริมาณน้ำฝน',
         table='ระบบตรวจวัดปริมานน้ำฝน', toc='ระบบตรวจวัดปริมาณน้ำฝน'),
    dict(key='flood', xlsx='Flood', chart='Flood level', cover='ระบบตรวจวัดระดับน้ำท่วมถนน',
         table='ระบบตรวจวัดระดับน้ำท่วมถนน', toc='ระบบตรวจวัดระดับน้ำท่วมถนน'),
    dict(key='flow', xlsx='Flow', chart='Flow rate', cover='ระบบตรวจวัดอัตราการไหล',
         table='ระบบตรวจวัดอัตราการไหลของน้ำในแม่น้ำเจ้าพระยาและในคลองสายหลัก', toc='ระบบตรวจวัดอัตราการไหล'),
    dict(key='tunnel', xlsx='Tunnel', chart='Tunnel', cover='ระบบตรวจวัดน้ำท่วมอุโมงค์ทางลอด',
         table='ระบบตรวจวัดน้ำท่วมอุโมงค์ทางลอด', toc='ระบบตรวจวัดน้ำท่วมอุโมงค์ทางลอด'),
    dict(key='pump', xlsx='Pump', chart='Pump control', cover='ระบบตรวจวัดระดับน้ำและควบคุมเครื่องสูบน้ำ',
         table='ระบบตรวจวัดระดับน้ำและควบคุมเครื่องสูบน้ำ', toc='ระบบตรวจวัดระดับน้ำและควบคุมเครื่องสูบน้ำ'),
]
NETWORK = dict(key='network', xlsx='Network', chart='Network',
               table='ระบบเชื่อมโยงเครือข่าย ระบบ Generator และ Compertor')

# หมวดปัญหาในกราฟ CM (ลำดับตามรายงานเดิม)
CAT_STD = ['Controll', 'Sensor', 'Comm', 'Network', 'Power', 'Structur', 'Software', 'Other']
CAT_CCTV = ['Controll', 'Sensor', 'Comm', 'Network', 'Power', 'Structur', 'Software', 'CCTV', 'Other']
CAT_CENTER = ['Air', 'Server', 'Software', 'Generator', 'Network', 'Lighting', 'Printer', 'Telephon', 'Other']
CM_SYSTEMS = [  # key, ชื่อในกราฟที่ 2, ชื่อหัวกราฟย่อย, หมวด
    ('water', 'Water level', 'water System', CAT_STD),
    ('rain', 'Rain gauge', 'rain System', CAT_STD),
    ('flood', 'Flood level', 'flood System', CAT_STD),
    ('flow', 'Flow rate', 'flow System', CAT_STD),
    ('tunnel', 'Tunnel', 'tunnel System', CAT_CCTV),
    ('pump', 'Pump control', 'Control Pump', CAT_CCTV),
    ('center', 'Center', 'Center', CAT_CENTER),
]
CM_CAPTIONS = {  # คำบรรยายใต้กราฟที่ 3-9
    'water': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดระดับน้ำ แยกตามประเภทของปัญหา',
    'rain': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดปริมาณน้ำฝน แยกตามประเภทของปัญหา',
    'flood': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดระดับน้ำท่วมถนน แยกตามประเภทของปัญหา',
    'flow': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดอัตราการไหลของน้ำ แยกตามประเภทของปัญหา',
    'tunnel': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดน้ำท่วมภายในอุโมงค์ทางลอด แยกตามประเภทของปัญหา',
    'pump': 'แสดงจำนวนขัดข้องของ ระบบตรวจวัดระดับน้ำและควบคุมเครื่องสูบน้ำ',
    'center': 'แสดงจำนวนขัดข้องของ ระบบภายในศูนย์ป้องกันน้ำท่วม แยกตามประเภทของปัญหา',
}


def load_config(base_dir):
    p = os.path.join(base_dir, 'config.json')
    if os.path.exists(p):
        with open(p, encoding='utf-8') as f:
            CONFIG.update(json.load(f))
    return CONFIG
