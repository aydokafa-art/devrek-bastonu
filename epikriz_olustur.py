from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

# --- SAYFA DÜZENİ ---
section = doc.sections[0]
section.page_width  = Cm(21)
section.page_height = Cm(29.7)
section.top_margin    = Cm(2.5)
section.bottom_margin = Cm(2.5)
section.left_margin   = Cm(2.5)
section.right_margin  = Cm(2.5)

# Varsayılan font
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)
style.paragraph_format.space_after = Pt(0)
style.paragraph_format.space_before = Pt(0)
style.paragraph_format.line_spacing = Pt(18)

def add_centered(text, bold=False, size=12, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    return p

def add_heading(text, size=12, space_before=12, space_after=4):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    run = p.add_run(text)
    run.bold = True
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    return p

def add_body(text, indent=False, space_before=2, space_after=2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    if indent:
        p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    return p

def add_bullet(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    p.paragraph_format.left_indent  = Cm(0.5)
    run = p.add_run(f'• {text}')
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    return p

def add_field(label, value):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    r1 = p.add_run(f'{label}: ')
    r1.bold = True
    r1.font.name = 'Times New Roman'
    r1.font.size = Pt(12)
    r2 = p.add_run(value)
    r2.font.name = 'Times New Roman'
    r2.font.size = Pt(12)

def add_horizontal_line():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

# ===================== KAPAK SAYFASI =====================
for _ in range(3):
    doc.add_paragraph()

add_centered('YAKIN DOĞU ÜNİVERSİTESİ', bold=True, size=14)
add_centered('VETERİNER HEKİMLİĞİ FAKÜLTESİ', bold=True, size=14)
add_centered('2025–2026 EĞİTİM ÖĞRETİM YILI', bold=False, size=13)
add_centered('İÇ HASTALIKLARI ANABİLİM DALI', bold=False, size=13)
add_centered('PET İNTERN MODÜLÜ', bold=False, size=13)

for _ in range(2):
    doc.add_paragraph()

add_centered('EPİKRİZ RAPORLARI', bold=True, size=16, space_before=10, space_after=10)

for _ in range(2):
    doc.add_paragraph()

add_centered('ZEYNEP SU GÜVENÇ', bold=True, size=13)
add_centered('20211869', bold=False, size=13)

# Sayfa sonu (kapak bitti)
doc.add_page_break()

# ===================== VAKA 1 =====================
add_centered('EPİKRİZ RAPORU – VAKA 1', bold=True, size=14, space_after=10)
add_horizontal_line()

add_heading('HASTA BİLGİLERİ')
add_field('Hasta Adı', 'Yumak')
add_field('Tür', 'Köpek')
add_field('Cins', 'Maltese')
add_field('Yaş', '9 yaş')
add_field('Kilo', '9 kilogram')
add_field('Cinsiyet', 'Erkek / Kısır')
add_field('Hasta Sahibi', 'Aynur Gökbörü')
add_field('Başvuru Tarihi', '25.04.2026')

add_heading('ANAMNEZ')
add_body(
    'Hasta sahibi halsizlik ve iştahsızlık şikayetiyle başka bir kliniğe başvurmuş; '
    'şikayetlerin enfeksiyon kaynaklı olduğu söylenilerek antibiyotik tedavisine başlanmıştır. '
    'İlk tedavinin ardından köpüklü kusmalar başlamış, ertesi günü hasta sahibi kliniğimize başvurmuştur. '
    'Günlük diyetinde kuru mama yanı sıra bolibeef ve haşlanmış kemikli tavuk verildiği öğrenilmiştir.'
)

add_heading('KLİNİK MUAYENE BULGULARI')
add_body(
    'Solunum sayısı ve kalp atım hızı normal sınırlardaydı. Mukozalar hafif solgundu. '
    'Hasta hipotermikti; vücut ısısı 36,4 °C olarak ölçüldü. Abdominal palpasyonda ağrı saptandı. '
    'Kanlı ve safralı kusma gözlemlendi. İştahsızlık devam etmekteydi. '
    'Kliniğe ilk başvuruda açık kahverenginde ve sulu dışkı mevcutken ilerleyen günlerde dışkı kanlı ve sıvı forma dönüştü.'
)

add_heading('TANIYA YÖNELİK TETKİKLER')
add_body(
    'Hemogram ve biyokimya testleri istendi. Radyografik görüntülemede karaciğer sınırlarında detay kaybı '
    'dışında anormal bulgu saptanmadı. Ultrasonografik görüntülemede de karaciğer sınırları net olarak izlenemedi.'
)

add_heading('UYGULANAN TEDAVİ')
tedaviler_1 = [
    '1,1 ml Hepagen – 2 günde 1, 10 ml\'ye dilüe edilerek iv',
    '1,1 ml Killoxacin sc (Sabah)',
    '80 ml/s izotonik iv – 8 saat boyunca agresif sıvı tedavisi',
    '3 ml Novosef iv (Sabah – Akşam)',
    '2,8 ml Zygosis iv (Sabah – Akşam)',
    '0,8 ml Tramadol iv (Sabah – Akşam)',
    '0,9 ml Nastifran iv (Sabah – Öğlen – Akşam)',
    '1,8 ml Tranexamic asit iv (Gastrointestinal hemoraji durumunda)',
]
for t in tedaviler_1:
    add_bullet(t)

add_heading('TANI')
add_bullet('Akut Hemorajik Pankreatit')
add_bullet('Hepatik Lipidozis')

add_heading('PROGNOZ')
add_body(
    'Pankreas fonksiyon testlerinde saptanan yüksek değerler ve akut hemorajik pankreatit tablosu nedeniyle '
    'prognoz kötü seyretmiştir. Tedavinin 6. gününün akşamında hasta ex olmuştur.'
)

# ===================== VAKA 2 =====================
doc.add_page_break()

add_centered('EPİKRİZ RAPORU – VAKA 2', bold=True, size=14, space_after=10)
add_horizontal_line()

add_heading('HASTA BİLGİLERİ')
add_field('Hasta Adı', 'Mocha')
add_field('Tür', 'Köpek')
add_field('Cins', 'Bilinmiyor')
add_field('Yaş', 'Bilinmiyor')
add_field('Kilo', '5,6 kilogram')
add_field('Cinsiyet', 'Erkek')
add_field('Hasta Sahibi', 'Altın Patiler')
add_field('Başvuru Tarihi', '15.03.2026')

add_heading('ANAMNEZ')
add_body('Yüzü şiş ve kanar vaziyette bulunduktan sonra kliniğimize getirildi.')

add_heading('KLİNİK MUAYENE BULGULARI')
add_body(
    'Yüz ve boyun bölgesindeki 3 noktada kanaması durdurulamayan ısırık yaraları tespit edildi. '
    'Boyun altı ve ısırılan bölgede hematom oluşumu gözlemlendi. Mukozalar hiperemikti. '
    'İştah yoktu. Vücut sıcaklığı 37,8 °C, solunum sayısı 44/dk olarak ölçüldü.'
)

add_heading('TANIYA YÖNELİK TETKİKLER')
add_body('Hemogram testi uygulandı.')

add_heading('UYGULANAN TEDAVİ')
add_body(
    'Alerjik reaksiyon riskine karşı yılan antivenomu 0,2 ml dozda sc uygulanmış; '
    'gerekli kontrollerin ardından kalan doz 100 ml izotonik içerisinde iv olarak verilmiştir.'
)
tedaviler_2 = [
    '0,5 ml Devamed sc (Sabah)',
    '1,5 ml Zygosis iv (Sabah – Akşam)',
    '1,5 ml Novosef iv (Sabah – Akşam)',
    '0,25 ml Avil iv (Sabah)',
    '12 ml Metronidazol iv (Sabah – Akşam)',
    '0,6 ml Killoxacin sc (Sabah)',
    '1,2 ml Furosemid iv (Sabah – Akşam)',
]
for t in tedaviler_2:
    add_bullet(t)
add_body(
    'Boyun altındaki hematomlu bölgeye aloevera jel ve Hirudoid pomad sürülerek soğuk uygulama yapıldı.',
    space_before=6
)

add_heading('TANI')
add_bullet('Yılan Isırığı')

add_heading('PROGNOZ')
add_body(
    'Boyun ve yüz çevresinde gelişen ileri derecede ödem nedeniyle prognoz kötü seyretti. '
    '17.03.2026 tarihinde hasta ex olmuştur.'
)

# ===================== KAYDET =====================
out = '/home/user/devrek-bastonu/dahiliye_epikriz_duzenlenmis.docx'
doc.save(out)
print('Dosya kaydedildi:', out)
