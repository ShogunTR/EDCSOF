"""data/products.json -> EDCSOF_3D_Envanter.xlsx"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = json.load(open(os.path.join(root, 'data', 'products.json')))
out = os.path.join(root, 'EDCSOF_3D_Envanter.xlsx')
HF = Font(name='Arial', bold=True, color='FFFFFF'); HFILL = PatternFill('solid', start_color='1F221C')
BF = Font(name='Arial'); IN = Font(name='Arial', color='0000FF'); thin = Side(style='thin', color='C9CCC4')
BR = Border(top=thin, bottom=thin, left=thin, right=thin); YEL = PatternFill('solid', start_color='FFF6D6')
wb = Workbook(); ws = wb.active; ws.title = '3D Envanter'
cols = [('Kod',16),('Ürün adı',40),('Kategori',22),('Durum',16),('Stok adedi',11),('Standart polimer fiyatı (TL)',16),('Karbon fiber fiyatı (TL)',16),
        ('Tek fiyat / son ilan fiyatı (TL)',14),('5+ adet birim fiyat (TL)',14),('10+ adet birim fiyat (TL)',14),('Renk seçenekleri',22),('Fotoğraf',22),('Video',8),('Instagram linki',46),('Not',40),('Adet indirimi',13)]
for i,(c,w) in enumerate(cols,1):
    x = ws.cell(row=1, column=i, value=c); x.font = HF; x.fill = HFILL; x.alignment = Alignment(wrap_text=True, vertical='center'); x.border = BR
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[1].height = 34
for r,p in enumerate(D['urunler'],2):
    vals = [p['id'], p['ad'], D['kategoriler'][p['kategori']], p['durum'], None, p['fiyat']['standart'], p['fiyat']['karbon'], p['fiyat']['ilan'], None, None, None,
            'Instagram görseli var' if p['gorseller'] else 'EKSİK, çekilecek', 'Var' if p['video'] else '', p['instagram'][0] if p['instagram'] else '', '', {True:'Var',False:'Yok'}.get(p['fiyat'].get('adet_indirimi'))]
    for c,v in enumerate(vals,1):
        x = ws.cell(row=r, column=c, value=v); x.font = BF; x.border = BR; x.alignment = Alignment(vertical='top', wrap_text=c in (2,15))
        if c in (5,6,7,9,10,11,16): x.fill = YEL; x.font = IN
        if c in (6,7,8,9,10): x.number_format = '#,##0" TL";-#,##0" TL";"-"'
        if c == 14 and v: x.hyperlink = v; x.font = Font(name='Arial', color='0563C1', underline='single')
        if c == 12 and not p['gorseller']: x.font = Font(name='Arial', bold=True, color='C00000')
n = len(D['urunler']) + 1
dv = DataValidation(type='list', formula1='"Stokta,Siparişe üretim,Ön sipariş,İlk parti,Sınırlı,Prototip,Tükendi,Yeni tasarım,Üretilmiyor"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f'D2:D{n}')
ws.freeze_panes = 'C2'; ws.auto_filter.ref = f'A1:{get_column_letter(len(cols))}{n}'
t = n + 2
ws.cell(row=t, column=2, value='Toplam ürün').font = Font(name='Arial', bold=True)
ws.cell(row=t, column=3, value=f'=COUNTA(A2:A{n})').font = BF
ws.cell(row=t+1, column=2, value='Toplam stok adedi').font = Font(name='Arial', bold=True)
ws.cell(row=t+1, column=3, value=f'=SUM(E2:E{n})').font = BF
ws.cell(row=t+2, column=2, value='Fotoğrafı eksik ürün').font = Font(name='Arial', bold=True)
ws.cell(row=t+2, column=3, value=f'=COUNTIF(L2:L{n},"EKSİK*")').font = BF
ws.cell(row=t+3, column=2, value='Fiyatı girilmemiş ürün').font = Font(name='Arial', bold=True)
ws.cell(row=t+3, column=3, value=f'=SUMPRODUCT((F2:F{n}="")*(G2:G{n}=""))').font = BF

ws2 = wb.create_sheet('Kontrol edilecek')
rows = [('Konu','Instagram linki','Neden listede değil'),
 ('Kurt Dişi (Cold Steel polimer av ucu + karbon katkılı sap ve kılıf)','https://www.instagram.com/reel/DgMkb3bI4ZG/','Keskin bıçak; "gerçek bıçaklar kapsam dışı" dediğiniz için siteye koymadım. Sap/kılıf 3D ise ekleyebiliriz.'),
 ('"Dönüşüm kiti" gönderisi','','Gönderide ürün adı ve detay yok. Ne olduğunu söylerseniz ekleriz.'),
 ('EDC ürünleri videosu (birden çok ürün)','https://www.instagram.com/reel/DdGaO82IrIl/','Videodaki ürünlerin isimleri yok; tek tek isim vermemiz gerekiyor.'),
 ('Karbon görünümlü yüzey (Ar-Ge duyurusu)','https://www.instagram.com/reel/DcTx38aoIRF/','Ürün değil, karbon fiber seçeneğinin görünümü. Malzeme bölümünde anlatıldı.'),
 ('Fiyat güncellemesi: 1 Ocak 2027 itibarıyla atölye ürünlerinde %35 artış','https://www.instagram.com/reel/DhKcQQioqSm/','Sitedeki "Son ilan fiyatı" değerleri bu artıştan önceki fiyatlar; yeni fiyatları bu sayfaya girin.'),
]
widths = [52, 46, 70]
for r,row in enumerate(rows,1):
    for c,v in enumerate(row,1):
        x = ws2.cell(row=r, column=c, value=v); x.border = BR; x.alignment = Alignment(wrap_text=True, vertical='top')
        x.font = HF if r == 1 else BF
        if r == 1: x.fill = HFILL
        if c == 2 and v and r > 1: x.hyperlink = v; x.font = Font(name='Arial', color='0563C1', underline='single')
for i,w in enumerate(widths,1): ws2.column_dimensions[get_column_letter(i)].width = w

ws3 = wb.create_sheet('Nasıl kullanılır')
notes = ['Bu dosya @edcsof Instagram gönderilerinden (26.12.2026 itibarıyla 234 gönderi) derlenen 3D üretim ürünlerin listesidir.',
 'Optik, multitool, fener, gerçek bıçak, çanta ve kemer gibi bayi ürünleri kapsam dışı bırakıldı.',
 'Sarı hücreler sizin dolduracağınız alanlar: stok adedi, standart ve karbon fiyatı, 5+ ve 10+ adet fiyatları, renkler.',
 'Mavi yazı = elle girilen değer. "Son ilan fiyatı" Instagram gönderisinde yazan fiyattır (2026).',
 'Fotoğraf sütununda "EKSİK" yazan ürünlerin Instagram görseli indirilemedi; çekeceğiniz fotoğraflarla tamamlanacak.',
 'Fiyatları doldurup bu dosyayı gönderdiğinizde site otomatik güncellenecek (tools/excel_to_json.py).']
ws3.column_dimensions['A'].width = 110
for i,t in enumerate(notes,1):
    x = ws3.cell(row=i, column=1, value=t); x.font = BF; x.alignment = Alignment(wrap_text=True)
wb.save(out); print(out)
