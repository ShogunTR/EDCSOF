"""1 Ocak 2027 %35 zam (Şef, 31.12.2026). Tek seferlik: data/ayarlar.json'da "zam_2027_35" varsa çalışmaz.
Kullanım: python3 tools/zam35.py <xlsx> [--kademe-zamli]"""
import sys, re, json, shutil, datetime, openpyxl
X = sys.argv[1]
A = 'data/ayarlar.json'; S = json.load(open(A, encoding='utf-8'))
if S.get('zam_2027_35'): sys.exit('ZATEN UYGULANDI: ' + S['zam_2027_35'])
HARIC = {'kasa-sabitleme', 'g17-dummy-sarjor'}  # Şef 31.12.2026: zam uygulanmaz
KADEME = '--kademe-zamli' in sys.argv  # kademe zamlı fiyata göre mi (varsayılan: zam öncesi fiyata göre)
def z(v):
    # Şef 31.12.2026: <500 -> 50'nin, 500-1000 -> 100'ün, 1000+ -> 150'nin katına AŞAĞI yuvarla
    v = float(v); x = v * 1.35; b = x if KADEME else v
    adim = 50 if b < 500 else 100 if b < 1000 else 150
    return int(x // adim) * adim
shutil.copy(X, X.replace('.xlsx', '_zam_oncesi_20261231.xlsx'))
wb = openpyxl.load_workbook(X); ws = wb['3D Envanter']; log = []
for r in range(2, ws.max_row + 1):
    kod = ws.cell(r, 1).value
    if not kod or kod in HARIC: continue
    for c in (6, 7, 8):
        v = ws.cell(r, c).value
        if isinstance(v, (int, float)): ws.cell(r, c).value = z(v); log.append(f'{kod} {c}: {v}->{z(v)}')
    for c in (17, 19):  # Özel adet fiyatı "2: 500/750", Versiyonlar "Vidalı=1750"
        v = ws.cell(r, c).value
        if isinstance(v, str) and v.strip():
            n = re.sub(r'=\s*(\d+(?:\.\d+)?)', lambda m: '=' + str(z(m.group(1))), v) if c == 19 else \
                re.sub(r'(\d+):\s*([^;]+)', lambda m: m.group(1) + ': ' + '/'.join(p if p.strip() in ('-', '') else str(z(p)) for p in m.group(2).split('/')), v)
            ws.cell(r, c).value = n; log.append(f'{kod} {c}: {v} -> {n}')
wb.save(X)
# Dry fire şarjör özellik metnindeki adet fiyatları
q = {1: z(950), 2: z(875), 3: z(700)}
P = 'tools/products_src.py'; src = open(P, encoding='utf-8').read()
old = "1 adet 950 TL · 2 adet 1.750 TL · 3 adet 2.100 TL"
fmt = lambda n: f'{n:,}'.replace(',', '.')
if old in src:
    log.append(f'dryfire metni {src.count(old)} yerde')
    src = src.replace(old, f"1 adet {fmt(q[1])} TL · 2 adet {fmt(2*q[2])} TL · 3 adet {fmt(3*q[3])} TL"); open(P, 'w', encoding='utf-8').write(src); log.append('dryfire metni güncellendi')
else: log.append('UYARI: dryfire metni bulunamadı')
S['zam_2027_35'] = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None).isoformat(timespec='minutes') + 'Z, yuvarlama ' + ('zamli' if KADEME else 'eski') + ' fiyat kademesi'
json.dump(S, open(A, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print('\n'.join(log))
