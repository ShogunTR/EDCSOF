"""EDCSOF_3D_Envanter.xlsx (fiyat/durum) -> data/products.json güncellemesi.
Kullanım: python tools/excel_to_json.py [EDCSOF_3D_Envanter.xlsx]"""
import json, os, sys
from openpyxl import load_workbook
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
xl = sys.argv[1] if len(sys.argv) > 1 else os.path.join(root, 'EDCSOF_3D_Envanter.xlsx')
pj = os.path.join(root, 'data', 'products.json')
D = json.load(open(pj)); by = {p['id']: p for p in D['urunler']}
ws = load_workbook(xl, data_only=True)['3D Envanter']
hdr = [c.value for c in ws[1]]; col = {h: i for i, h in enumerate(hdr)}
num = lambda v: float(v) if isinstance(v, (int, float)) else None
n = 0
for row in ws.iter_rows(min_row=2, values_only=True):
    p = by.get(row[0])
    if not p: continue
    p['durum'] = row[col['Durum']] or p['durum']
    p['ad'] = row[col['Ürün adı']] or p['ad']
    p['fiyat']['standart'] = num(row[col['Standart polimer fiyatı (TL)']])
    p['fiyat']['karbon'] = num(row[col['Karbon fiber fiyatı (TL)']])
    p['fiyat']['ilan'] = num(row[col['Son ilan fiyatı (TL)']])
    ind = row[col['Adet indirimi']] if 'Adet indirimi' in col else None
    p['fiyat']['adet_indirimi'] = {'Var': True, 'Yok': False}.get(ind)
    n += 1
json.dump(D, open(pj, 'w'), ensure_ascii=False, indent=1); print(n, 'ürün güncellendi')
