"""products_src.py + img/ -> data/products.json"""
import json, os, sys
sys.path.insert(0, os.path.dirname(__file__))
from products_src import P, CATS, EXTRA
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
posts = json.load(open(os.path.join(root, 'tools', 'posts.json')))
out = []
for pid, cat, name, idx, status, price, desc, feats in P:
    ps = [posts[i] for i in idx]
    ex = dict(EXTRA.get(pid, {}))
    imgs = [f"img/{p['sc']}.jpg" for p in ps if os.path.exists(os.path.join(root, 'img', p['sc'] + '.jpg'))] + ex.pop('ek_gorsel', [])
    imgs = ex.pop('ek_gorsel_once', []) + imgs
    if ex.pop('ig_gorsel_yok', False): imgs = [i for i in imgs if not any(i == f"img/{q['sc']}.jpg" for q in ps)]
    links = [("https://www.instagram.com/" + ("reel" if p['type'] == 'R' else "p") + f"/{p['sc']}/") for p in ps]
    out.append({
        "id": pid, "kategori": cat, "ad": name, "durum": status,
        "aciklama": desc, "ozellikler": feats,
        "gorseller": imgs, "instagram": links,
        "video": ex.pop('yerel_video', []) + [l for l, p in zip(links, ps) if p['type'] == 'R'],
        "fiyat": {"standart": None, "karbon": None, "ilan": price},
        **ex,
    })
os.makedirs(os.path.join(root, 'data'), exist_ok=True)
json.dump({"kategoriler": CATS, "urunler": out}, open(os.path.join(root, 'data', 'products.json'), 'w'), ensure_ascii=False, indent=1)
print(len(out), "ürün;", sum(1 for o in out if not o['gorseller']), "görselsiz")
