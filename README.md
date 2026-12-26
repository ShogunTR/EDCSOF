# EDC SOF ürün kataloğu

EDC SOF atölyesinin 3D üretim ürünleri için geçici katalog sitesi: https://shoguntr.github.io/EDCSOF/

- `index.html`: site (tek sayfa, framework yok)
- `data/products.json`: ürünler (ad, açıklama, görseller, Instagram linkleri, fiyat)
- `data/ayarlar.json`: WhatsApp numarası, fiyat kademeleri, hammadde açıklamaları
- `img/`: ürün görselleri (şimdilik Instagram'dan; yeni fotoğraflar `img/<urun-kodu>-1.jpg` gibi eklenecek)
- `EDCSOF_3D_Envanter.xlsx`: 3D envanter (stok, fiyat, eksik fotoğraf takibi)

## Güncelleme
- Ürün ekle/düzelt: `tools/products_src.py`, sonra `python tools/build_products.py`
- Excel'deki fiyat ve durumları siteye aktar: `python tools/excel_to_json.py`
- Excel'i yeniden üret: `python tools/make_inventory.py`
