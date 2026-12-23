# Sınav verileri

Excel dosyalarını `data/okul/bolum/ders/*.xlsx` yapısında ekleyin. Dönüştürücü, ilk dolu çalışma sayfasındaki başlıkları bulur ve sütun eşleşmelerini çalışırken konsola yazar.

Yerelde üretmek için Python 3 ile:

```bash
python scripts/build_data.py --root data
```

JSON dosyaları `dist/courses/okul/bolum/ders.json`, manifest ise `dist/manifest.json` altında oluşturulur. Manifest sürümü ilk üretimde `1` olur; Excel veya üretilen içerik değişmedikçe artmaz. `scripts/build_data.py` içindeki `CONFIG` nesnesinden başlık eş anlamlılarını, GitHub kullanıcı/depo adını ve varsayılan girdi klasörünü değiştirebilirsiniz.

GitHub Actions iş akışı, `main` dalına `data/` altındaki bir `.xlsx` dosyası gönderildiğinde JSON ve manifest'i üretip değişiklikleri depoya geri gönderir. Üretilen dosyalar herkese açık GitHub Raw URL'lerinden APK tarafından alınabilir.

Beklenen sütunlar arasında `Soru`, `Doğru Cevap` ve `Yanlış Cevap 1–4` bulunur. Seçenek hücrelerindeki `A)`, `B)` gibi etiketler kullanılarak seçenekler A–E sırasına dizilir; `answer` doğru seçeneğin harfidir. Eksik/belirsiz kayıtlar uyarıyla atlanır.
