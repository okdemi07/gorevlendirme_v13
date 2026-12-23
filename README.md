# Görevlendirme v14.12 — HTTPS Web Yayım Paketi

Bu paket, `Gorevlendirme-v14_12.html` dosyasını HTTPS üzerinden güvenli ve hızlı yayımlamak için hazırlanmıştır.

## Paket İçeriği
- `index.html` — Ana uygulama (harici CSS/JS modüllerine bağlı, PWA meta etiketli)
- `assets/styles.css` — Ayrıştırılmış üretim stilleri
- `assets/app.js` — Ayrıştırılmış uygulama mantığı
- `assets/icon.svg` — Uygulama ikonu
- `manifest.json` — PWA manifest dosyası
- `sw.js` — Çevrimdışı önbellekleme için Service Worker (yalnızca aynı origin GET istekleri)
- `nginx.conf.example` — Örnek HTTPS Nginx yapılandırması
- `.htaccess` — Apache güvenlik ve önbellek başlıkları

## Dikkat Edilmesi Gerekenler
1. **HTTPS Zorunluluğu:** Service Worker ve PWA özellikleri yalnızca HTTPS (veya `localhost`) üzerinde çalışır.
2. **Firebase / Bulut Senkronizasyonu:** Uygulama içindeki **Senkron & Yedek** ekranında Firebase Realtime Database kurallarını üretimde açık bırakmayın; test sonrası erişimi kısıtlayın.
3. **Önbellek Güncelleme:** Yeni sürüm yüklediğinizde `sw.js` içindeki `CACHE_NAME` değerini artırın.
4. **Sunucu Kök Dizini:** Zip içindeki dosyaları doğrudan web kök dizinine (`public_html` veya `/var/www/gorevlendirme`) açın.
