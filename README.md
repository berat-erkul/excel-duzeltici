# Excel Düzeltici

Canlı uygulama: https://excel-duzeltici.vercel.app

Temiz bir şablon `.xlsx` dosyasının biçimini (logo, yazı tipleri, renkler, genişlikler, toplam satırı) koruyarak bozuk/dağınık bir `.xlsx` dosyasındaki verileri bu şablona aktaran, şablondan kural önerileri sunan, örnek dosyalarla tek tıkla denenebilen ve tüm değişiklikleri `Değişiklikler` sayfasında raporlayan araç.

## Gizlilik

Tüm dosya okuma, kural uygulama ve Excel üretme işlemleri tamamen tarayıcınızda gerçekleşir. `vercel.json` içindeki İçerik Güvenliği Politikası (`Content-Security-Policy: ... connect-src 'self' ...`), tarayıcının başka sunuculara herhangi bir ağ isteği göndermesini engeller. Yalnızca seçilen kural ayarları (dosya içeriği değil) tarayıcının `localStorage` alanında saklanır.

## Teknoloji Yığını

React, TypeScript, Vite, ExcelJS, Vitest, Vercel.

## Yerel Çalıştırma ve Test

```bash
npm install
npm run dev
```

Tip kontrolü, testler ve üretim derlemesi için:

```bash
npm run check
```

## Bilinen Sınırlar

- Yalnızca `.xlsx` dosyaları desteklenir (`.xls` ve `.csv` kapsam dışıdır); en fazla 20 MB dosya yüklenebilir.
- Formül hücreleri yeniden hesaplanmaz; yalnızca önbelleğe alınmış (cached) değerler okunur ve üzerlerinde kural çalıştırılmaz.
- Şablonun alt bilgi/toplam satırında görsel bulunuyorsa ve yeni veriler mevcut örnek satır alanına sığmıyorsa, kesilmiş dosya üretilmemesi için dışa aktarma hata vererek durur.
- Önizleme tablosu ilk 50 satırı gösterir; indirilen `.xlsx` dosyası tüm satırları içerir.
