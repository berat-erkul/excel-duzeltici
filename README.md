# Excel Düzeltici

Excel Düzeltici, kullanıcıların yüklediği temiz bir şablon `.xlsx` dosyasının biçimini koruyarak bozuk/dağınık bir `.xlsx` dosyasındaki verileri bu şablona aktaran ve yapılan tüm değişiklikleri `Değişiklikler` sayfasında raporlayan tarayıcı tabanlı bir araçtır. Tüm işlemler cihazda (tarayıcıda) gerçekleşir; dosya verileri hiçbir sunucuya gönderilmez.

## Çalıştırma

```bash
npm install
npm run dev
```

Üretim derlemesi, tip kontrolü ve testler için:

```bash
npm run check
```

Örnek test dosyalarını (`fixtures/template.xlsx` ve `fixtures/messy.xlsx`) yeniden oluşturmak için:

```bash
npm run fixtures
```

## Bilinen Sınırlar

- Yalnızca `.xlsx` dosyaları desteklenir (`.xls` ve `.csv` kapsam dışıdır), dosya boyutu sınırı 20 MB'dir.
- Formül hücreleri yeniden hesaplanmaz; yalnızca önbelleğe alınmış (cached) değerler okunur ve üzerlerinde kural çalıştırılmaz.
- Şablonun alt bilgi/toplam satırlarında görsel bulunuyorsa satırlar otomatik kaydırılamaz ve uyarı üretilir.
- Önizleme tablosu performans için ilk 50 satırı gösterir; indirilen Excel dosyası tüm satırları içerir.
