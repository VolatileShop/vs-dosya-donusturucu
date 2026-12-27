# VS Dosya Dönüştürücü

Masaüstünde eklenti gibi çalışan, hafif ve minik bir dosya dönüştürücü.
Devasa pencere yok: dosyayı sürükle-bırak, hedef formatı seç, dönüştür. Bitti.

v1.5 ile arayüz baştan tasarlandı: yuvarlak köşeli sürükle-bırak alanı,
dosya kartları (✕ ile tek tek çıkarma), modern koyu tema (CustomTkinter).

## Özellikler

- 🪟 Küçük pencere (sürükle-bırak destekli), sistem tepsisinde bilinmez
- 📊 **Word ailesi** (`docx`, `doc`, `odt`, `rtf`, `txt`) → `pdf`, `docx`, `doc`, `odt`, `fodt`, `txt`, `html`, `epub`, `rtf`
- 📈 **Excel ailesi** (`xlsx`, `xls`, `ods`, `csv`) → `pdf`, `xlsx`, `xls`, `ods`, `fods`, `csv`, `html`
- 📽️ **PowerPoint ailesi** (`pptx`, `ppt`, `odp`) → `pdf`, `pptx`, `ppt`, `odp`, `fodp`, `html`, `svg`, `png`, `jpg`, `gif`, `bmp`, `tif`
- 🖼️ **Görseller** (`png`, `jpg`, `webp`, `bmp`, `tif`, `gif`) → `pdf`, `jpg`, `png`, `webp`, `avif`, `bmp`, `tif`, `gif`, `tga`, `ppm`, `ico`, `icns`
- 📄 **PDF** → `png`, `jpg` (sayfa sayfa), `svg` (vektör) veya `txt` (metin çıkarma)
- 📝 `md` → `pdf`
- 🖼️🖼️ **Çoklu görsel → tek PDF**: Birden fazla görsel seçip hedefi `pdf` yaparsan hepsi tek çok sayfalı PDF'te birleşir
- ✅ Çoklu dosya desteği, tek örnek çalışma, uygulama içi otomatik güncelleme
- 🛡️ Sağlamlık: sürükle-bırak kütüphanesi ilk açılışta yüklenemezse (antivirüs ilk tarama kilidi) uygulama çökmez, dosya seç ile devam eder
- 📦 Çıktı kaynak dosyanın yanına kaydedilir; çakışırsa `ad (1).ext` üretir
- 🔓 Tamamı ücretsiz motorlar: LibreOffice + Pillow + PyMuPDF (Ofis kuruluysa PDF için önce o kullanılır)

> Not: Kaynakla aynı hedef format listeden otomatik çıkarılır; `.md` için
> LibreOffice okuyamadığından yalnızca `pdf` sunulur.

## Kurulum (geliştirici)

```powershell
pip install -r requirements.txt
python app.py
```

Ofis dönüşümleri için makinede **MS Office** ya da **LibreOffice** kurulu olmalı:

```powershell
winget install TheDocumentFoundation.LibreOffice
```

## .exe derleme

```powershell
pyinstaller --clean vs-donusturucu.spec
```

Çıktı: `dist\VS Dosya Dönüştürücü.exe`

## Uygulama içi güncelleme

Uygulama açılışta GitHub'daki son Release'i kontrol eder (istediğinizde
"⟳ Güncelleme Kontrol" düğmesiyle de). Yeni sürüm varsa tek tıkla indirip
**kendi kendini kurar** ve yeniden başlatmayı önerir. Kontrolü kapatmak için
ortam değişkeni: `VS_NO_UPDATE_CHECK=1`

## Sağ tık menüsü entegrasyonu

Uygulamayı sisteme kurar ve her dosyaya sağ tık menüsü ekler:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\kurulum.ps1
```

- Yerelde `dist` altında derleme varsa onu kurar, yoksa GitHub'daki son Release exe'sini indirir
- Kurulum kullanıcı düzeyindedir, yönetici izni gerekmez
- Kaldırmak için: `powershell -ExecutionPolicy Bypass -File scripts\kaldir.ps1`
- Windows 11'de sağ tık menüsünde **"Daha fazla seçenek göster"** (veya Shift+F10) altında görünür

Ayrıca uygulama tek örnek çalışır: uygulama açıkken sağ tıkla başka dosya
gönderirsen yeni pencere açılmaz, dosyalar mevcut pencereye eklenir.

## Otomatik yayın (GitHub Actions)

`main` dalına push → Actions derler → `Releases` altında güncel `.exe` hazır.
Etiketle sürümlemek için:

```powershell
git tag v1.0.0
git push origin v1.0.0
```

## Yol haritası

- [x] v1.0 — Ofis→PDF, görsel dönüşümleri, PDF→görsel, sürükle-bırak, bildirim
- [x] v1.1 — Sağ tık menüsü entegrasyonu + tek örnek (pencereye dosya aktarımı)
- [x] v1.2 — Uygulama içi güncelleme: kontrol + indir + kendi kendini kurma
- [x] v1.3 — Geniş format desteği: ofis aileleri arası dönüşüm, epub/html/ico/tif/gif, PDF→txt
- [x] v1.4 — Çoklu görseli tek PDF'te birleştirme + tkdnd çökme düzeltmesi
- [x] v1.5 — Tam arayüz yeniden tasarımı (CustomTkinter) + güvenlik sağlamlaştırması (dosya aktarım limiti, güncelleme boyut doğrulaması)
- [x] v1.6 — Hedef formatlar genişletildi: ppt/doc/fodt/fods/fodp/svg/avif/tga/ppm/icns + sunumlardan görsel çıktılar + PDF→SVG
- [ ] Windows 11 modern sağ tık menüsü — doğal (native) IExplorerCommand kabuk eklentisi gerektirir, ayrı proje ölçeğinde
