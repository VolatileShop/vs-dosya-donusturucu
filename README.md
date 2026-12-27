# VS Dosya Dönüştürücü

Masaüstünde eklenti gibi çalışan, hafif ve minik bir dosya dönüştürücü.
Devasa pencere yok: dosyayı sürükle-bırak, hedef formatı seç, dönüştür. Bitti.

## Özellikler

- 🪟 Küçük pencere (sürükle-bırak destekli), sistem tepsisinde bilinmez
- 📊 Ofis formatları → PDF: `pptx`, `ppt`, `docx`, `doc`, `xlsx`, `xls`, `odt`, `ods`, `odp`
  - Motor sırası: MS Office (varsa) → LibreOffice (varsa) → açıklayıcı hata
- 🖼️ Görseller: `png`, `jpg`, `jpeg`, `webp`, `bmp`, `tiff` → `pdf`, `jpg`, `png`, `webp`
- 📄 PDF → Görsel: her sayfa ayrı `png` / `jpg`
- 📝 Metin: `txt` → `pdf`
- ✅ Çoklu dosya desteği, bitenler için Windows bildirimi
- 📦 Çıktı, kaynak dosyanın yanına kaydedilir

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
- [ ] Sağ tık menüsünü Windows 11 ana menüsüne taşıma (paketlenmiş verb)
