# Medya Stüdyosu

Çevrimdışı çalışan yerel **resim, video, ses, PDF, Office ve LaTeX** dönüştürme, sıkıştırma ve düzenleme paketi.

- **PC (Windows):** .NET 10 + WebView2 masaüstü uygulaması, FFmpeg / ffprobe, PyMuPDF / Pillow / Matplotlib ve çift motorlu Office dönüştürücü (Microsoft Office COM veya saf Python yedeği) — *bu depo*
- **Android:** Kotlin + Jetpack Compose + Media3 Transformer + `pdfbox-android` — [medya-studyosu-android](https://github.com/Diabolicoo/medya-studyosu-android)
- **Mimari Özet Raporu:** [graphify-out/GRAPH_REPORT.md](graphify-out/GRAPH_REPORT.md)

---

## Özellikler

| Kategori | Başlıca İşlemler |
| :--- | :--- |
| **Resim** | JPG, PNG, WEBP, AVIF, JXL, BMP, TIFF, GIF, ICO dönüşümü ve sıkıştırma, hedef KB, döndürme, kırpma, boyutlandırma, şeffaflık koruma, filigran |
| **Video** | MP4 (H.264/H.265), MKV, MOV, AVI, WebM, hareketli GIF/WEBP, kırpma, sessize alma, hız, hedef MB (2-pass), GPU kodlama (`NVENC`, `AMF`, `QSV` → CPU yedeği), çoklu klip birleştirme (`video_concat`), kare/kapak/altyazı çıkarma |
| **Ses** | MP3, WAV, FLAC, AAC/M4A, OGG, OPUS dönüşümü, bit hızı/örnekleme/kanal ayarları, sessizlik kırpma, ses normalizasyonu (`loudnorm`), fade-in/out, birleştirme (`audio_concat`) |
| **PDF** | Birleştirme, bölme, sıkıştırma, şifreleme/kilit açma, filigran/sayfa numarası/üst-alt bilgi, görsele çevirme, görsel/metin/tablo çıkarma, etkileşimli görsel düzenleme |
| **Office & Veri** | DOCX/DOC/RTF/ODT, XLSX/XLS/ODS, PPTX/PPT/ODP, EML/MSG, CSV/TSV/JSON/XML, MD/HTML/TXT/TEX çapraz dönüşümleri; 15 satırı aşan tabloları ve çoklu görselleri devam slaytlarına bölerek PPTX/ODP aktarımı |
| **LaTeX** | Çevrimdışı formül önizleme ve belge derleme (Computer Modern + PyMuPDF `Story` PDF çıktısı) |
| **Masaüstü** | Tek örnek (single-instance) sistem tepsisi uygulaması, toplu iş kuyruğu ve `Izlenen/` klasör izleme servisi |

---

## Gereksinimler

- **Windows 10/11** ve **.NET 10 SDK** (`net10.0-windows`)
- **WebView2 Runtime** (Windows 11'de yerleşik)
- **FFmpeg** ve **ffprobe** (`libx264`, `libx265`, `libvpx-vp9`, `mpeg4`, `libaom-av1`, `libjxl`, `aac`, `libmp3lame`, `libopus`, `libvorbis`, `flac`, `libwebp` ve `ssim`/`psnr`/`volumedetect`/`loudnorm`/`silenceremove`/`palettegen`/`paletteuse` filtreleri)
- **Python 3.x** ve proje içi `.venv` (belge/resim/Office/LaTeX motoru: `pymupdf`, `pillow`, `matplotlib`, `python-docx`, `openpyxl`, `python-pptx`, `odfpy`, `defusedxml`, `striprtf`, `olefile`, `xlrd`, `xlwt`, `pdf2docx`, `pywin32`)
- *(İsteğe bağlı)* **Microsoft Office** (Word / Excel / PowerPoint / Access): kuruluysa ilgili PDF ve eski ikili format dönüşümlerinde yalıtılmış COM alt süreci kullanılır; yoksa saf Python motoruna düşer.

---

## Derleme ve Çalıştırma

```powershell
# Geliştirme modunda çalıştır
dotnet run --project .\MedyaStudyosu.csproj

# Release olarak yayınla
dotnet publish .\MedyaStudyosu.csproj -c Release -o .\publish
```

> Uygulama isteğe bağlı olarak `--port <int>`, `--no-browser`, `--no-tray`, `--tray`, `--minimized`, `--no-window`, `--browser` bayraklarını kabul eder.

---

## Mimari ve Son İyileştirmeler

- **Güvenli XML & RTF işleme:** XML okuyucular `defusedxml.ElementTree.fromstring` ile korunur; sayısal/geçersiz karakterli XML etiketleri `col_` öneki alır ve `<workbook><sheet><row>` 2 seviyeli gidiş-dönüş desteklenir. RTF dosyalarında ilk 256 bayttaki `\ansicpg` başlığına göre (`65001` → `utf-8`, `1252` → `cp1252`, varsayılan `cp1254`) kodlama seçilir.
- **Güvenilir Office COM yalıtımı:** `_run_com_subprocess` çağrıları süreçler arası adlandırılmış Windows Mutex (`Local\MedyaStudyosu_OfficeComLock`) ile sıraya sokulur; PowerPoint'te kullanıcının açık sunumuna dokunulmaz (`had_open` koruması). Word/Excel/PowerPoint COM PID'si kaydedilerek zaman aşımında (`taskkill /F /T` + `WaitForSingleObject`) hayalet Office süreci ve dosya kilidi kalması önlenir.
- **Kayıpsız PPTX / ODP tablo aktarımı:** 15 satırı aşan tablolar ile ek tablo/görseller sessizce kesilmek yerine devam slaytlarına bölünür ve ODP çıktısında gerçek `odf.table.Table` öğeleri üretilir.
- **Sıcak Python işçisi (`--serve`):** `image_process` ve COM/OCR gerektirmeyen hızlı `doc_convert` işleri `SemaphoreSlim(1,1)` ile serileştirilen sıcak `--serve` işçisi (`RunWorkerJobAsync`) üzerinden çalışır; çökme durumunda otomatik yeniden başlar, iptalde işçiyi sonlandırıp bir sonraki istekte yeniler.
  - 20 dosyalık `JPG → WEBP` toplu iş süresi: **39.407 ms** (soğuk) → **5.404 ms** (sıcak, **~7,3× daha hızlı**).
- **Tekilleştirilmiş motor & GPU yedekleme:** `doc_engine.py` içindeki kopya DOCX/tablo yardımcıları kaldırılıp `office_engine.py`'ye yönlendirildi; dışa aktarma dalları `_export_doc_model` / `_export_sheets` ile birleştirildi. Video ve `video_concat` GPU→CPU yedek/zaman aşımı akışı tek `RunWithGpuFallbackAsync` yardımcısında toplandı.
- **SSE sürüm kapısı (`/api/jobs/stream`):** `MediaJobService.JobsVersion` (`Interlocked` monotonik sayaç) sayesinde iş durumu değişmediğinde her 400 ms turda sıralama, DTO dönüşümü ve JSON serileştirme atlanır; 15 sn'lik `: ping` heartbeat bağımsız olarak korunur.

---

## Otomatik Test Hattı (`run_all_tests.ps1`)

Tüm cihazsız PC (.NET xUnit + Python Office/PDF/LaTeX) ve Android (JVM Unit) testlerini tek komutla çalıştırır; ön koşulları ve deterministik test medyasını (`test_media/`) kontrol eder ve zaman damgalı raporları `test_results/run_<tarih_saat>/` altına kaydeder. Windows PowerShell 5.1 ve PowerShell 7 uyumludur.

### Güncel Doğrulanmış Sonuçlar

| Paket | Toplam | Başarılı | Başarısız | Atlanan | Not |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **PC (.NET xUnit)** | 63 | 62 | 0 | 1 | `h264_qsv` donanımı bu makinede mevcut değil |
| **Android JVM Unit** | 25 | 25 | 0 | 0 | — |
| **PC Python (Office/PDF/LaTeX)** | 12 | 12 | 0 | 0 | `test_01`–`test_12`, `0 WinError 32` |
| **Toplam** | **100** | **99** | **0** | **1** | Tüm etkin paketler yeşil geçti |

### Kullanım

```powershell
# Tüm cihazsız PC (.NET + Python) ve Android (JVM Unit) testlerini çalıştır
.\run_all_tests.ps1

# Yalnızca PC .NET testlerini çalıştır (Android + Python atlanır)
.\run_all_tests.ps1 -SkipAndroid -SkipPython

# Açık MedyaStudyosu.exe sürecini derleme/test öncesi otomatik kapat
.\run_all_tests.ps1 -StopRunningApp

# Başarısız PC testlerinin geçici çıktılarını incelemek üzere koru (MEDYA_TEST_KEEP_FAILED=1)
.\run_all_tests.ps1 -KeepFailedOutputs

# Bağlı Android cihaz/emülatörde connectedAndroidTest smoke paketini de çalıştır
.\run_all_tests.ps1 -IncludeAndroidDeviceTests
```

> Not: `-SkipAndroid` ve `-IncludeAndroidDeviceTests` aynı anda kullanılamaz.

### Parametreler

| Parametre | Açıklama |
| :--- | :--- |
| `-IncludeAndroidDeviceTests` | Android `connectedAndroidTest` duman testlerini çalıştırır; cihaz veya emülatör bağlı değilse hata ile çıkar. |
| `-SkipAndroid` | Android test paketini atlar; yalnızca PC testlerini çalıştırır. |
| `-SkipPython` | PC Python (Office/PDF/LaTeX) test paketini atlar. |
| `-KeepFailedOutputs` | xUnit için `MEDYA_TEST_KEEP_FAILED=1` ayarlayarak başarısız testlerin geçici çıktı klasörlerini silmez. |
| `-StopRunningApp` | PC derleme/test öncesi çalışan `MedyaStudyosu.exe` sürecini otomatik kapatır; verilmezse dosya kilidi uyarısı verip çıkar. |

### İkili Çözümleme Sırası

`ffmpeg.exe` ve `ffprobe.exe` şu sabit sırayla aranır:
1. Ortam değişkeni: `MEDYA_FFMPEG_PATH` / `FFMPEG_PATH` (ve `MEDYA_FFPROBE_PATH` / `FFPROBE_PATH`)
2. Proje içi `tools\` klasörü
3. Sistem `PATH`
4. WinGet paket dizini (yedek)

Android için `JAVA_HOME`, `ANDROID_HOME` / `ANDROID_SDK_ROOT` ve `local.properties` (`sdk.dir`) otomatik algılanır.

### Test Medyası ve Raporlar

- `generate_test_media.ps1`: `test_media/` altında deterministik 23 test dosyasını üretir. Zorla yeniden üretmek için: `.\generate_test_media.ps1 -Force`.
- `test_results/run_<tarih_saat>/run_summary.json`: Her çalıştırmanın makine tarafından okunabilir özeti.
- `test_media/` ve `test_results/` dizinleri `.gitignore` içinde hariç tutulmuştur.

---

## Proje Yapısı

```text
medya_studyosu/
├── Program.cs                 # Yerel Kestrel API, SSE ve WebView2 masaüstü giriş noktası
├── Services/                  # MediaJobService, DocumentService, WatchFolderService, ToolLocator vb.
├── engine/
│   ├── doc_engine.py          # Resim, PDF, LaTeX ve --serve JSON-RPC motoru
│   ├── office_engine.py       # Çift motorlu Office/OpenDocument dönüştürücü (COM + saf Python)
│   └── tests/                 # Python unittest paketi (test_01–test_12)
├── wwwroot/                   # WebView2 ön yüz arayüzü
├── MedyaStudyosu.Tests/       # .NET xUnit birim ve FFmpeg entegrasyon testleri
├── generate_test_media.ps1    # Deterministik test medyası üretici
└── run_all_tests.ps1          # Birleşik PC + Android test çalıştırıcısı
```
