# Medya Stüdyosu

Çevrimdışı çalışan yerel resim, video, ses, PDF, Office ve LaTeX dönüştürme/sıkıştırma paketi.

- **PC (Windows):** .NET 10 + WebView2 masaüstü uygulaması (bu depo)
- **Android:** Kotlin + Jetpack Compose + Media3 Transformer + `pdfbox-android` ([medya-studyosu-android](https://github.com/Diabolicoo/medya-studyosu-android))

### PC Derleme ve Çalıştırma

```powershell
# Geliştirme modunda çalıştır
dotnet run --project .\MedyaStudyosu.csproj

# Release olarak yayınla
dotnet publish .\MedyaStudyosu.csproj -c Release -o .\publish
```

---

## Otomatik Test Hattı (`run_all_tests.ps1`)

Tüm cihazsız PC ve Android testlerini tek komutla çalıştırır, ön koşulları ve deterministik test medyasını (`test_media/`) kontrol eder ve zaman damgalı raporları `test_results/run_<tarih_saat>/` altına kaydeder. Windows PowerShell 5.1 ve PowerShell 7 uyumludur, UTF-8 BOM kodlamalıdır ve herhangi bir çalışma dizininden çalıştırılabilir.

### Kullanım

```powershell
# PC (.NET xUnit) + Android (JVM Unit) testlerinin tamamını çalıştır
.\run_all_tests.ps1

# Yalnızca PC .NET testlerini çalıştır (Android + Python atlanır)
.\run_all_tests.ps1 -SkipAndroid -SkipPython

# Açık MedyaStudyosu.exe sürecini derleme/test öncesi otomatik kapat
.\run_all_tests.ps1 -StopRunningApp

# Başarısız PC testlerinin geçici çıktılarını incelemek üzere koru (MEDYA_TEST_KEEP_FAILED=1)
.\run_all_tests.ps1 -KeepFailedOutputs

# Bağlı Android cihaz/emülatörde connectedAndroidTest smoke paketini de çalıştır
# (Cihaz bağlı değilse açık hata mesajıyla başarısız olur)
.\run_all_tests.ps1 -IncludeAndroidDeviceTests
```

> Not: `-SkipAndroid` ve `-IncludeAndroidDeviceTests` aynı anda kullanılamaz.

### Parametreler

| Parametre | Açıklama |
| :--- | :--- |
| `-IncludeAndroidDeviceTests` | Android `connectedAndroidTest` duman testlerini çalıştırır; cihaz veya emülatör bağlı değilse hata ile çıkar. |
| `-SkipAndroid` | Android test paketini atlar; yalnızca PC testlerini çalıştırır ve özette Android'in atlandığını belirtir. |
| `-SkipPython` | PC Python (Office/PDF/LaTeX) test paketini atlar. |
| `-KeepFailedOutputs` | xUnit için `MEDYA_TEST_KEEP_FAILED=1` ayarlayarak başarısız testlerin geçici çıktı klasörlerini silmez. Verilmezse değişken temizlenir. |
| `-StopRunningApp` | PC derleme/test öncesi çalışan `MedyaStudyosu.exe` sürecini otomatik kapatır. Verilmezse ve uygulama açıksa Windows dosya kilidi uyarısı verip çıkar. |

### Ortam Değişkenleri ve İkili Çözümleme Sırası

`ffmpeg.exe` ve `ffprobe.exe` şu sabit sırayla aranır:
1. Ortam değişkeni: `MEDYA_FFMPEG_PATH` / `FFMPEG_PATH` (ve `MEDYA_FFPROBE_PATH` / `FFPROBE_PATH`)
2. Proje içi `tools\` klasörü
3. Sistem `PATH`
4. WinGet paket dizini (yedek)

Android için `JAVA_HOME`, `ANDROID_HOME` / `ANDROID_SDK_ROOT` ve `local.properties` (`sdk.dir`) otomatik algılanır.

### Test Medyası ve Raporlar

- `generate_test_media.ps1`: `test_media/` altında deterministik 23 test dosyasını üretir. Eksik dosya varsa `run_all_tests.ps1` otomatik çalıştırır. Zorla yeniden üretmek için: `.\generate_test_media.ps1 -Force`.
- `test_results/summary.md`: Kapsam matrisi, araç sürümleri ve doğrulama sonuçlarının özet raporu.
- `test_results/run_<tarih_saat>/run_summary.json`: Her çalıştırmanın makine tarafından okunabilir özeti.
- `test_media/` ve `test_results/` dizinleri `.gitignore` içinde hariç tutulmuştur.
