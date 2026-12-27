<#
.SYNOPSIS
    Medya Stüdyosu birleşik test çalıştırıcısı (PC .NET + Android).
.DESCRIPTION
    Windows PowerShell 5.1 ve PowerShell 7 ile uyumludur.
    Tüm yolları $PSScriptRoot üzerinden çözer; herhangi bir klasörden çalıştırılabilir.
.PARAMETER IncludeAndroidDeviceTests
    Bağlı cihaz/emülatörde Android connectedAndroidTest paketini çalıştırır.
    Bağlı cihaz yoksa açık hata ile başarısız olur.
.PARAMETER SkipAndroid
    Android testlerini atlar; yalnızca PC (.NET) testlerini çalıştırır.
.PARAMETER KeepFailedOutputs
    Başarısız PC test çıktılarının korunması için MEDYA_TEST_KEEP_FAILED=1 ayarlar.
    Verilmezse bu ortam değişkeni temizlenir.
.PARAMETER StopRunningApp
    PC derleme/test öncesi çalışan MedyaStudyosu.exe sürecini otomatik kapatır.
    Verilmezse ve uygulama açıksa dosya kilidi uyarısı verip çıkar.
.PARAMETER SkipPython
    PC Python (Office/PDF/LaTeX) test paketini atlar.
#>
[CmdletBinding()]
param(
    [switch]$IncludeAndroidDeviceTests,
    [switch]$SkipAndroid,
    [switch]$SkipPython,
    [switch]$KeepFailedOutputs,
    [switch]$StopRunningApp
)

$ErrorActionPreference = 'Stop'

# UTF-8 konsol kodlaması
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
try { [Console]::OutputEncoding = $utf8NoBom } catch {}
try { [Console]::InputEncoding = $utf8NoBom } catch {}
$OutputEncoding = $utf8NoBom

if ($SkipAndroid -and $IncludeAndroidDeviceTests) {
    Write-Host "HATA: -SkipAndroid ve -IncludeAndroidDeviceTests aynı anda kullanılamaz." -ForegroundColor Red
    exit 1
}

$PcRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($PcRoot)) { $PcRoot = (Get-Location).Path }
$PcRoot = [System.IO.Path]::GetFullPath($PcRoot)
$AndroidRoot = [System.IO.Path]::GetFullPath((Join-Path $PcRoot '..\medya_studyosu_android'))
$TestResultsRoot = Join-Path $PcRoot 'test_results'
New-Item -ItemType Directory -Path $TestResultsRoot -Force | Out-Null

# Zaman damgalı sonuç klasörü
$Stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$RunDir = Join-Path $TestResultsRoot "run_$Stamp"
if (Test-Path -LiteralPath $RunDir) {
    $suffix = 2
    while (Test-Path -LiteralPath (Join-Path $TestResultsRoot "run_${Stamp}_$suffix")) { $suffix++ }
    $RunDir = Join-Path $TestResultsRoot "run_${Stamp}_$suffix"
}
New-Item -ItemType Directory -Path $RunDir -Force | Out-Null

function Write-Section {
    param([string]$Text)
    Write-Host ""
    Write-Host "=== $Text ===" -ForegroundColor Cyan
}

function Resolve-Binary {
    param(
        [string]$ExeName,
        [string]$ProjectRoot,
        [string[]]$EnvVars
    )
    foreach ($ev in $EnvVars) {
        $raw = [Environment]::GetEnvironmentVariable($ev)
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $trimmed = $raw.Trim().Trim('"')
            if (Test-Path -LiteralPath $trimmed -PathType Leaf) { return (Resolve-Path -LiteralPath $trimmed).Path }
            $inDir = Join-Path $trimmed $ExeName
            if (Test-Path -LiteralPath $inDir -PathType Leaf) { return (Resolve-Path -LiteralPath $inDir).Path }
        }
    }
    foreach ($cand in @((Join-Path $ProjectRoot "tools\$ExeName"), (Join-Path $ProjectRoot $ExeName))) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) { return (Resolve-Path -LiteralPath $cand).Path }
    }
    $cmd = Get-Command $ExeName -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $winget = Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Packages'
    if (Test-Path -LiteralPath $winget) {
        $hit = @(Get-ChildItem -LiteralPath $winget -Filter $ExeName -Recurse -ErrorAction SilentlyContinue)
        if ($hit.Count -gt 0) { return $hit[0].FullName }
    }
    return $null
}

function Resolve-JavaHome {
    if (-not [string]::IsNullOrWhiteSpace($env:JAVA_HOME)) {
        $cand = Join-Path $env:JAVA_HOME 'bin\java.exe'
        if (Test-Path -LiteralPath $cand -PathType Leaf) { return $env:JAVA_HOME }
    }
    $javaCmd = Get-Command 'java.exe' -ErrorAction SilentlyContinue
    if ($javaCmd) {
        $binDir = Split-Path -Parent $javaCmd.Source
        return (Split-Path -Parent $binDir)
    }
    $candidates = @(
        'C:\Program Files\Android\Android Studio\jbr'
    )
    foreach ($root in @('C:\Program Files\Java', 'C:\Program Files\Eclipse Adoptium', 'C:\Program Files\Microsoft', "$env:USERPROFILE\.jdks", "$env:USERPROFILE\.gradle\jdks")) {
        if (Test-Path -LiteralPath $root) {
            $hits = @(Get-ChildItem -LiteralPath $root -Filter 'java.exe' -Recurse -ErrorAction SilentlyContinue)
            foreach ($h in $hits) {
                $candidates += (Split-Path -Parent (Split-Path -Parent $h.FullName))
            }
        }
    }
    foreach ($c in $candidates) {
        if ($c -and (Test-Path -LiteralPath (Join-Path $c 'bin\java.exe') -PathType Leaf)) {
            return $c
        }
    }
    return $null
}

function Resolve-AndroidSdk {
    foreach ($ev in @('ANDROID_HOME', 'ANDROID_SDK_ROOT')) {
        $v = [Environment]::GetEnvironmentVariable($ev)
        if (-not [string]::IsNullOrWhiteSpace($v) -and (Test-Path -LiteralPath $v -PathType Container)) {
            return $v
        }
    }
    $localProps = Join-Path $AndroidRoot 'local.properties'
    if (Test-Path -LiteralPath $localProps -PathType Leaf) {
        $line = @(Get-Content -LiteralPath $localProps | Where-Object { $_ -match '^\s*sdk\.dir\s*=' })
        if ($line.Count -gt 0) {
            $raw = ($line[0] -replace '^\s*sdk\.dir\s*=\s*', '').Trim()
            $unesc = $raw -replace '\\:', ':' -replace '\\\\', '\'
            if (Test-Path -LiteralPath $unesc -PathType Container) {
                return $unesc
            }
        }
    }
    $defaultSdk = Join-Path $env:LOCALAPPDATA 'Android\Sdk'
    if (Test-Path -LiteralPath $defaultSdk -PathType Container) { return $defaultSdk }
    return $null
}

function Get-GradleWrapperVersion {
    $props = Join-Path $AndroidRoot 'gradle\wrapper\gradle-wrapper.properties'
    if (-not (Test-Path -LiteralPath $props -PathType Leaf)) { return $null }
    $content = Get-Content -LiteralPath $props -Raw
    if ($content -match 'gradle-(\d+\.\d+(?:\.\d+)?)-') {
        try { return [version]$Matches[1] } catch { return $null }
    }
    return $null
}

function Stop-ProcessTreeSafe {
    param([int]$ProcessId)
    try {
        & taskkill /T /F /PID $ProcessId 2>$null | Out-Null
    } catch {}
    try {
        Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
    } catch {}
}

function Invoke-ProcessWithTimeout {
    param(
        [string]$FilePath,
        [string]$Arguments,
        [string]$WorkingDirectory,
        [int]$TimeoutSeconds,
        [string]$Label
    )
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.Arguments = $Arguments
    $psi.WorkingDirectory = $WorkingDirectory
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = $utf8NoBom
    $psi.StandardErrorEncoding = $utf8NoBom

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    if (-not $proc.Start()) {
        throw "Süreç başlatılamadı ($Label): $FilePath"
    }

    $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
    $stderrTask = $proc.StandardError.ReadToEndAsync()

    $exited = $proc.WaitForExit($TimeoutSeconds * 1000)
    if (-not $exited) {
        Stop-ProcessTreeSafe -ProcessId $proc.Id
        $sw.Stop()
        Write-Host "[$Label] ZAMAN AŞIMI (${TimeoutSeconds}s)! Süreç ağacı sonlandırıldı." -ForegroundColor Red
        return (New-Object PSObject -Property @{
            ExitCode = 124
            TimedOut = $true
            DurationSec = [Math]::Round($sw.Elapsed.TotalSeconds, 2)
            StdOut = ""
            StdErr = "Timed out after $TimeoutSeconds seconds."
        })
    }

    $proc.WaitForExit()
    $sw.Stop()
    $stdout = $stdoutTask.GetAwaiter().GetResult()
    $stderr = $stderrTask.GetAwaiter().GetResult()

    if (-not [string]::IsNullOrWhiteSpace($stdout)) { Write-Host $stdout.TrimEnd() }
    if (-not [string]::IsNullOrWhiteSpace($stderr)) { Write-Host $stderr.TrimEnd() -ForegroundColor DarkYellow }

    return (New-Object PSObject -Property @{
        ExitCode = $proc.ExitCode
        TimedOut = $false
        DurationSec = [Math]::Round($sw.Elapsed.TotalSeconds, 2)
        StdOut = $stdout
        StdErr = $stderr
    })
}

function Parse-TrxReport {
    param([string]$TrxPath)
    if (-not (Test-Path -LiteralPath $TrxPath -PathType Leaf)) { return $null }
    [xml]$doc = Get-Content -LiteralPath $TrxPath -Encoding UTF8
    $nsMgr = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $nsMgr.AddNamespace('t', 'http://microsoft.com/schemas/VisualStudio/TeamTest/2010')
    $counters = $doc.SelectSingleNode('//t:ResultSummary/t:Counters', $nsMgr)
    if (-not $counters) { return $null }

    $total = [int]$counters.total
    $executed = [int]$counters.executed
    $passed = [int]$counters.passed
    $failed = [int]$counters.failed + [int]$counters.error + [int]$counters.timeout + [int]$counters.aborted
    $skipped = [Math]::Max(0, $total - $executed)

    $skipReasons = @()
    $notExecNodes = @($doc.SelectNodes("//t:Results/t:UnitTestResult[@outcome='NotExecuted']", $nsMgr))
    foreach ($n in $notExecNodes) {
        $tName = $n.testName
        $msgNode = $n.SelectSingleNode('t:Output/t:ErrorInfo/t:Message', $nsMgr)
        $msg = if ($msgNode) { $msgNode.InnerText.Trim() } else { 'Sebep belirtilmedi' }
        $skipReasons += "${tName}: $msg"
    }

    return (New-Object PSObject -Property @{
        Total = $total
        Executed = $executed
        Passed = $passed
        Failed = $failed
        Skipped = $skipped
        SkipReasons = $skipReasons
    })
}

function Parse-JunitXmlDir {
    param([string]$DirPath)
    if (-not (Test-Path -LiteralPath $DirPath -PathType Container)) { return $null }
    $xmlFiles = @(Get-ChildItem -LiteralPath $DirPath -Filter 'TEST-*.xml' -Recurse -ErrorAction SilentlyContinue)
    if ($xmlFiles.Count -eq 0) { return $null }

    $total = 0; $failed = 0; $skipped = 0; $skipReasons = @()
    foreach ($xf in $xmlFiles) {
        [xml]$doc = Get-Content -LiteralPath $xf.FullName -Encoding UTF8
        $suites = @($doc.SelectNodes('//testsuite'))
        foreach ($s in $suites) {
            $total += [int]$s.tests
            $failed += [int]$s.failures + [int]$s.errors
            $skipped += [int]$s.skipped
        }
        $skipCases = @($doc.SelectNodes('//testcase[skipped]'))
        foreach ($sc in $skipCases) {
            $sn = $sc.SelectSingleNode('skipped')
            $msg = if ($sn -and $sn.message) { $sn.message } else { 'Atlandı' }
            $skipReasons += "$($sc.classname).$($sc.name): $msg"
        }
    }
    $executed = [Math]::Max(0, $total - $skipped)
    $passed = [Math]::Max(0, $executed - $failed)
    return (New-Object PSObject -Property @{
        Total = $total
        Executed = $executed
        Passed = $passed
        Failed = $failed
        Skipped = $skipped
        SkipReasons = $skipReasons
    })
}

function Get-ExpectedTestMediaFiles {
    $m = Join-Path $PcRoot 'test_media'
    $U_I_DOT   = [char]0x0130
    $U_i_DOTLS = [char]0x0131
    $U_S_CED   = [char]0x015F
    $U_s_UPPER = [char]0x015E
    $U_G_BRV   = [char]0x011F
    $U_g_UPPER = [char]0x011E
    $U_O_UML   = [char]0x00F6
    $U_O_UPPER = [char]0x00D6
    $U_U_UML   = [char]0x00FC
    $U_U_UPPER = [char]0x00DC
    $U_C_CED   = [char]0x00E7
    $U_C_UPPER = [char]0x00C7

    $specialSub = "${U_O_UPPER}zel Klas${U_O_UML}r (${U_C_UPPER}al${U_i_DOTLS}${U_S_CED}ma #1)"
    $specialDir = Join-Path $m $specialSub
    $negDir = Join-Path $m 'negative'

    return @(
        (Join-Path $m 'sample_3s.mp4'),
        (Join-Path $m 'high_bitrate_video.mp4'),
        (Join-Path $m 'video_no_audio.mp4'),
        (Join-Path $m 'video_odd_641x361_yuv444p.mp4'),
        (Join-Path $m 'video_portrait_rotated.mp4'),
        (Join-Path $m 'sample_audio.wav'),
        (Join-Path $m 'sample_audio.mp3'),
        (Join-Path $m 'high_bitrate_audio.wav'),
        (Join-Path $m 'high_bitrate_audio.mp3'),
        (Join-Path $m 'sample_image.jpg'),
        (Join-Path $m 'sample_image.png'),
        (Join-Path $m 'high_bitrate_image.png'),
        (Join-Path $m 'high_bitrate_image.jpg'),
        (Join-Path $m 'sample_rgba_alpha.png'),
        (Join-Path $specialDir "T${U_U_UML}rk${U_C_CED}e ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & '${U_O_UPPER}zel' %50 #1 (Test) [Kopya].mp4"),
        (Join-Path $specialDir "Ses ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & 'Test' %20 #2 (${U_O_UPPER}rnek) [1].wav"),
        (Join-Path $specialDir "G${U_O_UML}rsel ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & 'Foto' %99 #3 (A) [B].PNG"),
        (Join-Path $specialDir "B${U_U_UPPER}Y${U_U_UPPER}K_HARF_${U_O_UPPER}RNEK_${U_I_DOT}I${U_s_UPPER}${U_g_UPPER}${U_O_UPPER}${U_U_UPPER}${U_C_UPPER}.TIFF"),
        (Join-Path $specialDir "HAREKETL${U_I_DOT}_${U_O_UPPER}RNEK_${U_I_DOT}I${U_s_UPPER}${U_g_UPPER}${U_O_UPPER}${U_U_UPPER}${U_C_UPPER}.GIF"),
        (Join-Path $negDir 'corrupted.mp4'),
        (Join-Path $negDir 'empty.mp4'),
        (Join-Path $negDir 'truncated.mp4'),
        (Join-Path $negDir 'unsupported.xyz')
    )
}

Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "  Medya Stüdyosu — Birleşik Test Çalıştırıcısı" -ForegroundColor Cyan
Write-Host "  Çıktı Klasörü: $RunDir" -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan

# 1. Çalışan MedyaStudyosu.exe kontrolü
Write-Section "1. Çalışan Uygulama Kontrolü"
$runningProcs = @(Get-Process -Name 'MedyaStudyosu' -ErrorAction SilentlyContinue)
if ($runningProcs.Count -gt 0) {
    if ($StopRunningApp) {
        Write-Host "Açık MedyaStudyosu.exe bulundu ($($runningProcs.Count) süreç); -StopRunningApp ile kapatılıyor..." -ForegroundColor Yellow
        $runningProcs | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2
        $stillRunning = @(Get-Process -Name 'MedyaStudyosu' -ErrorAction SilentlyContinue)
        if ($stillRunning.Count -gt 0) {
            Write-Host "HATA: MedyaStudyosu.exe kapatılamadı." -ForegroundColor Red
            exit 1
        }
        Write-Host "MedyaStudyosu.exe başarıyla kapatıldı." -ForegroundColor Green
    } else {
        Write-Host "UYARI: MedyaStudyosu.exe şu anda çalışıyor!" -ForegroundColor Yellow
        Write-Host "Windows dosya kilidi hatalarını önlemek için uygulamayı kapatın veya -StopRunningApp parametresi ile çalıştırın." -ForegroundColor Yellow
        exit 1
    }
} else {
    Write-Host "MedyaStudyosu.exe çalışmıyor." -ForegroundColor Green
}

# 2. Ön koşul kontrolleri
Write-Section "2. Ön Koşul Kontrolleri"
$dotnetCmd = Get-Command 'dotnet' -ErrorAction SilentlyContinue
if (-not $dotnetCmd) {
    Write-Host "HATA: dotnet SDK bulunamadı." -ForegroundColor Red
    exit 1
}
$dotnetVer = (& $dotnetCmd.Source --version).Trim()
if ($LASTEXITCODE -ne 0) { Write-Host "HATA: dotnet --version başarısız." -ForegroundColor Red; exit 1 }

$FfmpegPath = Resolve-Binary -ExeName 'ffmpeg.exe' -ProjectRoot $PcRoot -EnvVars @('MEDYA_FFMPEG_PATH', 'FFMPEG_PATH')
$FfprobePath = Resolve-Binary -ExeName 'ffprobe.exe' -ProjectRoot $PcRoot -EnvVars @('MEDYA_FFPROBE_PATH', 'FFPROBE_PATH')
if (-not $FfmpegPath -or -not $FfprobePath) {
    Write-Host "HATA: ffmpeg.exe veya ffprobe.exe bulunamadı." -ForegroundColor Red
    exit 1
}
$ffVerLines = @(& $FfmpegPath -version)
if ($LASTEXITCODE -ne 0) { Write-Host "HATA: ffmpeg -version başarısız." -ForegroundColor Red; exit 1 }
$ffVerLine = if ($ffVerLines.Count -gt 0) { [string]$ffVerLines[0] } else { '' }
$fpVerLines = @(& $FfprobePath -version)
if ($LASTEXITCODE -ne 0) { Write-Host "HATA: ffprobe -version başarısız." -ForegroundColor Red; exit 1 }
$fpVerLine = if ($fpVerLines.Count -gt 0) { [string]$fpVerLines[0] } else { '' }

$filtersOut = (& $FfmpegPath -hide_banner -filters 2>&1) -join "`n"
if ($LASTEXITCODE -ne 0) { Write-Host "HATA: ffmpeg -filters başarısız." -ForegroundColor Red; exit 1 }
foreach ($reqFilter in @('ssim', 'psnr', 'volumedetect')) {
    if ($filtersOut -notmatch "\b$reqFilter\b") {
        Write-Host "HATA: FFmpeg '$reqFilter' filtresini içermiyor." -ForegroundColor Red
        exit 1
    }
}

$encodersOut = (& $FfmpegPath -hide_banner -encoders 2>&1) -join "`n"
if ($LASTEXITCODE -ne 0) { Write-Host "HATA: ffmpeg -encoders başarısız." -ForegroundColor Red; exit 1 }
foreach ($reqEnc in @('libx264', 'libx265', 'libvpx-vp9', 'mpeg4', 'libmp3lame', 'aac', 'libopus', 'libvorbis', 'libjxl', 'libaom-av1')) {
    if ($encodersOut -notmatch "\b$([regex]::Escape($reqEnc))\b") {
        Write-Host "HATA: FFmpeg '$reqEnc' kodlayıcısını içermiyor." -ForegroundColor Red
        exit 1
    }
}

Write-Host "dotnet SDK : $dotnetVer"
Write-Host "FFmpeg     : $ffVerLine"
Write-Host "ffprobe    : $fpVerLine"

$JavaHomeResolved = $null
$AndroidSdkResolved = $null
$GradleVersion = $null
$AdbPath = $null

if (-not $SkipAndroid) {
    if (-not (Test-Path -LiteralPath $AndroidRoot -PathType Container)) {
        Write-Host "HATA: Android proje klasörü bulunamadı: $AndroidRoot" -ForegroundColor Red
        exit 1
    }
    $JavaHomeResolved = Resolve-JavaHome
    if (-not $JavaHomeResolved) {
        Write-Host "HATA: Uyumlu JDK bulunamadı. JAVA_HOME ayarlayın veya Android Studio kurun." -ForegroundColor Red
        exit 1
    }
    $AndroidSdkResolved = Resolve-AndroidSdk
    if (-not $AndroidSdkResolved) {
        Write-Host "HATA: Android SDK bulunamadı (ANDROID_HOME / local.properties)." -ForegroundColor Red
        exit 1
    }
    $gradlewPath = Join-Path $AndroidRoot 'gradlew.bat'
    if (-not (Test-Path -LiteralPath $gradlewPath -PathType Leaf)) {
        Write-Host "HATA: gradlew.bat bulunamadı: $gradlewPath" -ForegroundColor Red
        exit 1
    }
    $GradleVersion = Get-GradleWrapperVersion
    $adbCand = Join-Path $AndroidSdkResolved 'platform-tools\adb.exe'
    if (Test-Path -LiteralPath $adbCand -PathType Leaf) { $AdbPath = $adbCand }

    Write-Host "JAVA_HOME  : $JavaHomeResolved"
    Write-Host "ANDROID_SDK: $AndroidSdkResolved"
    Write-Host "Gradle     : $(if ($GradleVersion) { $GradleVersion.ToString() } else { 'bilinmiyor' })"
}

# 3. Test medyası kontrolü
Write-Section "3. Test Medyası Kontrolü"
$expectedAssets = Get-ExpectedTestMediaFiles
$missingAssets = @($expectedAssets | Where-Object { -not (Test-Path -LiteralPath $_ -PathType Leaf) })
if ($missingAssets.Count -gt 0) {
    Write-Host "$($missingAssets.Count) test medyası eksik; generate_test_media.ps1 çalıştırılıyor..." -ForegroundColor Yellow
    $genScript = Join-Path $PcRoot 'generate_test_media.ps1'
    & $genScript
    if ($LASTEXITCODE -ne 0) {
        Write-Host "HATA: generate_test_media.ps1 başarısız (exit $LASTEXITCODE)." -ForegroundColor Red
        exit 1
    }
} else {
    Write-Host "Tüm $($expectedAssets.Count) test medyası mevcut." -ForegroundColor Green
}

$SuiteResults = @()
$OverallFailed = $false

# 4. PC (.NET) xUnit testleri
Write-Section "4. PC (.NET) xUnit Testleri"
$pcResultsDir = Join-Path $RunDir 'pc'
New-Item -ItemType Directory -Path $pcResultsDir -Force | Out-Null
$pcTrxPath = Join-Path $pcResultsDir 'pc_tests.trx'
$pcTestProj = Join-Path $PcRoot 'MedyaStudyosu.Tests\MedyaStudyosu.Tests.csproj'

$prevKeepFailed = [Environment]::GetEnvironmentVariable('MEDYA_TEST_KEEP_FAILED', 'Process')
try {
    if ($KeepFailedOutputs) {
        [Environment]::SetEnvironmentVariable('MEDYA_TEST_KEEP_FAILED', '1', 'Process')
        Write-Host "MEDYA_TEST_KEEP_FAILED=1 (başarısız test çıktıları korunacak)" -ForegroundColor Yellow
    } else {
        [Environment]::SetEnvironmentVariable('MEDYA_TEST_KEEP_FAILED', $null, 'Process')
    }

    $pcArgs = "test `"$pcTestProj`" -c Release --logger `"trx;LogFileName=pc_tests.trx`" --blame-hang-timeout 5m --results-directory `"$pcResultsDir`""
    $pcRun = Invoke-ProcessWithTimeout -FilePath $dotnetCmd.Source -Arguments $pcArgs -WorkingDirectory $PcRoot -TimeoutSeconds 600 -Label 'PC-dotnet-test'
    $pcParsed = Parse-TrxReport -TrxPath $pcTrxPath

    $pcStatus = 'PASSED'
    $pcNote = ''
    if ($pcRun.TimedOut) {
        $pcStatus = 'FAILED'
        $pcNote = 'Zaman aşımı (600s)'
    } elseif ($null -eq $pcParsed) {
        $pcStatus = 'FAILED'
        $pcNote = "TRX raporu üretilemedi/okunamadı (exit $($pcRun.ExitCode))"
    } elseif ($pcParsed.Total -le 0 -or $pcParsed.Executed -le 0) {
        $pcStatus = 'FAILED'
        $pcNote = 'Hiçbir test keşfedilmedi veya çalıştırılmadı'
    } elseif ($pcRun.ExitCode -ne 0 -or $pcParsed.Failed -gt 0) {
        $pcStatus = 'FAILED'
        $pcNote = "Exit code: $($pcRun.ExitCode)"
    }

    if ($pcStatus -eq 'FAILED') { $OverallFailed = $true }
    $pcTotal = if ($pcParsed) { $pcParsed.Total } else { 0 }
    $pcPassed = if ($pcParsed) { $pcParsed.Passed } else { 0 }
    $pcFailed = if ($pcParsed) { $pcParsed.Failed } else { 0 }
    $pcSkipped = if ($pcParsed) { $pcParsed.Skipped } else { 0 }
    $pcSkipReasons = if ($pcParsed) { @($pcParsed.SkipReasons) } else { @() }
    $SuiteResults += (New-Object PSObject -Property @{
        Platform = 'PC (.NET xUnit)'
        Status = $pcStatus
        Total = $pcTotal
        Passed = $pcPassed
        Failed = $pcFailed
        Skipped = $pcSkipped
        DurationSec = $pcRun.DurationSec
        SkipReasons = $pcSkipReasons
        ReportPath = $pcTrxPath
        Note = $pcNote
    })
}
finally {
    [Environment]::SetEnvironmentVariable('MEDYA_TEST_KEEP_FAILED', $prevKeepFailed, 'Process')
}

# 5. Android testleri
if ($SkipAndroid) {
    Write-Section "5. Android Testleri (Atlandı)"
    Write-Host "-SkipAndroid belirtildiği için Android testleri atlandı." -ForegroundColor Yellow
    $SuiteResults += (New-Object PSObject -Property @{
        Platform = 'Android JVM Unit'
        Status = 'SKIPPED'
        Total = 0; Passed = 0; Failed = 0; Skipped = 0
        DurationSec = 0
        SkipReasons = @('-SkipAndroid switch specified')
        ReportPath = ''
        Note = 'Atlandı'
    })
} else {
    $prevJavaHome = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'Process')
    $prevAndroidHome = [Environment]::GetEnvironmentVariable('ANDROID_HOME', 'Process')
    $prevAndroidSdkRoot = [Environment]::GetEnvironmentVariable('ANDROID_SDK_ROOT', 'Process')
    $prevPath = [Environment]::GetEnvironmentVariable('PATH', 'Process')
    try {
        [Environment]::SetEnvironmentVariable('JAVA_HOME', $JavaHomeResolved, 'Process')
        [Environment]::SetEnvironmentVariable('ANDROID_HOME', $AndroidSdkResolved, 'Process')
        [Environment]::SetEnvironmentVariable('ANDROID_SDK_ROOT', $AndroidSdkResolved, 'Process')
        [Environment]::SetEnvironmentVariable('PATH', "$(Join-Path $JavaHomeResolved 'bin');$prevPath", 'Process')

        $gradlewBat = Join-Path $AndroidRoot 'gradlew.bat'
        $rerunFlag = if ($GradleVersion -and $GradleVersion -lt [version]'7.6') { '--rerun-tasks' } else { '--rerun' }

        Write-Section "5. Android JVM Unit Testleri ($rerunFlag)"
        $andUnitDir = Join-Path $RunDir 'android_unit'
        New-Item -ItemType Directory -Path $andUnitDir -Force | Out-Null

        $andRun = Invoke-ProcessWithTimeout -FilePath 'cmd.exe' -Arguments "/c `"`"$gradlewBat`" testDebugUnitTest $rerunFlag --console=plain`"" -WorkingDirectory $AndroidRoot -TimeoutSeconds 600 -Label 'Android-Unit'

        $srcUnitXml = Join-Path $AndroidRoot 'app\build\test-results\testDebugUnitTest'
        $srcUnitHtml = Join-Path $AndroidRoot 'app\build\reports\tests\testDebugUnitTest'
        if (Test-Path -LiteralPath $srcUnitXml -PathType Container) {
            $dstXml = Join-Path $andUnitDir 'xml'
            New-Item -ItemType Directory -Path $dstXml -Force | Out-Null
            Copy-Item -Path (Join-Path $srcUnitXml '*.xml') -Destination $dstXml -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $srcUnitHtml -PathType Container) {
            Copy-Item -LiteralPath $srcUnitHtml -Destination (Join-Path $andUnitDir 'html') -Recurse -Force -ErrorAction SilentlyContinue
        }

        $andParsed = Parse-JunitXmlDir -DirPath (Join-Path $andUnitDir 'xml')
        $andStatus = 'PASSED'
        $andNote = ''
        if ($andRun.TimedOut) {
            $andStatus = 'FAILED'
            $andNote = 'Zaman aşımı (600s)'
        } elseif ($null -eq $andParsed) {
            $andStatus = 'FAILED'
            $andNote = "JUnit XML raporu bulunamadı (exit $($andRun.ExitCode))"
        } elseif ($andParsed.Total -le 0 -or $andParsed.Executed -le 0) {
            $andStatus = 'FAILED'
            $andNote = 'Hiçbir test keşfedilmedi veya çalıştırılmadı'
        } elseif ($andRun.ExitCode -ne 0 -or $andParsed.Failed -gt 0) {
            $andStatus = 'FAILED'
            $andNote = "Exit code: $($andRun.ExitCode)"
        }
        if ($andStatus -eq 'FAILED') { $OverallFailed = $true }

        $andTotal = if ($andParsed) { $andParsed.Total } else { 0 }
        $andPassed = if ($andParsed) { $andParsed.Passed } else { 0 }
        $andFailed = if ($andParsed) { $andParsed.Failed } else { 0 }
        $andSkipped = if ($andParsed) { $andParsed.Skipped } else { 0 }
        $andSkipReasons = if ($andParsed) { @($andParsed.SkipReasons) } else { @() }
        $SuiteResults += (New-Object PSObject -Property @{
            Platform = 'Android JVM Unit'
            Status = $andStatus
            Total = $andTotal
            Passed = $andPassed
            Failed = $andFailed
            Skipped = $andSkipped
            DurationSec = $andRun.DurationSec
            SkipReasons = $andSkipReasons
            ReportPath = $andUnitDir
            Note = $andNote
        })

        # 5b. Opsiyonel Android Cihaz/Emülatör Instrumented Testleri
        if ($IncludeAndroidDeviceTests) {
            Write-Section "5b. Android Instrumented Cihaz Testleri"
            $andInstDir = Join-Path $RunDir 'android_instrumented'
            New-Item -ItemType Directory -Path $andInstDir -Force | Out-Null

            $connectedDevices = @()
            if ($AdbPath) {
                $adbLines = @(& $AdbPath devices 2>$null)
                if ($LASTEXITCODE -eq 0) {
                    $connectedDevices = @($adbLines | Where-Object { $_ -match '^\S+\s+device\s*$' })
                }
            }

            if (-not $AdbPath -or $connectedDevices.Count -eq 0) {
                Write-Host "HATA: -IncludeAndroidDeviceTests belirtildi ancak bağlı Android cihaz veya emülatör bulunamadı." -ForegroundColor Red
                $OverallFailed = $true
                $SuiteResults += (New-Object PSObject -Property @{
                    Platform = 'Android Instrumented'
                    Status = 'FAILED'
                    Total = 0; Passed = 0; Failed = 1; Skipped = 0
                    DurationSec = 0
                    SkipReasons = @()
                    ReportPath = $andInstDir
                    Note = 'Bağlı Android cihaz veya emülatör bulunamadı'
                })
            } else {
                Write-Host "Bağlı cihaz sayısı: $($connectedDevices.Count)" -ForegroundColor Green
                $instRun = Invoke-ProcessWithTimeout -FilePath 'cmd.exe' -Arguments "/c `"`"$gradlewBat`" connectedAndroidTest --console=plain`"" -WorkingDirectory $AndroidRoot -TimeoutSeconds 900 -Label 'Android-Instrumented'

                $srcInstXml = Join-Path $AndroidRoot 'app\build\outputs\androidTest-results\connected'
                $srcInstHtml = Join-Path $AndroidRoot 'app\build\reports\androidTests\connected'
                if (Test-Path -LiteralPath $srcInstXml -PathType Container) {
                    Copy-Item -LiteralPath $srcInstXml -Destination (Join-Path $andInstDir 'xml') -Recurse -Force -ErrorAction SilentlyContinue
                }
                if (Test-Path -LiteralPath $srcInstHtml -PathType Container) {
                    Copy-Item -LiteralPath $srcInstHtml -Destination (Join-Path $andInstDir 'html') -Recurse -Force -ErrorAction SilentlyContinue
                }

                $instParsed = Parse-JunitXmlDir -DirPath (Join-Path $andInstDir 'xml')
                $instStatus = 'PASSED'
                $instNote = ''
                if ($instRun.TimedOut) {
                    $instStatus = 'FAILED'
                    $instNote = 'Zaman aşımı (900s)'
                } elseif ($null -eq $instParsed -or $instParsed.Total -le 0 -or $instParsed.Executed -le 0) {
                    $instStatus = 'FAILED'
                    $instNote = "Instrumented test sonucu bulunamadı veya 0 test çalıştı (exit $($instRun.ExitCode))"
                } elseif ($instRun.ExitCode -ne 0 -or $instParsed.Failed -gt 0) {
                    $instStatus = 'FAILED'
                    $instNote = "Exit code: $($instRun.ExitCode)"
                }
                if ($instStatus -eq 'FAILED') { $OverallFailed = $true }

                $instTotal = if ($instParsed) { $instParsed.Total } else { 0 }
                $instPassed = if ($instParsed) { $instParsed.Passed } else { 0 }
                $instFailed = if ($instParsed) { $instParsed.Failed } else { 0 }
                $instSkipped = if ($instParsed) { $instParsed.Skipped } else { 0 }
                $instSkipReasons = if ($instParsed) { @($instParsed.SkipReasons) } else { @() }
                $SuiteResults += (New-Object PSObject -Property @{
                    Platform = 'Android Instrumented'
                    Status = $instStatus
                    Total = $instTotal
                    Passed = $instPassed
                    Failed = $instFailed
                    Skipped = $instSkipped
                    DurationSec = $instRun.DurationSec
                    SkipReasons = $instSkipReasons
                    ReportPath = $andInstDir
                    Note = $instNote
                })
            }
        }
    }
    finally {
        [Environment]::SetEnvironmentVariable('JAVA_HOME', $prevJavaHome, 'Process')
        [Environment]::SetEnvironmentVariable('ANDROID_HOME', $prevAndroidHome, 'Process')
        [Environment]::SetEnvironmentVariable('ANDROID_SDK_ROOT', $prevAndroidSdkRoot, 'Process')
        [Environment]::SetEnvironmentVariable('PATH', $prevPath, 'Process')
    }
}

# 5c. PC Python Office/PDF/LaTeX Testleri
if ($SkipPython) {
    Write-Section "5c. PC Python Office/PDF/LaTeX Testleri (Atlandı)"
    Write-Host "-SkipPython belirtildiği için Python testleri atlandı." -ForegroundColor Yellow
    $SuiteResults += (New-Object PSObject -Property @{
        Platform = 'PC (Python Office/PDF)'
        Status = 'SKIPPED'
        Total = 0; Passed = 0; Failed = 0; Skipped = 0
        DurationSec = 0
        SkipReasons = @('-SkipPython switch specified')
        ReportPath = ''
        Note = 'Atlandı'
    })
} else {
    Write-Section "5c. PC Python Office/PDF/LaTeX Testleri"
    $pyDir = Join-Path $RunDir 'pc_python'
    New-Item -ItemType Directory -Path $pyDir -Force | Out-Null
    $pyLogPath = Join-Path $pyDir 'unittest.log'
    $venvPy = Join-Path $PcRoot '.venv\Scripts\python.exe'
    if (-not (Test-Path -LiteralPath $venvPy -PathType Leaf)) {
        Write-Host "HATA: Python .venv bulunamadı: $venvPy" -ForegroundColor Red
        $OverallFailed = $true
        $SuiteResults += (New-Object PSObject -Property @{
            Platform = 'PC (Python Office/PDF)'
            Status = 'FAILED'
            Total = 0; Passed = 0; Failed = 1; Skipped = 0
            DurationSec = 0
            SkipReasons = @()
            ReportPath = $pyLogPath
            Note = "Python .venv bulunamadı: $venvPy"
        })
    } else {
        $pyRun = Invoke-ProcessWithTimeout -FilePath $venvPy -Arguments '-m unittest discover -s engine\tests -p "test_*.py" -v' -WorkingDirectory $PcRoot -TimeoutSeconds 180 -Label 'PC-Python-OfficePDF'
        $combinedPy = ($pyRun.StdOut + "`n" + $pyRun.StdErr).Trim()
        [System.IO.File]::WriteAllText($pyLogPath, $combinedPy, $utf8NoBom)

        $pyTotal = 0; $pyFailed = 0; $pySkipped = 0; $pyPassed = 0
        if ($combinedPy -match 'Ran\s+(\d+)\s+tests?\s+in') {
            $pyTotal = [int]$Matches[1]
        }
        if ($combinedPy -match 'skipped=(\d+)') {
            $pySkipped = [int]$Matches[1]
        }
        if ($combinedPy -match 'failures=(\d+)') {
            $pyFailed += [int]$Matches[1]
        }
        if ($combinedPy -match 'errors=(\d+)') {
            $pyFailed += [int]$Matches[1]
        }
        $pyExecuted = [Math]::Max(0, $pyTotal - $pySkipped)
        $pyPassed = [Math]::Max(0, $pyExecuted - $pyFailed)

        $pyStatus = 'PASSED'
        $pyNote = ''
        if ($pyRun.TimedOut) {
            $pyStatus = 'FAILED'
            $pyNote = 'Zaman aşımı (180s)'
        } elseif ($pyTotal -le 0 -or $pyExecuted -le 0) {
            $pyStatus = 'FAILED'
            $pyNote = 'Hiçbir Python testi keşfedilmedi veya çalıştırılmadı'
        } elseif ($pyRun.ExitCode -ne 0 -or $pyFailed -gt 0) {
            $pyStatus = 'FAILED'
            $pyNote = "Exit code: $($pyRun.ExitCode)"
        }
        if ($pyStatus -eq 'FAILED') { $OverallFailed = $true }

        $SuiteResults += (New-Object PSObject -Property @{
            Platform = 'PC (Python Office/PDF)'
            Status = $pyStatus
            Total = $pyTotal
            Passed = $pyPassed
            Failed = $pyFailed
            Skipped = $pySkipped
            DurationSec = $pyRun.DurationSec
            SkipReasons = @()
            ReportPath = $pyLogPath
            Note = $pyNote
        })
    }
}

# 6. Birleşik özet & JSON kaydı
$overallStatusText = if ($OverallFailed) { 'FAILED' } else { 'PASSED' }
$gradleVerText = if ($null -ne $GradleVersion) { "$GradleVersion" } else { $null }
$toolsObj = New-Object PSObject -Property @{
    dotnet = $dotnetVer
    ffmpeg = $ffVerLine
    ffprobe = $fpVerLine
    javaHome = $JavaHomeResolved
    androidSdk = $AndroidSdkResolved
    gradle = $gradleVerText
}
$summaryObj = New-Object PSObject -Property @{
    timestamp = (Get-Date).ToString('o')
    runDir = $RunDir
    overallStatus = $overallStatusText
    skipAndroid = [bool]$SkipAndroid
    includeAndroidDeviceTests = [bool]$IncludeAndroidDeviceTests
    keepFailedOutputs = [bool]$KeepFailedOutputs
    tools = $toolsObj
    suites = $SuiteResults
}
$summaryJsonPath = Join-Path $RunDir 'run_summary.json'
[System.IO.File]::WriteAllText($summaryJsonPath, ($summaryObj | ConvertTo-Json -Depth 6), $utf8NoBom)

Write-Section "Birleşik Test Özeti"
foreach ($s in $SuiteResults) {
    $color = switch ($s.Status) {
        'PASSED' { 'Green' }
        'SKIPPED' { 'Yellow' }
        default { 'Red' }
    }
    Write-Host ("  {0,-22} [{1,-7}] Toplam={2} Başarılı={3} Başarısız={4} Atlanan={5} ({6}s)" -f $s.Platform, $s.Status, $s.Total, $s.Passed, $s.Failed, $s.Skipped, $s.DurationSec) -ForegroundColor $color
    if (-not [string]::IsNullOrWhiteSpace($s.Note)) {
        Write-Host "    Not: $($s.Note)" -ForegroundColor $color
    }
    foreach ($sr in $s.SkipReasons) {
        Write-Host "    Atlama sebebi: $sr" -ForegroundColor DarkYellow
    }
    if (-not [string]::IsNullOrWhiteSpace($s.ReportPath)) {
        Write-Host "    Rapor: $($s.ReportPath)"
    }
}
Write-Host "  Özet JSON: $summaryJsonPath"

if ($OverallFailed) {
    Write-Host "`nSONUÇ: BAŞARISIZ — bir veya daha fazla test paketi hata verdi veya 0 test çalıştırdı." -ForegroundColor Red
    exit 1
} else {
    Write-Host "`nSONUÇ: BAŞARILI — tüm etkin test paketleri yeşil geçti." -ForegroundColor Green
    exit 0
}
