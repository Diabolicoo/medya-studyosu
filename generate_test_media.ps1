param(
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

function Resolve-MediaBinary {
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
        $hit = Get-ChildItem -LiteralPath $winget -Filter $ExeName -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    throw "Required binary not found: $ExeName. Set $($EnvVars -join ' or '), place it in tools\, or add it to PATH."
}

function Invoke-FfmpegChecked {
    param([string]$Ffmpeg, [string[]]$FfmpegArgs, [string]$Label)
    & $Ffmpeg @FfmpegArgs
    if ($LASTEXITCODE -ne 0) {
        throw "FFmpeg failed ($Label) with exit code $LASTEXITCODE"
    }
}

$Root = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Root)) { $Root = (Get-Location).Path }

$Ffmpeg = Resolve-MediaBinary -ExeName 'ffmpeg.exe' -ProjectRoot $Root -EnvVars @('MEDYA_FFMPEG_PATH', 'FFMPEG_PATH')
$Ffprobe = Resolve-MediaBinary -ExeName 'ffprobe.exe' -ProjectRoot $Root -EnvVars @('MEDYA_FFPROBE_PATH', 'FFPROBE_PATH')

Write-Host "Using ffmpeg:  $Ffmpeg"
Write-Host "Using ffprobe: $Ffprobe"

$MediaDir = Join-Path $Root 'test_media'
$NegDir = Join-Path $MediaDir 'negative'

# Build Turkish & special-character names using explicit Unicode codepoints (PS 5.1 BOM-safe)
$U_I_DOT    = [char]0x0130 # İ
$U_i_DOTLS  = [char]0x0131 # ı
$U_S_CED    = [char]0x015F # ş
$U_s_UPPER  = [char]0x015E # Ş
$U_G_BRV    = [char]0x011F # ğ
$U_g_UPPER  = [char]0x011E # Ğ
$U_O_UML    = [char]0x00F6 # ö
$U_O_UPPER  = [char]0x00D6 # Ö
$U_U_UML    = [char]0x00FC # ü
$U_U_UPPER  = [char]0x00DC # Ü
$U_C_CED    = [char]0x00E7 # ç
$U_C_UPPER  = [char]0x00C7 # Ç

$SpecialSub = "${U_O_UPPER}zel Klas${U_O_UML}r (${U_C_UPPER}al${U_i_DOTLS}${U_S_CED}ma #1)"
$SpecialDir = Join-Path $MediaDir $SpecialSub

New-Item -ItemType Directory -Path $MediaDir -Force | Out-Null
New-Item -ItemType Directory -Path $NegDir -Force | Out-Null
New-Item -ItemType Directory -Path $SpecialDir -Force | Out-Null

function Should-Generate {
    param([string]$Path)
    return ($Force -or -not (Test-Path -LiteralPath $Path) -or (Get-Item -LiteralPath $Path).Length -eq 0)
}

# 1. Short .mp4 (3s, testsrc2 + 440Hz sine stereo)
$p = Join-Path $MediaDir 'sample_3s.mp4'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=640x360:rate=30:duration=3',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=44100:duration=3',
        '-map','0:v:0','-map','1:a:0','-ac','2',
        '-c:v','libx264','-preset','fast','-crf','20','-pix_fmt','yuv420p',
        '-c:a','aac','-b:a','128k','-movflags','+faststart', $p) 'sample_3s.mp4'
}

# 2. High-bitrate .mp4 (3s, 1280x720 all-intra testsrc2, CRF 4, audio 256k -> crisp & strictly compressible)
$p = Join-Path $MediaDir 'high_bitrate_video.mp4'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=1280x720:rate=30:duration=3',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=48000:duration=3',
        '-map','0:v:0','-map','1:a:0','-ac','2',
        '-c:v','libx264','-preset','ultrafast','-crf','4','-g','1','-pix_fmt','yuv420p',
        '-c:a','aac','-b:a','256k','-movflags','+faststart', $p) 'high_bitrate_video.mp4'
}

# 3. Video without audio stream
$p = Join-Path $MediaDir 'video_no_audio.mp4'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=640x360:rate=30:duration=2.5',
        '-an','-c:v','libx264','-preset','fast','-crf','21','-pix_fmt','yuv420p',
        '-movflags','+faststart', $p) 'video_no_audio.mp4'
}

# 4. Video with odd dimensions (641x361, yuv444p) + audio
$p = Join-Path $MediaDir 'video_odd_641x361_yuv444p.mp4'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=640x360:rate=30:duration=2',
        '-f','lavfi','-i','sine=frequency=523.25:sample_rate=44100:duration=2',
        '-vf','format=yuv444p,pad=641:361:0:0:color=black',
        '-map','0:v:0','-map','1:a:0','-ac','2',
        '-c:v','libx264','-preset','fast','-crf','20','-pix_fmt','yuv444p',
        '-c:a','aac','-b:a','128k','-movflags','+faststart', $p) 'video_odd_641x361_yuv444p.mp4'
}

# 5. Portrait video with rotation displaymatrix metadata (640x360 rotated 90 deg -> 360x640 display)
$p = Join-Path $MediaDir 'video_portrait_rotated.mp4'
if (Should-Generate $p) {
    $tmpRaw = Join-Path $MediaDir '_tmp_raw_rot.mp4'
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=640x360:rate=30:duration=2',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=44100:duration=2',
        '-map','0:v:0','-map','1:a:0','-ac','2',
        '-c:v','libx264','-preset','fast','-crf','20','-pix_fmt','yuv420p',
        '-c:a','aac','-b:a','128k', $tmpRaw) 'tmp_raw_rot'
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-display_rotation:v:0','90','-i', $tmpRaw,
        '-c','copy','-movflags','+faststart', $p) 'video_portrait_rotated.mp4'
    Remove-Item -LiteralPath $tmpRaw -Force -ErrorAction SilentlyContinue
}

# 6. Audio assets
$p = Join-Path $MediaDir 'sample_audio.wav'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=44100:duration=2.5',
        '-ac','2','-c:a','pcm_s16le', $p) 'sample_audio.wav'
}

$p = Join-Path $MediaDir 'sample_audio.mp3'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=44100:duration=2.5',
        '-ac','2','-c:a','libmp3lame','-b:a','192k', $p) 'sample_audio.mp3'
}

$p = Join-Path $MediaDir 'high_bitrate_audio.wav'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=48000:duration=3',
        '-ac','2','-c:a','pcm_s16le', $p) 'high_bitrate_audio.wav'
}

$p = Join-Path $MediaDir 'high_bitrate_audio.mp3'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','sine=frequency=440:sample_rate=44100:duration=3',
        '-ac','2','-c:a','libmp3lame','-b:a','320k', $p) 'high_bitrate_audio.mp3'
}

# 7. Image assets
$p = Join-Path $MediaDir 'sample_image.jpg'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=800x600:rate=1',
        '-frames:v','1','-q:v','3', $p) 'sample_image.jpg'
}

$p = Join-Path $MediaDir 'sample_image.png'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=800x600:rate=1',
        '-frames:v','1','-pix_fmt','rgb24', $p) 'sample_image.png'
}

$p = Join-Path $MediaDir 'high_bitrate_image.png'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=1280x960:rate=1',
        '-frames:v','1','-pix_fmt','rgb24','-compression_level','0', $p) 'high_bitrate_image.png'
}

$p = Join-Path $MediaDir 'high_bitrate_image.jpg'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=1280x960:rate=1',
        '-vf','noise=alls=6:allf=u','-frames:v','1','-q:v','1', $p) 'high_bitrate_image.jpg'
}

$p = Join-Path $MediaDir 'sample_rgba_alpha.png'
if (Should-Generate $p) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','color=c=black:s=512x512:r=1',
        '-vf',"format=rgba,geq=r='X/2':g='Y/2':b='180':a='if(gt(hypot(X-256,Y-256),200),0,if(gt(hypot(X-256,Y-256),120),140,255))'",
        '-frames:v','1', $p) 'sample_rgba_alpha.png'
}

# 8. Difficult filename & uppercase extension copies
$specialVideo = Join-Path $SpecialDir "T${U_U_UML}rk${U_C_CED}e ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & '${U_O_UPPER}zel' %50 #1 (Test) [Kopya].mp4"
$specialAudio = Join-Path $SpecialDir "Ses ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & 'Test' %20 #2 (${U_O_UPPER}rnek) [1].wav"
$specialPng   = Join-Path $SpecialDir "G${U_O_UML}rsel ${U_I_DOT}${U_i_DOTLS}${U_S_CED}${U_G_BRV}${U_O_UML}${U_U_UML}${U_C_CED} & 'Foto' %99 #3 (A) [B].PNG"
$specialTiff  = Join-Path $SpecialDir "B${U_U_UPPER}Y${U_U_UPPER}K_HARF_${U_O_UPPER}RNEK_${U_I_DOT}I${U_s_UPPER}${U_g_UPPER}${U_O_UPPER}${U_U_UPPER}${U_C_UPPER}.TIFF"
$specialGif   = Join-Path $SpecialDir "HAREKETL${U_I_DOT}_${U_O_UPPER}RNEK_${U_I_DOT}I${U_s_UPPER}${U_g_UPPER}${U_O_UPPER}${U_U_UPPER}${U_C_UPPER}.GIF"

if (Should-Generate $specialVideo) { Copy-Item -LiteralPath (Join-Path $MediaDir 'sample_3s.mp4') -Destination $specialVideo -Force }
if (Should-Generate $specialAudio) { Copy-Item -LiteralPath (Join-Path $MediaDir 'sample_audio.wav') -Destination $specialAudio -Force }
if (Should-Generate $specialPng)   { Copy-Item -LiteralPath (Join-Path $MediaDir 'sample_image.png') -Destination $specialPng -Force }

if (Should-Generate $specialTiff) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=640x480:rate=1',
        '-frames:v','1', $specialTiff) 'special.TIFF'
}

if (Should-Generate $specialGif) {
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=320x180:rate=10:duration=1.5',
        '-vf','split[s0][s1];[s0]palettegen[p];[s1][p]paletteuse',
        '-loop','0', $specialGif) 'special.GIF'
}

# 9. Negative inputs
$corrupted = Join-Path $NegDir 'corrupted.mp4'
if (Should-Generate $corrupted) {
    [System.IO.File]::WriteAllText($corrupted, "This is deterministic corrupted non-media content for Medya Studyosu negative tests.`r`nNot an MP4 container.", [System.Text.Encoding]::ASCII)
}

$emptyFile = Join-Path $NegDir 'empty.mp4'
if ($Force -or -not (Test-Path -LiteralPath $emptyFile)) {
    [System.IO.File]::WriteAllBytes($emptyFile, [byte[]]@())
}

$truncated = Join-Path $NegDir 'truncated.mp4'
if (Should-Generate $truncated) {
    $tmpTrunc = Join-Path $NegDir '_tmp_no_faststart.mp4'
    Invoke-FfmpegChecked $Ffmpeg @('-nostdin','-hide_banner','-loglevel','error','-y',
        '-f','lavfi','-i','testsrc2=size=320x240:rate=24:duration=3',
        '-c:v','libx264','-preset','ultrafast','-crf','24','-pix_fmt','yuv420p',
        '-an', $tmpTrunc) 'tmp_no_faststart'
    $bytes = [System.IO.File]::ReadAllBytes($tmpTrunc)
    $sliceLen = [Math]::Min(4096, $bytes.Length)
    $partial = New-Object byte[] $sliceLen
    [Array]::Copy($bytes, 0, $partial, 0, $sliceLen)
    [System.IO.File]::WriteAllBytes($truncated, $partial)
    Remove-Item -LiteralPath $tmpTrunc -Force -ErrorAction SilentlyContinue
}

$unsupported = Join-Path $NegDir 'unsupported.xyz'
if (Should-Generate $unsupported) {
    [System.IO.File]::WriteAllText($unsupported, "Unsupported file extension fixture.", [System.Text.Encoding]::ASCII)
}

Write-Host "`nGenerated test_media inventory:"
Get-ChildItem -LiteralPath $MediaDir -Recurse -File | ForEach-Object {
    $rel = $_.FullName.Substring($MediaDir.Length + 1)
    Write-Host ("  {0,-68} {1,10} bytes" -f $rel, $_.Length)
}
