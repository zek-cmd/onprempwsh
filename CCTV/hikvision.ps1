<#
  ffmpeg.ps1
  ----------------------------------------------------------------------
  Re-encodes an MP4 recorded by Hikvision iVMS-4200 (or a Hikvision NVR /
  DVR export) into a "universal" MP4 that plays almost anywhere:
  Windows Media Player, VLC, phones, tablets, smart TVs, browsers.

  Why a re-encode is needed:
    Hikvision files often use H.265/HEVC, odd audio codecs (G.711/PCM),
    unusual frame rates or a broken index. Many players cannot open them.
    This script converts the video to H.264 (High profile, level 4.0,
    yuv420p) and the audio to AAC stereo 48 kHz, and moves the index to
    the front of the file (+faststart) so playback starts instantly.

  HOW TO RUN
    Right-click this file  ->  "Run with PowerShell"
    ...or open PowerShell and run:
        powershell -ExecutionPolicy Bypass -File "$HOME\Desktop\ffmpeg.ps1"

    It asks you 3 things, each in a normal Windows window:
      1. An "Open" window to pick the MP4 to re-encode
      2. A "Save as" window for the result (folder + file name)
      3. An "Open" window to pick ffmpeg.exe (Cancel = use the one it found)

  HARDWARE ENCODING
    The conversion uses the PC's graphics card when it can, which is much
    faster than the CPU: Intel Quick Sync (h264_qsv), NVIDIA NVENC, AMD AMF
    or Windows Media Foundation (h264_mf).
    The script tests each one with a tiny 1-second encode and only uses the
    ones that really work, so a missing driver can never break the run - it
    simply falls back to the CPU encoder (libx264).
    If a hardware encode still fails part-way through a real file, the script
    says so and redoes that file on the CPU automatically.
    Force a specific one with -Encoder:
        -Encoder auto   (default: fastest working hardware, else CPU)
        -Encoder qsv | nvenc | amf | mf | cpu

    You can also skip the questions and pass everything up front, e.g.:
       powershell -ExecutionPolicy Bypass -File .\ffmpeg.ps1 `
         -InputFile "D:\Cam\ch01_20240115.mp4" -OutputPath "D:\Fixed" `
         -FFmpegPath "F:\ffmpeg\bin\ffmpeg.exe"
  ----------------------------------------------------------------------
#>

[CmdletBinding()]
param(
    # The MP4 you want to fix. Leave empty to be asked.
    [string]$InputFile,

    # A folder, or a full path ending in .mp4. Leave empty to be asked.
    [string]$OutputPath,

    # Folder holding ffmpeg.exe, or the ffmpeg.exe path itself, or just "ffmpeg".
    [string]$FFmpegPath,

    # Quality: lower = bigger and better (18-23 is a good range), default 20.
    [int]$Crf = 20,

    # Speed/size trade-off: ultrafast, fast, medium, slow. Default medium.
    [string]$Preset = "medium",

    # Which encoder to use. "auto" picks the graphics card when it works,
    # otherwise the CPU. qsv = Intel, nvenc = NVIDIA, amf = AMD,
    # mf = Windows Media Foundation, cpu = libx264 (always works).
    [ValidateSet("auto", "qsv", "nvenc", "amf", "mf", "cpu")]
    [string]$Encoder = "auto",

    # Overwrite an existing output file without asking.
    [switch]$Force
)

$ErrorActionPreference = "Stop"

# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------

function Write-Step([string]$text) {
    Write-Host ""
    Write-Host $text -ForegroundColor Cyan
}

function Write-Ok([string]$text) {
    Write-Host $text -ForegroundColor Green
}

function Write-Warn2([string]$text) {
    Write-Host $text -ForegroundColor Yellow
}

# Ask a question, with an optional default shown in brackets.
function Read-Answer {
    param(
        [string]$Question,
        [string]$Default = ""
    )
    if ($Default -ne "") {
        $answer = Read-Host "$Question [$Default]"
        if ([string]::IsNullOrWhiteSpace($answer)) { return $Default }
        return $answer.Trim()
    }
    return (Read-Host $Question).Trim()
}

# A pasted path often arrives wrapped in quotes and with a trailing space.
# This strips both.
function Clean-Path([string]$path) {
    if ([string]::IsNullOrWhiteSpace($path)) { return "" }
    $p = $path.Trim()
    $p = $p.Trim('"').Trim("'").Trim()
    if ($p -match '^& ') { $p = $p.Substring(2).Trim() }   # "& 'C:\...'" style paste
    return $p
}

# ----------------------------------------------------------------------
# Windows picker windows (Open / Save as) instead of typing paths
# ----------------------------------------------------------------------

$script:useDialogs = $false
try {
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    if ([Environment]::UserInteractive) {
        $null = New-Object System.Windows.Forms.OpenFileDialog
        $script:useDialogs = $true
    }
}
catch {
    $script:useDialogs = $false
}

# Returns the chosen file's full path, or "" if the window was closed.
function Show-OpenVideoDialog {
    try {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "Pick the Hikvision / iVMS video to re-encode"
        $dlg.Filter = "Video files|*.mp4;*.m4v;*.mov;*.avi;*.mkv;*.dav;*.264;*.h264|MP4 files|*.mp4|All files|*.*"
        $dlg.CheckFileExists = $true
        $dlg.Multiselect = $false
        $dlg.RestoreDirectory = $true
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dlg.FileName
        }
    }
    catch {
        Write-Warn2 "  Could not open the file window: $($_.Exception.Message)"
    }
    return ""
}

# Returns a full output path, or "" if the window was closed.
function Show-SaveVideoDialog([string]$defaultFullPath) {
    try {
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Title = "Where should the converted video be saved?"
        $dlg.Filter = "MP4 video|*.mp4|All files|*.*"
        $dlg.DefaultExt = "mp4"
        $dlg.AddExtension = $true
        $dlg.OverwritePrompt = $true
        $dlg.RestoreDirectory = $true
        $parent = Split-Path -Parent $defaultFullPath
        if ($parent -and (Test-Path -LiteralPath $parent -PathType Container)) {
            $dlg.InitialDirectory = $parent
        }
        $leaf = Split-Path -Leaf $defaultFullPath
        if ($leaf) { $dlg.FileName = $leaf }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dlg.FileName
        }
    }
    catch {
        Write-Warn2 "  Could not open the save window: $($_.Exception.Message)"
    }
    return ""
}

# Returns the chosen ffmpeg.exe path, or "" if the window was closed.
function Show-FFmpegDialog([string]$startFolder) {
    try {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "Where is ffmpeg.exe?"
        $dlg.Filter = "ffmpeg.exe|ffmpeg.exe|Programs (*.exe)|*.exe|All files|*.*"
        $dlg.CheckFileExists = $true
        $dlg.FileName = "ffmpeg.exe"
        if ($startFolder -and (Test-Path -LiteralPath $startFolder -PathType Container)) {
            $dlg.InitialDirectory = $startFolder
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dlg.FileName
        }
    }
    catch {
        Write-Warn2 "  Could not open the ffmpeg window: $($_.Exception.Message)"
    }
    return ""
}

# ----------------------------------------------------------------------
# 1. Which MP4?
# ----------------------------------------------------------------------

Write-Host ""
Write-Host "=====================================================" -ForegroundColor White
Write-Host "  Hikvision / iVMS MP4  ->  universal MP4 converter"   -ForegroundColor White
Write-Host "=====================================================" -ForegroundColor White

if ([string]::IsNullOrWhiteSpace($InputFile)) {
    Write-Step "STEP 1 of 4 - Pick the video you want to re-encode"

    if ($script:useDialogs) {
        Write-Host "  An 'Open' window will appear: browse to the MP4, select it, click Open."
        $picked = Show-OpenVideoDialog
        if ([string]::IsNullOrWhiteSpace($picked)) {
            throw "No video was chosen - nothing to do."
        }
        $InputFile = $picked
    }
    else {
        Write-Host "  Type or paste the full path of the MP4."
        $InputFile = Read-Answer "  MP4 path"
    }
}

$InputFile = Clean-Path $InputFile
if ($InputFile -eq "") {
    throw "No input file given. Nothing to do."
}

# If the user pasted a folder, look for MP4s inside it.
if (Test-Path -LiteralPath $InputFile -PathType Container) {
    $found = @(Get-ChildItem -LiteralPath $InputFile -File |
               Where-Object { $_.Extension -match '^\.(mp4|m4v|mov|avi|mkv|dav)$' })
    if ($found.Count -eq 0) {
        throw "That folder has no video files in it: $InputFile"
    }
    if ($found.Count -eq 1) {
        $InputFile = $found[0].FullName
        Write-Host "  Using the only video found: $InputFile"
    }
    else {
        Write-Host "  Videos found in that folder:"
        for ($i = 0; $i -lt $found.Count; $i++) {
            Write-Host ("   [{0}] {1}" -f ($i + 1), $found[$i].Name)
        }
        $pick = Read-Answer "  Type the number of the file to convert" "1"
        $index = 0
        if (-not [int]::TryParse($pick, [ref]$index) -or $index -lt 1 -or $index -gt $found.Count) {
            throw "That is not one of the numbers shown."
        }
        $InputFile = $found[$index - 1].FullName
    }
}

if (-not (Test-Path -LiteralPath $InputFile -PathType Leaf)) {
    throw "File not found: $InputFile"
}

$inputItem = Get-Item -LiteralPath $InputFile
$InputFile = $inputItem.FullName
$sizeMb = [math]::Round($inputItem.Length / 1MB, 1)
Write-Ok "  Input: $InputFile  ($sizeMb MB)"

# ----------------------------------------------------------------------
# 2. Where should the result go?
# ----------------------------------------------------------------------

$inputBase = [System.IO.Path]::GetFileNameWithoutExtension($inputItem.Name)
$defaultOutFile = Join-Path $inputItem.DirectoryName ($inputBase + "_universal.mp4")

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    Write-Step "STEP 2 of 4 - Where should the converted file go?"

    if ($script:useDialogs) {
        Write-Host "  A 'Save as' window will appear: pick the folder, type a name, click Save."
        Write-Host "  (It starts next to your original, as '$inputBase`_universal.mp4'.)"
        $picked = Show-SaveVideoDialog $defaultOutFile
        if ([string]::IsNullOrWhiteSpace($picked)) {
            Write-Warn2 "  No place was chosen - saving it next to the original instead."
            $OutputPath = $inputItem.DirectoryName
        }
        else {
            $OutputPath = $picked
        }
    }
    else {
        Write-Host "  Type a folder (e.g. D:\Cameras\fixed) or a full file name ending in .mp4."
        Write-Host "  Press Enter to save it next to the original."
        $OutputPath = Read-Answer "  Output folder or file" $inputItem.DirectoryName
    }
}

$OutputPath = Clean-Path $OutputPath
if ($OutputPath -eq "") { $OutputPath = $inputItem.DirectoryName }

# Decide: is this a folder or a file?
$looksLikeFile = $false
if ($OutputPath -match '\.mp4$') { $looksLikeFile = $true }
elseif ((Test-Path -LiteralPath $OutputPath -PathType Leaf)) { $looksLikeFile = $true }
elseif (-not (Test-Path -LiteralPath $OutputPath -PathType Container)) {
    # Not an existing folder and not ending in .mp4 -> treat as folder to create.
    $looksLikeFile = $false
}

if ($looksLikeFile) {
    $outFile = $OutputPath
    if ($outFile -notmatch '\.mp4$') { $outFile = $outFile + ".mp4" }
    $outDir = Split-Path -Parent $outFile
    if ([string]::IsNullOrWhiteSpace($outDir)) { $outDir = (Get-Location).Path }
}
else {
    $outDir = $OutputPath
    $outFile = Join-Path $outDir ($inputBase + "_universal.mp4")
}

if (-not (Test-Path -LiteralPath $outDir -PathType Container)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    Write-Host "  Created folder: $outDir"
}

$outFile = [System.IO.Path]::GetFullPath($outFile)

if ($outFile -eq $InputFile) {
    throw "The output would overwrite the original file. Pick a different name or folder."
}

if ((Test-Path -LiteralPath $outFile) -and -not $Force) {
    Write-Warn2 "  A file already exists there: $outFile"
    $yes = Read-Answer "  Overwrite it? (y/N)" "N"
    if ($yes -notmatch '^(y|yes)$') {
        throw "Stopped so the existing file is not touched."
    }
}

Write-Ok "  Output: $outFile"

# ----------------------------------------------------------------------
# 3. Where is ffmpeg?
# ----------------------------------------------------------------------

function Resolve-FFmpeg([string]$given) {
    $candidates = @()

    if (-not [string]::IsNullOrWhiteSpace($given)) {
        $g = Clean-Path $given
        if ($g -match '^"?ffmpeg(\.exe)?"?$') { $g = "ffmpeg" }
        $candidates += $g
        if (Test-Path -LiteralPath $g -PathType Container) {
            $candidates += (Join-Path $g "ffmpeg.exe")
            $candidates += (Join-Path $g "bin\ffmpeg.exe")
        }
    }
    # Sensible fallbacks: on PATH, then the usual install spots.
    $candidates += "ffmpeg"
    $candidates += "F:\ffmpeg\bin\ffmpeg.exe"
    $candidates += "$env:LOCALAPPDATA\Programs\ffmpeg\bin\ffmpeg.exe"
    $candidates += "C:\ffmpeg\bin\ffmpeg.exe"
    $candidates += "$env:ProgramFiles\ffmpeg\bin\ffmpeg.exe"

    foreach ($c in $candidates) {
        if ([string]::IsNullOrWhiteSpace($c)) { continue }
        if (Test-Path -LiteralPath $c -PathType Leaf) {
            return (Resolve-Path -LiteralPath $c).Path
        }
        $cmd = Get-Command $c -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source) { return $cmd.Source }
        if ($cmd -and $cmd.Path)   { return $cmd.Path }
    }
    return $null
}

$ffmpegExe = $null
if (-not [string]::IsNullOrWhiteSpace($FFmpegPath)) {
    $ffmpegExe = Resolve-FFmpeg $FFmpegPath
    if (-not $ffmpegExe) {
        Write-Warn2 "  Could not use that ffmpeg path: $FFmpegPath"
    }
}

$autoFf = Resolve-FFmpeg ""

if (-not $ffmpegExe) {
    Write-Step "STEP 3 of 4 - Where is ffmpeg?"

    if ($autoFf) {
        Write-Host "  One is already on this PC: $autoFf"
        Write-Host "  Choose ffmpeg.exe in the window, or just click Cancel to use that one."
    }
    else {
        Write-Host "  ffmpeg was not found on this PC automatically." -ForegroundColor Yellow
        Write-Host "  It is a free tool. Download the 'release essentials' build from:"
        Write-Host "    https://www.gyan.dev/ffmpeg/builds/    (or https://www.ffmpeg.org/download.html)"
        Write-Host "  Unzip it, then choose the ffmpeg.exe inside its bin folder."
    }

    if ($script:useDialogs) {
        $startFolder = ""
        if ($autoFf) { $startFolder = Split-Path -Parent $autoFf }
        $pickedFf = Show-FFmpegDialog $startFolder

        if (-not [string]::IsNullOrWhiteSpace($pickedFf)) {
            $ffmpegExe = Resolve-FFmpeg $pickedFf
            if (-not $ffmpegExe) {
                Write-Warn2 "  That file could not be used: $pickedFf"
            }
        }
        if (-not $ffmpegExe -and $autoFf) {
            $ffmpegExe = $autoFf
            Write-Host "  Using the one already on this PC."
        }
    }
    else {
        $hint = ""
        if ($autoFf) { $hint = $autoFf }
        $answer = Read-Answer "  ffmpeg folder or ffmpeg.exe path" $hint
        $ffmpegExe = Resolve-FFmpeg $answer
    }
}

if (-not $ffmpegExe) {
    throw "ffmpeg still not found. Install it, then run this script again and pick ffmpeg.exe in step 3."
}

Write-Ok "  ffmpeg: $ffmpegExe"

# ----------------------------------------------------------------------
# 4. Which encoder? (graphics card first, CPU as the safe fallback)
# ----------------------------------------------------------------------

# The video arguments for each encoder. Quality stays close to the -Crf you
# set, so a hardware encode looks about the same as the CPU one.
function Get-VideoArgs([string]$enc) {
    switch ($enc) {
        "qsv" {
            # Intel Quick Sync. Works on Intel HD 4600 and newer.
            return @(
                "-c:v", "h264_qsv",
                "-preset", $(if ($Preset -in @("ultrafast", "superfast", "veryfast")) { "veryfast" } else { "medium" }),
                "-global_quality", "$Crf",
                "-look_ahead", "0",
                "-profile:v", "high",
                "-level:v", "4.0",
                "-pix_fmt", "nv12"
            )
        }
        "nvenc" {
            # NVIDIA graphics cards.
            return @(
                "-c:v", "h264_nvenc",
                "-preset", "p5",
                "-tune", "hq",
                "-rc", "vbr",
                "-cq", "$Crf",
                "-b:v", "0",
                "-profile:v", "high",
                "-level:v", "4.0",
                "-pix_fmt", "yuv420p"
            )
        }
        "amf" {
            # AMD Radeon graphics cards.
            return @(
                "-c:v", "h264_amf",
                "-quality", "balanced",
                "-rc", "cqp",
                "-qp_i", "$Crf", "-qp_p", "$Crf",
                "-pix_fmt", "yuv420p"
            )
        }
        "mf" {
            # Windows Media Foundation: the built-in Windows encoder. It is
            # the most compatible hardware path but gives bigger files, so
            # it is only used when nothing else is available.
            return @(
                "-c:v", "h264_mf",
                "-rate_control", "quality",
                "-quality", "75",
                "-scenario", "archive",
                "-pix_fmt", "nv12"
            )
        }
        default {
            # The CPU encoder. Always available, best quality per file size.
            return @(
                "-c:v", "libx264",
                "-preset", $Preset,
                "-crf", "$Crf",
                "-profile:v", "high",
                "-level:v", "4.0",
                "-pix_fmt", "yuv420p"
            )
        }
    }
}

$encoderLabels = @{
    qsv   = "Intel Quick Sync (graphics card)"
    nvenc = "NVIDIA NVENC (graphics card)"
    amf   = "AMD AMF (graphics card)"
    mf    = "Windows Media Foundation (graphics card)"
    cpu   = "CPU - libx264 (always works, slower)"
}

# Try the encoder on a tiny 10-frame test clip. Returns $true only when it
# really produced a file, so a missing or broken driver is caught here
# instead of halfway through a long recording.
function Test-EncoderWorks([string]$enc) {
    $probe = Join-Path $env:TEMP ("ffmpeg_probe_" + $enc + "_" + [guid]::NewGuid().ToString("N").Substring(0, 8) + ".mp4")
    $probeArgs = @(
        "-hide_banner", "-y", "-v", "error",
        "-f", "lavfi", "-i", "testsrc=size=640x360:rate=25",
        "-frames:v", "10"
    )
    $probeArgs += (Get-VideoArgs $enc)
    $probeArgs += @($probe)

    $code = -1
    try {
        & $script:ffmpegExe @probeArgs 2>&1 | Out-Null
        $code = $LASTEXITCODE
    }
    catch {
        $code = -1
    }

    $worked = $false
    if ($code -eq 0 -and (Test-Path -LiteralPath $probe -PathType Leaf)) {
        $worked = ((Get-Item -LiteralPath $probe).Length -gt 0)
    }
    Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
    return $worked
}

$script:ffmpegExe = $ffmpegExe

$tryOrder = @()
switch ($Encoder) {
    "auto"  { $tryOrder = @("qsv", "nvenc", "amf", "mf", "cpu") }
    "cpu"   { $tryOrder = @("cpu") }
    default { $tryOrder = @($Encoder, "cpu") }
}

Write-Step "STEP 4 of 4 - Choosing an encoder"

$chosenEncoder = $null
foreach ($candidate in $tryOrder) {
    if ($candidate -eq "cpu") {
        $chosenEncoder = "cpu"
        Write-Host "  Using the CPU for this one."
        break
    }
    Write-Host "  Checking $($encoderLabels[$candidate])..." -NoNewline
    if (Test-EncoderWorks $candidate) {
        $chosenEncoder = $candidate
        Write-Ok " works."
        break
    }
    Write-Warn2 " not available on this PC."
}

if (-not $chosenEncoder) { $chosenEncoder = "cpu" }
Write-Ok "  Encoder: $($encoderLabels[$chosenEncoder])"

# ----------------------------------------------------------------------
# 5. Re-encode
# ----------------------------------------------------------------------

function Build-FFArgs([string]$enc) {
    $a = @(
        "-hide_banner",
        "-y",
        "-i", $InputFile,
        "-map", "0:v:0",          # first video stream
        "-map", "0:a?"            # all audio, if there is any
    )
    $a += (Get-VideoArgs $enc)

    # The scale line keeps the width and height even (hardware encoders
    # refuse odd numbers) and picks the pixel format each encoder wants.
    $scaleFilter = "scale=trunc(iw/2)*2:trunc(ih/2)*2:flags=lanczos"
    if ($enc -eq "qsv" -or $enc -eq "mf") {
        $a += @("-vf", "$scaleFilter,format=nv12")
    }
    else {
        $a += @("-vf", "$scaleFilter,format=yuv420p")
    }

    $a += @(
        "-c:a", "aac",            # AAC audio: plays everywhere
        "-b:a", "192k",
        "-ac", "2",
        "-ar", "48000",
        "-movflags", "+faststart",  # index at the front: instant start, streams fine
        "-tag:v", "avc1",
        "-max_muxing_queue_size", "1024",
        "-fflags", "+genpts",
        "-metadata", "title=$inputBase",
        $outFile
    )
    return $a
}

function Invoke-Encode([string]$enc) {
    $arguments = Build-FFArgs $enc
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    & $script:ffmpegExe @arguments
    $code = $LASTEXITCODE
    $sw.Stop()
    return [pscustomobject]@{ ExitCode = $code; Seconds = $sw.Elapsed.TotalSeconds }
}

Write-Step "Converting now - this can take a while for long recordings."
Write-Host "  (Leave the window open. Progress appears below.)" -ForegroundColor DarkGray
Write-Host ""

$result = Invoke-Encode $chosenEncoder

# Hardware encoders can still trip over a damaged or unusual recording.
# If that happens, redo the file on the CPU rather than giving up.
if ($result.ExitCode -ne 0 -and $chosenEncoder -ne "cpu") {
    Write-Host ""
    Write-Warn2 "The graphics card encode stopped with error code $($result.ExitCode)."
    Write-Warn2 "Redoing this file on the CPU instead - it will be slower but safe."
    Write-Host ""
    if ((Test-Path -LiteralPath $outFile) -and -not $Force) {
        Remove-Item -LiteralPath $outFile -Force -ErrorAction SilentlyContinue
    }
    $chosenEncoder = "cpu"
    $result = Invoke-Encode "cpu"
}

$exitCode = $result.ExitCode
$timerSeconds = [math]::Round($result.Seconds, 1)

if ($exitCode -ne 0) {
    Write-Host ""
    Write-Warn2 "ffmpeg stopped with error code $exitCode."
    Write-Warn2 "Common causes: the file is still being written by iVMS (re-export it),"
    Write-Warn2 "the path has a lock, or the recording is damaged. The messages above say which."
    throw "Conversion failed."
}

if (-not (Test-Path -LiteralPath $outFile -PathType Leaf)) {
    throw "ffmpeg reported success but no output file was created."
}

$outItem = Get-Item -LiteralPath $outFile
$outMb = [math]::Round($outItem.Length / 1MB, 1)

Write-Host ""
Write-Ok "Done in $timerSeconds seconds using $($encoderLabels[$chosenEncoder])."
Write-Ok "Output file: $outFile  ($outMb MB)"
Write-Host ""
Write-Host "Next steps:" -ForegroundColor Cyan
Write-Host "  - Play it in VLC or Windows Media Player to confirm it looks right."
Write-Host "  - The original file was not changed; delete it yourself if you no longer need it."
Write-Host ""

if ($Host.Name -eq "ConsoleHost") {
    $null = Read-Host "Press Enter to close"
}
