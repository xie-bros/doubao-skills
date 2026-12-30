<#
.SYNOPSIS
  video-tidy-pipeline 一条龙编排：下载 -> 转写字幕 -> 标记剪口误 -> 执行剪辑 ->
  提取 m4a -> hyperframes 动效工程 -> 渲染成片 -> pandoc 文稿归档。

.DESCRIPTION
  剪口误默认「只标记、不删除」：mark 阶段生成 cuts.json 审阅表，必须确认决策后才跑 cut。
  -AutoCut 才会把全部 pending 直接按 drop 处理（仅在用户明确授权时使用）。

.EXAMPLE
  # 在线视频一条龙（人工确认口误清单后再加 -AutoCut 重跑 cut 阶段）
  pwsh pipeline.ps1 -Stage all -Url "https://www.youtube.com/watch?v=xxxx" -OutDir .\video-work

.EXAMPLE
  # 本地视频只做转写 + 文稿
  pwsh pipeline.ps1 -Stage transcribe,doc -Input .\raw.mp4 -OutDir .\video-work
#>
param(
    [ValidateSet('download','transcribe','mark','cut','m4a','motion','render','doc','all')]
    [string[]]$Stage = @('all'),
    [string]$Url,
    [string]$Input,
    [string]$OutDir = '.\video-work',
    [string]$Model = 'small',
    [string]$Language = 'zh',
    [switch]$AutoCut,
    [ValidateSet('docx','html','pdf','plain')]
    [string]$DocFormat = 'docx'
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$SkillRoot = Split-Path $PSScriptRoot -Parent
$Scripts   = $PSScriptRoot
$OutDir    = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

function Fail($msg) { Write-Host "[FAIL] $msg" -ForegroundColor Red; exit 1 }
function Step($name) { Write-Host "`n=== [$name] ===" -ForegroundColor Cyan }
function LatestMp4($dir) {
    $f = Get-ChildItem -LiteralPath $dir -Filter *.mp4 -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $f) { Fail "目录下找不到 mp4: $dir" }
    return $f.FullName
}

$runAll = $Stage -contains 'all'
$stages = if ($runAll) { @('download','transcribe','mark','cut','m4a','motion','render','doc') } else { $Stage }

# ---------- 1. download ----------
if ($runAll -or $stages -contains 'download') {
    Step 'download (yt-dlp)'
    if (-not $Url) { Fail 'download 阶段需要 -Url' }
    yt-dlp -f 'bv*+ba/b' --merge-output-format mp4 --no-playlist `
        --write-auto-subs --sub-langs 'zh.*,en.*' -R 10 `
        -o (Join-Path $OutDir '%(title)s.%(ext)s') $Url
    if ($LASTEXITCODE -ne 0) { Fail 'yt-dlp 下载失败' }
}

$media = if ($Input) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Input) } else { LatestMp4 $OutDir }

# ---------- 2. transcribe ----------
if ($runAll -or $stages -contains 'transcribe') {
    Step 'transcribe (faster-whisper)'
    $txDir = Join-Path $OutDir 'transcript'
    uv run --with faster-whisper==1.2.1 python (Join-Path $Scripts 'transcribe.py') `
        $media --model $Model --language $Language --outdir $txDir
    if ($LASTEXITCODE -ne 0) { Fail '转写失败' }
}

$segmentsJson = Get-ChildItem -LiteralPath (Join-Path $OutDir 'transcript') -Filter *.segments.json -File |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1
$segmentsPath = if ($segmentsJson) { $segmentsJson.FullName } else { $null }

# ---------- 3. mark ----------
if ($runAll -or $stages -contains 'mark') {
    Step 'mark (标记口误，不删除)'
    if (-not $segmentsPath) { Fail '缺少 segments.json，请先跑 transcribe' }
    $markArgs = @((Join-Path $Scripts 'mark_fillers.py'), $media, '--segments', $segmentsPath,
                  '--out', (Join-Path $OutDir 'cuts.json'))
    if ($AutoCut) {
        python (Join-Path $Scripts 'mark_fillers.py') @markArgs
        $json = Get-Content (Join-Path $OutDir 'cuts.json') -Raw | ConvertFrom-Json
        $ids = ($json.candidates | Where-Object decision -eq 'pending' | ForEach-Object id) -join ','
        if ($ids) { python (Join-Path $Scripts 'mark_fillers.py') @markArgs --set "drop=$ids" }
    } else {
        python (Join-Path $Scripts 'mark_fillers.py') @markArgs
        if ($LASTEXITCODE -ne 0) { Fail '标记失败' }
        Write-Host '[WAIT] 请审阅 cuts.review.md，确认后再运行 cut 阶段（或加 -AutoCut 授权）' -ForegroundColor Yellow
    }
}

# ---------- 4. cut ----------
if ($runAll -or $stages -contains 'cut') {
    Step 'cut (ffmpeg 切片重组)'
    $cuts = Join-Path $OutDir 'cuts.json'
    if (-not (Test-Path $cuts)) { Fail '缺少 cuts.json，请先跑 mark' }
    python (Join-Path $Scripts 'apply_cuts.py') --cuts $cuts --out (Join-Path $OutDir 'cleaned.mp4')
    if ($LASTEXITCODE -ne 0) { Fail '剪辑失败' }
}

$cleaned = Join-Path $OutDir 'cleaned.mp4'
if (-not (Test-Path $cleaned)) { $cleaned = $media }

# ---------- 5. m4a ----------
if ($runAll -or $stages -contains 'm4a') {
    Step 'm4a (提取音轨供 beats/audio 分析)'
    $m4a = Join-Path $OutDir 'cleaned.m4a'
    ffmpeg -hide_banner -y -i $cleaned -vn -c:a aac -b:a 192k -ar 44100 $m4a
    if ($LASTEXITCODE -ne 0) { Fail 'm4a 提取失败' }
}

# ---------- 6. motion (hyperframes 工程) ----------
if ($runAll -or $stages -contains 'motion') {
    Step 'motion (hyperframes init)'
    $proj = Join-Path $OutDir 'hf-project'
    $m4a  = Join-Path $OutDir 'cleaned.m4a'
    $hfArgs = @('init', $proj, '-v', $cleaned, '--skip-transcribe', '--non-interactive')
    if (Test-Path $m4a) { $hfArgs += @('-a', $m4a) }
    hyperframes @hfArgs
    if ($LASTEXITCODE -ne 0) { Fail 'hyperframes init 失败' }
    Write-Host '[NEXT] 在工程内：hyperframes catalog <关键词> 找动效组件；hyperframes beats；hyperframes audio；编辑 index.html 后 render'
}

# ---------- 7. render ----------
if ($runAll -or $stages -contains 'render') {
    Step 'render (hyperframes render -> final.mp4)'
    $proj = Join-Path $OutDir 'hf-project'
    hyperframes render $proj -o (Join-Path $OutDir 'final.mp4') -f 30 -q delivery --format mp4
    if ($LASTEXITCODE -ne 0) { Fail '渲染失败' }
}

# ---------- 8. doc (pandoc 文稿归档) ----------
if ($runAll -or $stages -contains 'doc') {
    Step 'doc (pandoc 文稿归档)'
    $txt = Get-ChildItem -LiteralPath (Join-Path $OutDir 'transcript') -Filter *.txt -File |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $txt) { Fail '缺少转写 txt，请先跑 transcribe' }
    $ext = $DocFormat
    pandoc $txt.FullName -o (Join-Path $OutDir ("transcript.$ext"))
    if ($LASTEXITCODE -ne 0) { Fail 'pandoc 转换失败' }
}

Write-Host "`n[DONE] 工作目录: $OutDir" -ForegroundColor Green
