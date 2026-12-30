---
name: video-tidy-pipeline
description: "口播/教程/长视频精加工一条龙流水线：yt-dlp 下载在线视频 → faster-whisper 语音转写字幕（SRT/TXT/时间轴 JSON）→ 自动标记口误、口头禅与停顿静音，经确认后用 ffmpeg 切片重组剪掉 → 提取 m4a 音轨 → hyperframes 加动效合成并渲染 MP4 成片 → pandoc 把文稿归档为 DOCX/HTML/PDF。当用户需要：下载网页视频、语音转写/生成字幕、剪口误、删口头禅（嗯呃那个就是然后）和长停顿、去除废话片段、视频切片拼接、给视频加动效或节拍画面、把转写文稿整理成文档、短视频二次加工、或点名使用 yt-dlp / faster-whisper / ffmpeg / hyperframes / pandoc 完成视频后处理时使用。"
---

# 视频精加工流水线（下载 → 转写 → 剪口误 → 动效 → 成片 + 文稿）

## Overview

把原始口播、教程、长直播或录播加工成干净成片与配套文稿：自动识别口头禅和停顿，**先标记、经用户确认后才剪辑**；动效环节用 HyperFrames 基于节拍组装画面，最后渲染成片并归档文稿。

脚本目录：`scripts/`；详细参数速查：`references/tools-cheatsheet.md`；动效流程：`references/hyperframes-motion.md`。

## 环境前置（先自检再动手）

```powershell
yt-dlp --version; ffmpeg -version | Select-Object -First 1; hyperframes --version; pandoc --version | Select-Object -First 1
```

| 组件 | 状态要求 | 缺失处理 |
|---|---|---|
| yt-dlp | 已装 | `uv tool install yt-dlp` |
| ffmpeg / ffprobe | 已装（含 silencedetect、subtitles、concat） | winget install Gyan.FFmpeg |
| hyperframes | 已装 | `npm i -g hyperframes` |
| pandoc | 已装 | 官方安装包或 `uv tool install pypandoc-binary` |
| faster-whisper | 无需全局安装，转写脚本统一用 `uv run --with faster-whisper==1.2.1` 临时提供；音频由 ffmpeg 转 16k 单声道 WAV 后以 numpy 数组送入模型，不依赖 PyAV 版本 | 断网环境先预热模型缓存 |

纯 Python 剪辑脚本（mark_fillers.py / apply_cuts.py）只用标准库，本机 `python` 直接运行；transcribe.py 依赖 numpy（随 faster-whisper 自动装入 uv 环境）。

## 流水线总览

| # | 阶段 | 实现 | 产物 | 是否需确认 |
|---|---|---|---|---|
| 1 | download | yt-dlp | 源 mp4 + 平台字幕 | 否 |
| 2 | transcribe | transcribe.py（faster-whisper） | srt / txt / segments.json | 否 |
| 3 | mark | mark_fillers.py | cuts.json + cuts.review.md | **是（核心确认点）** |
| 4 | cut | apply_cuts.py（ffmpeg） | cleaned.mp4 | 仅执行已确认 drop |
| 5 | m4a | ffmpeg 提取音轨 | cleaned.m4a | 否 |
| 6 | motion | hyperframes init + 选材/节奏分析 | hf-project 工程 | 否（编排内编辑） |
| 7 | render | hyperframes render | final.mp4 | 否 |
| 8 | doc | pandoc | transcript.docx/html/pdf | 否 |

工作目录统一结构见 `references/tools-cheatsheet.md` 第 5 节。

## 分阶段操作

> 推荐逐阶段调用（确认点可控）；`scripts/pipeline.ps1 -Stage all` 仅在用户明确授权全自动时使用，且默认仍不自动剪口误。

### 1. download — 下载源视频

```powershell
yt-dlp -f "bv*+ba/b" --merge-output-format mp4 --no-playlist `
  --write-auto-subs --sub-langs "zh.*,en.*" -R 10 `
  -o ".\video-work\%(title)s.%(ext)s" "<URL>"
```

本地已有素材则跳过本阶段，直接把文件路径作为后续 `--Input`。

### 2. transcribe — 转写字幕

```powershell
uv run --with faster-whisper==1.2.1 python scripts\transcribe.py "<媒体文件>" `
  --model small --language zh --outdir .\video-work\transcript
```

- 中文口播默认 `small`；快速验证流程用 `tiny`；高要求长片用 `medium/large-v3`；英文加 `.en` 后缀。
- 产物：`<stem>.srt`（字幕）、`<stem>.txt`（文稿源）、`<stem>.segments.json`（段落 + 词级时间戳）。

### 3. mark — 标记口误与停顿（只标记不删除）

```powershell
python scripts\mark_fillers.py "<媒体文件>" --segments .\video-work\transcript\<stem>.segments.json `
  --out .\video-work\cuts.json
```

判定规则（保守，宁漏勿删）：
- `filler-prefix`：段首口头禅（嗯/呃/那个/就是/然后…）的词级子区间
- `filler-segment`：整段几乎只剩口头禅且时长 ≤3s
- `pause`：0.6s–2.5s 的静音停顿；超过 2.5s 不自动建议（可能是换气或转场）

可调阈值：`--silence-db -35 --silence-min 0.6 --pause-max 2.5`。

### 4. cut — 执行已确认剪辑

确认决策后更新 cuts.json，再执行：

```powershell
# 用户确认哪些删、哪些留后（示例：删 1、3、5，保留 2）
python scripts\mark_fillers.py "<媒体文件>" --segments <segments.json> `
  --out .\video-work\cuts.json --set drop=1,3,5 --set keep=2

python scripts\apply_cuts.py --cuts .\video-work\cuts.json --out .\video-work\cleaned.mp4
```

- 默认重编码（libx264 CRF18 + AAC 192k），接缝顺滑音画同步；`--stream-copy` 仅用于快速预览。
- 只剪 `decision=drop`；`pending` / `keep` 全部保留。

### 5. m4a — 提取音轨供动效节奏分析

```powershell
ffmpeg -hide_banner -y -i .\video-work\cleaned.mp4 -vn -c:a aac -b:a 192k -ar 44100 .\video-work\cleaned.m4a
```

### 6. motion — HyperFrames 动效工程

```powershell
hyperframes init .\video-work\hf-project -v .\video-work\cleaned.mp4 `
  -a .\video-work\cleaned.m4a --skip-transcribe --non-interactive
```

随后按 `references/hyperframes-motion.md`：`catalog` 选组件 → `beats` / `audio` 分析节奏响度 → 必要时 `normalize-audio --lufs -16 --write` → 编辑 index.html → `lint` / `validate` / `check` 校验。

### 7. render — 渲染成片

```powershell
hyperframes render .\video-work\hf-project -o .\video-work\final.mp4 -f 30 -q delivery --format mp4
```

透明通道素材用 `--format mov`；轻量展示用 `gif`（15fps）。

### 8. doc — 文稿归档（pandoc）

```powershell
pandoc .\video-work\transcript\<stem>.txt -o .\video-work\transcript.docx
```

pandoc 无 SRT 输出格式；它处理的是转写文稿（TXT/MD → DOCX/HTML/PDF），字幕文件本身不经过 pandoc。

## 剪口误确认协议（强制流程）

1. mark 阶段只生成候选，**不得自动进入剪辑**。
2. 把 `cuts.review.md` 的候选摘要（时间码、理由、文本预览、条数与总时长）呈现给用户确认。
3. 用户逐条或批量确认后，用 `--set drop=id` / `--set keep=id` 更新；无法判断的候选按 `keep` 处理。
4. 只有 cuts.json 中 `decision=drop` 的区间会被 apply_cuts.py 删除；执行后报告「原时长 / 删除总时长 / 成片时长」。
5. 用户要求全自动时（明确授权），pipeline.ps1 加 `-AutoCut` 才会把 pending 全部按 drop 处理；默认关闭。

## 常见独立任务（跳过其余阶段）

- **只下载在线视频**：阶段 1 命令，按需 `--write-subs --sub-langs zh.*`。
- **只转写字幕稿**：阶段 2 命令；要硬字幕加烧录命令（见 cheatsheet 2.4）。
- **只整理文稿**：阶段 8；MD 输入可套 `--reference-doc` 模板。
- **只加动效渲染**：准备好 mp4（必要时 m4a）→ 阶段 6 → 7。
- **只做静音停顿清理**：跳过 transcribe，直接用 `hyperframes audio <file> --only silence --quality local` 或 silencedetect 出区间后人工确认，再 apply_cuts。

## 编排脚本（批量入口）

```powershell
# 全自动（含授权自动剪口误时才加 -AutoCut）
pwsh scripts\pipeline.ps1 -Stage all -Url "<URL>" -OutDir .\video-work

# 本地素材：仅转写 + 文稿
pwsh scripts\pipeline.ps1 -Stage transcribe,doc -Input .\raw.mp4 -OutDir .\video-work
```

## 故障排查

- **模型下载慢/失败**：先 `--model tiny` 跑通流程；模型缓存目录在用户目录 HuggingFace 缓存，可换网络预热。
- **出现 PyAV/av 版本报错（`open() got an unexpected keyword argument 'metadata_errors'`）**：本脚本已改用 ffmpeg 解码 + numpy 数组输入，不要再 `pip install av` 或固定 av 版本；确认调用的是本 skill 的 transcribe.py，且命令为 `uv run --with faster-whisper==1.2.1`。
- **concat 合并失败或时长对不上**：apply_cuts 已内置 copy→重编码兜底；仍失败时检查源文件编码是否混杂，统一重编码后重试。
- **HyperFrames render 报 Chrome 相关错误**：本机补装 Chrome；低内存加 `-w 1`；WebGL 异常加 `--no-browser-gpu`。
- **切缝卡顿/黑帧**：不要用 `--stream-copy` 出正式版；默认重编码即可消除关键帧接缝。
- **pandoc 转 PDF 失败**：本机无 LaTeX 时改用 docx/html 输出，不要反复尝试 pdf。
- **字幕时间轴偏移**：确认剪辑（cut）完成后再重新 transcribe 或对 srt 做时间平移；先剪后转写可避免重对齐。
