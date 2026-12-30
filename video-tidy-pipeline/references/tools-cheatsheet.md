# 工具命令速查（本机实测参数）

> 版本基于 2026-10 本机实测；版本升级后以 `--help` 为准。详细流程见 SKILL.md，动效部分见 `hyperframes-motion.md`。

## 0. 环境总览

| 工具 | 本机状态 | 用途 | 缺失时安装 |
|---|---|---|---|
| yt-dlp | ✅ 2026.08.19 | 在线视频/字幕下载 | `uv tool install yt-dlp` |
| ffmpeg / ffprobe | ✅ 9.0.2 | 剪辑、切片、静音检测、提取音轨、烧字幕、合并 | winget install Gyan.FFmpeg |
| hyperframes | ✅ v0.8.181 | HTML 动效合成、beats 节奏检测、渲染成片 | `npm i -g hyperframes` |
| pandoc | ✅ 3.9 | 文稿 TXT/MD → DOCX/HTML/PDF | `uv tool install pypandoc-binary` 或官方安装包 |
| faster-whisper | 无全局 CLI，`uv run --with faster-whisper==1.2.1` 临时提供 ✅；ffmpeg 转 WAV + numpy 数组解码，不依赖 PyAV | 语音转写字幕 | 无需预装，脚本自举 |

调用 faster-whisper 统一前缀（1.2.1 无 CLI 入口，必须经 Python 脚本）：

```powershell
uv run --with faster-whisper==1.2.1 python <skill>\scripts\transcribe.py <media> [options]
```

## 1. yt-dlp 下载（阶段 download）

```powershell
# 最佳画质合并为 mp4，仅单条，顺带拉自动字幕
yt-dlp -f "bv*+ba/b" --merge-output-format mp4 --no-playlist `
  --write-auto-subs --sub-langs "zh.*,en.*" -R 10 `
  -o "%(title)s.%(ext)s" "<URL>"
```

常用参数：
- `-f "bv*+ba/b"`：最佳视频+最佳音频，兜底最佳单文件
- `--merge-output-format mp4`：合并容器为 mp4；`-t mp4` 是其快捷别名
- `--download-sections "*10:15-inf"`：只下载指定时间段（预裁剪可用，但本地精剪仍用 ffmpeg）
- `--sleep-interval 2 --max-sleep-interval 8`：降低请求频率防封
- `--write-subs`（平台人工字幕）与 `--write-auto-subs`（自动字幕）按需二选一或同用

## 2. ffmpeg（阶段 cut / m4a / 字幕）

### 2.1 提取 m4a 音轨（喂 hyperframes beats/audio）

```powershell
ffmpeg -hide_banner -y -i cleaned.mp4 -vn -c:a aac -b:a 192k -ar 44100 cleaned.m4a
```

### 2.2 静音检测（mark_fillers.py 内部调用，手动排查时用）

```powershell
ffmpeg -hide_banner -i media.mp4 -af "silencedetect=noise=-35dB:d=0.6" -f null -
# 从 stderr 解析 silence_start / silence_end / silence_duration
```

- `noise=-35dB`：低于该电平视为静音；嘈杂环境调到 `-30dB`，安静环境 `-40dB`
- `d=0.6`：最短连续静音秒数

### 2.3 切片 + concat 重组（apply_cuts.py 内部调用）

```powershell
# 单片段（重编码，接缝顺滑）
ffmpeg -hide_banner -y -ss 00:00:03.200 -to 00:00:18.600 -i input.mp4 `
  -c:v libx264 -preset medium -crf 18 -c:a aac -b:a 192k -ar 44100 -f mpegts part0.ts

# concat demuxer 合并（list.txt 每行：file 'part0.ts'）
ffmpeg -hide_banner -y -f concat -safe 0 -i list.txt -c copy out.mp4
# -c copy 失败（时间戳/编码不一致）时去掉 -c copy 重编码兜底
```

### 2.4 烧录硬字幕到画面

```powershell
ffmpeg -hide_banner -y -i cleaned.mp4 -vf "subtitles=transcript.srt:force_style='FontSize=18,Outline=1,Alignment=2'" final_burned.mp4
```

### 2.5 时长探测

```powershell
ffprobe -v error -show_entries format=duration -of csv=p=0 media.mp4
```

## 3. faster-whisper 转写（阶段 transcribe）

模型选择（CPU 推理，本机无 CUDA 时）：

| 模型 | 体积 | 适用 |
|---|---|---|
| tiny | ~75MB | 快速草稿、静音素材验证流程 |
| small | ~460MB | **中文口播默认推荐**，速度质量平衡 |
| medium | ~1.5GB | 长片高要求，CPU 慢 |
| large-v3 | ~3GB | 离线长片、最高准确率 |

英文内容用 `tiny.en / small.en / medium.en`；中英混说用不带 `.en` 的多语言模型 + `--language zh`。

```powershell
uv run --with faster-whisper==1.2.1 python transcribe.py input.mp4 `
  --model small --language zh --outdir transcript/
```

产物：`*.srt`（字幕）、`*.txt`（文稿源）、`*.segments.json`（段落+词级时间戳，剪口误输入）。
首次运行自动从 HuggingFace 下载模型；网络受限时先在可联网环境预热缓存。
解码路线：脚本内部调 ffmpeg 转 16kHz 单声道 PCM WAV，再读为 float32 numpy 数组送模型；不要单独安装 PyAV（av），避免版本兼容报错。

## 4. pandoc 文稿归档（阶段 doc）

> 注意：pandoc **没有 srt 输出格式**；它处理的是转写后的纯文稿（TXT/MD），不做字幕格式互转。

```powershell
pandoc transcript.txt -o transcript.docx            # 字稿归档
pandoc transcript.txt -o transcript.html --standalone --metadata title="口播文稿"
pandoc transcript.txt -o transcript.pdf --pdf-engine=xelatex   # 需 LaTeX 环境，否则用 docx/html 兜底
```

输入为 Markdown 时可加 `--reference-doc=template.docx` 套用公司/个人模板样式。

## 5. 标准文件流（工作目录布局）

```
video-work/
├── <标题>.mp4                 # download 产物
├── transcript/
│   ├── <stem>.srt             # transcribe 产物（字幕）
│   ├── <stem>.txt             # 文稿源（pandoc 输入）
│   └── <stem>.segments.json   # 结构化时间轴（mark 输入）
├── cuts.json / cuts.review.md  # mark 产物（确认协议核心）
├── cleaned.mp4 / cleaned.m4a # cut + m4a 产物
├── hf-project/                # motion 产物（hyperframes 工程）
├── final.mp4                  # render 产物
└── transcript.docx            # doc 产物
```
