# HyperFrames 动效合成工作流（v0.8.181 实测）

> HyperFrames 用 HTML/CSS/JS 组合视频、音频与组件，再渲染成 MP4/WebM/MOV/GIF。
> 本流水线中它对应手写笔记的「加动效」环节，输入是 `cleaned.mp4` + `cleaned.m4a`。

## 生命周期

```
init 搭工程 → catalog/capture 选材 → beats/audio/normalize-audio 节奏响度分析
→ 编辑 index.html 排版动效 → lint/validate/check 校验 → render 出片
```

## 1. init：从素材搭工程

```powershell
hyperframes init <项目目录> -v cleaned.mp4 -a cleaned.m4a --skip-transcribe --non-interactive
```

- `-v, --video`：源视频；`-a, --audio`：音轨（MP3/WAV/M4A），供节奏分析
- `--skip-transcribe`：**本流水线必加**——转写已由 faster-whisper 完成，避免重复
- `--model small --language zh`：仅当需要 HyperFrames 内部转写时使用（依赖其自带 whisper，未预装时省略）
- `-e, --example <name>`：脚手架示例（warm-grain / swiss-grid / blank）
- `--non-interactive`：Agent/CI 环境禁用交互提示

## 2. 素材与组件

### catalog：从组件库找动效块

```powershell
hyperframes catalog crossfade --type transition          # 转场
hyperframes catalog text --tag social                   # 按标签筛
hyperframes catalog --json                              # 机器可读 JSON
```

### capture：把网页/视频清单抓成可编辑组件

```powershell
hyperframes capture https://example.com -o capture-dir --json
hyperframes capture --video --list                      # 列出工程内视频清单
```

## 3. 节奏与响度分析

### beats：检测音乐节拍

```powershell
hyperframes beats <项目目录> --json        # 写 beats/<audio>.json
```

### audio：声落地点、起音、响度、静音段

```powershell
hyperframes audio cleaned.m4a --only silence,onsets,loudness --quality local
hyperframes audio cleaned.mp4 --element audio/0 --range 12.0,18.0
```

- `--quality local`：本机信号分析，不调外部模型；`fast` 最简；`best` 可接外部 provider
- `--threshold 0.1`：起音强度地板（0–1）；`--band lo,hi` 限定频段

### normalize-audio：统一响度（口播推荐 -16 LUFS）

```powershell
hyperframes normalize-audio <项目目录> --target audio/0 --lufs -16 --write
```

## 4. 校验（render 前必过）

```powershell
hyperframes lint <项目目录> --json        # 常见错误静态检查
hyperframes validate <项目目录>           # headless Chrome 运行时校验：JS 报错、缺素材、对比度
hyperframes check <项目目录>              # lint + validate + 布局检查一站式
```

## 5. render：渲染成片

```powershell
hyperframes render <项目目录> -o final.mp4 -f 30 -q delivery --format mp4
```

关键参数：

| 参数 | 取值 / 说明 |
|---|---|
| `-f, --fps` | 24/25/30/50/60；NTSC 用 `30000/1001`；默认取工程 data-fps，否则 30 |
| `-q, --quality` | draft 快草稿；looks 默认 CRF16；delivery 高质量；standard/high 同义 |
| `--format` | `mp4`（分享首选）/ `webm` / `mov`（ProRes 4444，带透明通道）/ `gif`（15fps 为宜）/ `png-sequence` / `hls` |
| `--gpu` | GPU 编码；`--browser-gpu` 强制 Chrome WebGL 用 GPU，无独显时 `--no-browser-gpu` 走 SwiftShader |
| `-w, --workers auto` | 并行渲染进程数，每个约 256MB 内存 |
| `--variables '{"title":"标题"}'` | 注入工程变量，便于批量换文案 |
| `--batch rows.json` | 每行变量渲染一个输出（批量版本） |
| `--strict` / `--strict-all` | lint 报错即失败，适合自动化流水线 |

## 6. 常见坑

- **渲染依赖 Chrome**：`validate/render` 在 headless Chrome 中截图合成；Chrome 缺失时先补装，报错信息通常直接提示。
- **重复转写**：init 默认触发 whisper 转写；本流水线固定 `--skip-transcribe`，字幕以 transcript/*.srt 为准。
- **MOV 透明通道**：只有 mov/webm 保留 alpha；普通分享用 mp4。
- **音频先归一响度再铺画面**：口播片先 `normalize-audio --lufs -16 --write`，再让动效对齐 beats。
- **大工程内存**：`--workers auto` 在低内存机器下调小（如 2），避免 OOM。
- **调试**：`render --debug` 保留 `.debug` 中间产物；`snapshot` 截关键帧 PNG 做视觉复核。
