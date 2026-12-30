#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
transcribe.py — 用 faster-whisper 把音视频转写为 SRT 字幕 + 纯文本 + 结构化 segments.json。

统一调用方式（依赖由 uv 临时提供，无需全局安装）：
    uv run --with faster-whisper==1.2.1 python transcribe.py INPUT [options]

音频解码不依赖 PyAV（规避 av 版本兼容问题）：先由本机 ffmpeg 转成 16kHz 单声道
PCM WAV，再读成 numpy float32 数组送入模型；因此只要 ffmpeg 在 PATH 即可。

产物（写入 --outdir，默认与输入同目录的 transcript/ 子目录）：
    <stem>.srt            带时间轴字幕，可直接烧录或预览
    <stem>.txt            纯文本文稿（pandoc 转 docx/html 的源文件）
    <stem>.segments.json  段落与词级时间戳，供 mark_fillers.py 剪口误使用

模型选择（CPU 推理，本机无 GPU 时）：
    tiny    ~75MB   快速草稿，准确率一般
    small   ~460MB  中文口播推荐，速度/质量平衡（默认）
    medium  ~1.5GB  准确率高，CPU 较慢
    large-v3 ~3GB   最高准确率，CPU 仅适合离线长片
英文内容改用 tiny.en / small.en / medium.en，识别更稳。
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import wave
from pathlib import Path

SAMPLE_RATE = 16000


def hmsm(seconds: float) -> str:
    """秒 -> SRT 时间码 HH:MM:SS,mmm"""
    if seconds < 0:
        seconds = 0.0
    ms = int(round(seconds * 1000))
    h, ms = divmod(ms, 3600_000)
    m, ms = divmod(ms, 60_000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def load_audio_16k(path: Path):
    """ffmpeg -> 16kHz mono PCM s16le WAV -> numpy float32 数组；绕开 PyAV。"""
    try:
        import numpy as np
    except ImportError:
        print("[ERROR] 缺少 numpy，请用 uv run 环境运行（见文件头调用方式）", file=sys.stderr)
        sys.exit(2)

    ffmpeg = shutil.which("ffmpeg")
    if not ffmpeg:
        print("[ERROR] 找不到 ffmpeg（音频解码需要）", file=sys.stderr)
        sys.exit(2)

    fd, tmp_wav = tempfile.mkstemp(suffix=".wav")
    os.close(fd)
    try:
        proc = subprocess.run(
            [ffmpeg, "-hide_banner", "-y", "-i", str(path),
             "-ar", str(SAMPLE_RATE), "-ac", "1", "-acodec", "pcm_s16le",
             "-f", "wav", tmp_wav],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            print(f"[ERROR] ffmpeg 解码失败:\n{proc.stderr[-1500:]}", file=sys.stderr)
            sys.exit(3)
        with wave.open(tmp_wav, "rb") as w:
            raw = w.readframes(w.getnframes())
        audio = np.frombuffer(raw, dtype=np.int16).astype(np.float32) / 32768.0
        return audio
    finally:
        try:
            os.unlink(tmp_wav)
        except OSError:
            pass


def main() -> int:
    ap = argparse.ArgumentParser(description="faster-whisper 转写：SRT + TXT + segments.json")
    ap.add_argument("input", help="音视频文件路径（mp4/mov/webm/m4a/mp3/wav 等）")
    ap.add_argument("--model", default="small",
                    help="tiny|small|medium|large-v3（英文加 .en 后缀），默认 small")
    ap.add_argument("--language", default="zh", help="语言代码，默认 zh；英文 en")
    ap.add_argument("--outdir", default=None, help="输出目录，默认 <输入目录>/transcript")
    ap.add_argument("--device", default="cpu", choices=["cpu", "cuda"])
    ap.add_argument("--compute-type", default=None,
                    help="CPU 默认 int8；cuda 可选 float16")
    ap.add_argument("--vad-filter", action="store_true", default=True,
                    help="启用 VAD 过滤静音段（默认开）")
    ap.add_argument("--no-vad-filter", dest="vad_filter", action="store_false")
    args = ap.parse_args()

    src = Path(args.input).resolve()
    if not src.exists():
        print(f"[ERROR] 输入文件不存在: {src}", file=sys.stderr)
        return 1

    outdir = Path(args.outdir).resolve() if args.outdir else src.parent / "transcript"
    outdir.mkdir(parents=True, exist_ok=True)
    stem = src.stem

    try:
        from faster_whisper import WhisperModel
    except ImportError:
        print(
            "[ERROR] 未安装 faster-whisper。请用 uv 临时环境运行：\n"
            f'  uv run --with faster-whisper==1.2.1 python "{Path(__file__).resolve()}" '
            f'"{src}" --model {args.model} --language {args.language}',
            file=sys.stderr,
        )
        return 2

    audio = load_audio_16k(src)
    audio_duration = len(audio) / SAMPLE_RATE

    compute_type = args.compute_type or ("float16" if args.device == "cuda" else "int8")
    print(f"[INFO] 加载模型 {args.model}（device={args.device}, compute={compute_type}），首次运行自动下载…")
    model = WhisperModel(args.model, device=args.device, compute_type=compute_type)

    segments_iter, info = model.transcribe(
        audio,
        language=args.language,
        word_timestamps=True,
        vad_filter=args.vad_filter,
        vad_parameters=dict(min_silence_duration_ms=500),
    )

    srt_lines = []
    txt_lines = []
    seg_records = []
    seg_count = 0
    for seg in segments_iter:
        seg_count += 1
        text = (seg.text or "").strip()
        words = []
        if getattr(seg, "words", None):
            for w in seg.words:
                words.append({"start": round(w.start, 3), "end": round(w.end, 3),
                              "word": (w.word or "").strip()})
        seg_records.append({
            "id": seg_count,
            "start": round(seg.start, 3),
            "end": round(seg.end, 3),
            "text": text,
            "avg_logprob": round(seg.avg_logprob, 4) if seg.avg_logprob is not None else None,
            "words": words,
        })
        srt_lines.append(f"{seg_count}\n{hmsm(seg.start)} --> {hmsm(seg.end)}\n{text}\n")
        txt_lines.append(text)

    srt_path = outdir / f"{stem}.srt"
    txt_path = outdir / f"{stem}.txt"
    json_path = outdir / f"{stem}.segments.json"

    srt_path.write_text("\n".join(srt_lines), encoding="utf-8")
    txt_path.write_text("\n\n".join(txt_lines), encoding="utf-8")
    json_path.write_text(json.dumps({
        "source": str(src),
        "language": args.language,
        "model": args.model,
        "duration": round(getattr(info, "duration", None) or audio_duration, 3),
        "segments": seg_records,
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"[OK] 段落数={seg_count}  音频时长={audio_duration:.1f}s")
    print(f"[OK] SRT  -> {srt_path}")
    print(f"[OK] TXT  -> {txt_path}")
    print(f"[OK] JSON -> {json_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
