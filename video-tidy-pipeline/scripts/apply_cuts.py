#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
apply_cuts.py — 剪口误「执行剪辑」阶段。读取 cuts.json 中 decision=drop 的区间，
用 ffmpeg 切片 + concat 重组为 cleaned.mp4。只剪已确认 drop 的区间，pending/keep 全部保留。

用法：
    python apply_cuts.py --cuts cuts.json [--out cleaned.mp4] [--stream-copy] [--keep-tmp]

默认重编码（libx264 + AAC），接缝顺滑、音画同步；--stream-copy 仅用于快速预览。
"""
import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def which(name: str) -> str:
    p = shutil.which(name)
    if not p:
        print(f"[ERROR] 找不到命令 {name}", file=sys.stderr)
        sys.exit(2)
    return p


def run(cmd, capture=True):
    proc = subprocess.run(cmd, capture_output=capture, text=True,
                          encoding="utf-8", errors="replace")
    return proc


def ffprobe_duration(path: Path) -> float:
    out = run([which("ffprobe"), "-v", "error", "-show_entries", "format=duration",
               "-of", "csv=p=0", str(path)])
    try:
        return float(out.stdout.strip() or 0)
    except ValueError:
        return 0.0


def merge_drop_intervals(candidates):
    drops = sorted([(c["start"], c["end"]) for c in candidates if c["decision"] == "drop"])
    merged = []
    for s, e in drops:
        if merged and s <= merged[-1][1] + 0.05:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    return merged


def keep_intervals(duration, drops):
    keeps, cursor = [], 0.0
    for s, e in drops:
        if s > cursor:
            keeps.append((cursor, min(s, duration)))
        cursor = max(cursor, e)
    if cursor < duration:
        keeps.append((cursor, duration))
    return [(s, e) for s, e in keeps if e - s > 0.05]


def main() -> int:
    ap = argparse.ArgumentParser(description="按确认后的 cuts.json 执行剪辑")
    ap.add_argument("--cuts", required=True, help="cuts.json 路径")
    ap.add_argument("--out", default=None, help="输出 mp4，默认同目录 cleaned.mp4")
    ap.add_argument("--stream-copy", action="store_true", help="快速流复制模式（接缝可能不完美）")
    ap.add_argument("--keep-tmp", action="store_true", help="保留临时片段目录用于排查")
    args = ap.parse_args()

    cuts_path = Path(args.cuts).resolve()
    if not cuts_path.exists():
        print(f"[ERROR] cuts.json 不存在: {cuts_path}", file=sys.stderr)
        return 1
    payload = json.loads(cuts_path.read_text(encoding="utf-8"))
    media = Path(payload["media"]).resolve()
    if not media.exists():
        print(f"[ERROR] 原媒体不存在: {media}", file=sys.stderr)
        return 1

    duration = payload.get("duration") or ffprobe_duration(media)
    drops = merge_drop_intervals(payload["candidates"])
    if not drops:
        out = Path(args.out).resolve() if args.out else media.parent / "cleaned.mp4"
        shutil.copy2(media, out)
        print(f"[INFO] 无 drop 区间，直接复制 -> {out}")
        return 0

    keeps = keep_intervals(duration, drops)
    if not keeps:
        print("[ERROR] 保留区间为空，拒绝输出空文件", file=sys.stderr)
        return 1

    out = Path(args.out).resolve() if args.out else media.parent / "cleaned.mp4"
    tmpdir = Path(tempfile.mkdtemp(prefix="cut_", dir=str(media.parent)))
    parts = []

    for idx, (s, e) in enumerate(keeps):
        part = tmpdir / f"part{idx:03d}.ts"
        if args.stream_copy:
            cmd = [which("ffmpeg"), "-hide_banner", "-y", "-ss", f"{s:.3f}", "-to", f"{e:.3f}",
                   "-i", str(media), "-c", "copy", "-avoid_negative_ts", "make_zero",
                   "-f", "mpegts", str(part)]
        else:
            cmd = [which("ffmpeg"), "-hide_banner", "-y", "-ss", f"{s:.3f}", "-to", f"{e:.3f}",
                   "-i", str(media),
                   "-c:v", "libx264", "-preset", "medium", "-crf", "18",
                   "-c:a", "aac", "-b:a", "192k", "-ar", "44100",
                   "-f", "mpegts", str(part)]
        proc = run(cmd)
        if proc.returncode != 0 or not part.exists():
            print(f"[ERROR] 片段 {idx} 切片失败:\n{proc.stderr[-2000:]}", file=sys.stderr)
            return 3
        parts.append(part)

    list_file = tmpdir / "list.txt"
    list_file.write_text("\n".join(f"file '{p.as_posix()}'" for p in parts), encoding="utf-8")

    # 先尝试流复制合并；失败则重编码合并兜底
    cmd_copy = [which("ffmpeg"), "-hide_banner", "-y", "-f", "concat", "-safe", "0",
                "-i", str(list_file), "-c", "copy", str(out)]
    proc = run(cmd_copy)
    if proc.returncode != 0 or not out.exists() or ffprobe_duration(out) < 1.0:
        cmd_re = [which("ffmpeg"), "-hide_banner", "-y", "-f", "concat", "-safe", "0",
                  "-i", str(list_file),
                  "-c:v", "libx264", "-preset", "medium", "-crf", "18",
                  "-c:a", "aac", "-b:a", "192k", str(out)]
        proc2 = run(cmd_re)
        if proc2.returncode != 0:
            print(f"[ERROR] 合并失败:\n{proc2.stderr[-2000:]}", file=sys.stderr)
            return 4

    new_dur = ffprobe_duration(out)
    cut_total = sum(e - s for s, e in drops)
    print(f"[OK] 原时长 {duration:.2f}s，删除 {len(drops)} 段共 {cut_total:.2f}s，"
          f"成片 {new_dur:.2f}s")
    print(f"[OK] 输出 -> {out}")

    if not args.keep_tmp:
        shutil.rmtree(tmpdir, ignore_errors=True)
    else:
        print(f"[INFO] 临时片段保留在 {tmpdir}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
