#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mark_fillers.py — 剪口误「只标记、不删除」阶段。

输入：
    1) 视频/音频文件（用于 ffmpeg silencedetect 静音检测 + ffprobe 时长）
    2) <stem>.segments.json（transcribe.py 产出，含词级时间戳）

输出：
    cuts.json         候选删除区间，每条带 decision=pending/keep/drop，供人工确认
    cuts.review.md   人类可读审阅表（时间码、理由、文本预览）

判定规则（保守，宁可漏标不可误删实义内容）：
    filler-prefix  段首口头禅（嗯/呃/那个/就是/然后…）对应的词级时间区间
    filler-segment  整段几乎只由口头禅/语气词构成且时长较短
    pause           过长停顿静音（默认 0.6s ~ 2.5s）

确认方式（确认后再由 apply_cuts.py 执行剪辑）：
    python mark_fillers.py media.mp4 --segments segments.json --set drop=1,3 --set keep=2
不带 --set 时全部保持 pending，只生成审阅表，绝不自动删除。
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

# 保守词表：只含语气词/口头禅；实义连接词（然后/其实/反正）仅在整段几乎全是它时才命中
FILLER_WORDS = [
    "嗯嗯", "嗯哼", "就是说呢", "就是说", "你知道吧", "怎么说呢", "怎么讲",
    "那个那个", "就是就是", "然后然后", "这样子", "是这样", "话说回来",
    "嗯", "呃", "额", "啊", "哦", "噢", "唉", "诶", "那个", "这个", "就是",
    "然后", "对吧", "是吧", "你知道", "其实", "反正", "对了", "那种", "这种",
]
PUNCT_RE = re.compile(r"[，。！？、；：…—~“”‘’（）()\[\]!?.,:;\"'\\\s\-]")


def clean(text: str) -> str:
    return PUNCT_RE.sub("", text or "")


def which(name: str) -> str:
    p = shutil.which(name)
    if not p:
        print(f"[ERROR] 找不到命令 {name}，请先安装并加入 PATH", file=sys.stderr)
        sys.exit(2)
    return p


def ffprobe_duration(media: Path) -> float:
    try:
        out = subprocess.run(
            [which("ffprobe"), "-v", "error", "-show_entries", "format=duration",
             "-of", "csv=p=0", str(media)],
            capture_output=True, text=True, check=True)
        return float(out.stdout.strip() or 0)
    except Exception:
        return 0.0


def detect_silence(media: Path, noise_db: float, min_dur: float):
    """返回 [(start, end, duration), ...]"""
    cmd = [which("ffmpeg"), "-hide_banner", "-i", str(media),
           "-af", f"silencedetect=noise={noise_db}dB:d={min_dur}", "-f", "null", "-"]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    log = proc.stderr
    starts = [float(m) for m in re.findall(r"silence_start:\s*([0-9.]+)", log)]
    ends = [float(m) for m in re.findall(r"silence_end:\s*([0-9.]+)", log)]
    durations = [float(m) for m in re.findall(r"silence_duration:\s*([0-9.]+)", log)]
    intervals = []
    for i, s in enumerate(starts):
        e = ends[i] if i < len(ends) else s + (durations[i] if i < len(durations) else 0)
        intervals.append((round(s, 3), round(e, 3), round(e - s, 3)))
    return intervals


def prefix_filler_span(words):
    """取段首连续口头禅词区间；返回 (start, end, matched_text) 或 None。"""
    span_start = None
    span_end = None
    matched = []
    for w in words:
        token = clean(w["word"])
        if not token:
            continue
        hit = None
        for fw in FILLER_WORDS:
            if token == fw or token.startswith(fw):
                hit = fw
                break
        if hit:
            if span_start is None:
                span_start = w["start"]
            span_end = w["end"]
            matched.append(w["word"].strip())
        else:
            break
    if span_start is not None and span_end is not None:
        return span_start, span_end, "".join(matched)
    return None


def merge_candidates(cands, gap=0.15):
    cands = sorted(cands, key=lambda c: c["start"])
    merged = []
    for c in cands:
        if merged and c["start"] - merged[-1]["end"] <= gap:
            m = merged[-1]
            m["end"] = max(m["end"], c["end"])
            m["reasons"].append(c["reason"])
            if c.get("text"):
                m["text"] = (m["text"] + " / " + c["text"]).strip(" /")
        else:
            c["reasons"] = [c.pop("reason")]
            merged.append(c)
    return merged


def tc(seconds: float) -> str:
    m, s = divmod(seconds, 60)
    h, m = divmod(m, 60)
    return f"{int(h):02d}:{int(m):02d}:{s:05.2f}"


def main() -> int:
    ap = argparse.ArgumentParser(description="静音 + 口头禅候选标记（不删除）")
    ap.add_argument("media", help="视频/音频文件")
    ap.add_argument("--segments", required=True, help="transcribe.py 产出的 segments.json")
    ap.add_argument("--out", default=None, help="cuts.json 输出路径，默认同目录 cuts.json")
    ap.add_argument("--silence-db", type=float, default=-35.0, help="静音阈值 dB，默认 -35")
    ap.add_argument("--silence-min", type=float, default=0.6, help="最短停顿秒数，默认 0.6")
    ap.add_argument("--pause-max", type=float, default=2.5, help="超过该长度的停顿不建议自动剪（换气/转场），默认 2.5")
    ap.add_argument("--set", action="append", default=[],
                    help="确认决策，格式 drop=1,3 或 keep=2；可多次传入")
    args = ap.parse_args()

    media = Path(args.media).resolve()
    seg_path = Path(args.segments).resolve()
    if not media.exists():
        print(f"[ERROR] 媒体不存在: {media}", file=sys.stderr)
        return 1
    if not seg_path.exists():
        print(f"[ERROR] segments.json 不存在: {seg_path}", file=sys.stderr)
        return 1

    data = json.loads(seg_path.read_text(encoding="utf-8"))
    duration = ffprobe_duration(media) or data.get("duration", 0)
    cands = []

    # 1) 语音段内的口头禅候选
    for seg in data.get("segments", []):
        text = seg.get("text", "")
        words = seg.get("words") or []
        cleaned = clean(text)
        # 段级：整段去标点后只剩口头禅
        residual = cleaned
        for fw in FILLER_WORDS:
            residual = residual.replace(fw, "")
        if cleaned and len(residual) <= 1 and seg["end"] - seg["start"] <= 3.0:
            cands.append({"start": seg["start"], "end": seg["end"],
                          "reason": "filler-segment", "text": text.strip()})
            continue
        # 前缀词级：段首口头禅子区间
        if words:
            pf = prefix_filler_span(words)
            if pf and pf[1] - pf[0] <= 2.0:
                cands.append({"start": pf[0], "end": pf[1],
                              "reason": "filler-prefix", "text": pf[2]})

    # 2) 静音停顿候选
    for s, e, d in detect_silence(media, args.silence_db, args.silence_min):
        if args.silence_min <= d <= args.pause_max:
            cands.append({"start": s, "end": e, "reason": "pause", "text": f"静音 {d:.2f}s"})

    merged = merge_candidates(cands)
    candidates = []
    for i, c in enumerate(merged, start=1):
        candidates.append({
            "id": i,
            "start": round(c["start"], 3),
            "end": round(c["end"], 3),
            "duration": round(c["end"] - c["start"], 3),
            "reasons": sorted(set(c["reasons"])),
            "text": c.get("text", "")[:60],
            "decision": "pending",
        })

    # 3) 应用确认决策
    drop_ids, keep_ids = set(), set()
    for spec in args.set:
        key, _, val = spec.partition("=")
        ids = {int(x) for x in val.split(",") if x.strip()}
        if key == "drop":
            drop_ids |= ids
        elif key == "keep":
            keep_ids |= ids
    for c in candidates:
        if c["id"] in drop_ids:
            c["decision"] = "drop"
        elif c["id"] in keep_ids:
            c["decision"] = "keep"

    out_path = Path(args.out).resolve() if args.out else media.parent / "cuts.json"
    payload = {
        "media": str(media),
        "duration": round(duration, 3),
        "rules": {"silence_db": args.silence_db, "silence_min": args.silence_min,
                  "pause_max": args.pause_max},
        "candidates": candidates,
    }
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # 审阅表
    review = ["# 剪口误审阅表（确认后用 --set drop=id 或 keep=id 更新决策）\n",
              f"- 媒体：`{media.name}`　总时长：{duration:.2f}s　候选 {len(candidates)} 条\n",
              "| ID | 时间码 | 时长 | 理由 | 文本/说明 | 决策 |",
              "|----|--------|------|------|-----------|------|"]
    reason_cn = {"filler-prefix": "段首口头禅", "filler-segment": "整段口头禅", "pause": "停顿静音"}
    for c in candidates:
        reasons = "、".join(reason_cn.get(r, r) for r in c["reasons"])
        review.append(f"| {c['id']} | {tc(c['start'])}–{tc(c['end'])} | {c['duration']:.2f}s | "
                      f"{reasons} | {c['text']} | {c['decision']} |")
    review_path = out_path.with_suffix(".review.md")
    review_path.write_text("\n".join(review), encoding="utf-8")

    drop_n = sum(1 for c in candidates if c["decision"] == "drop")
    pending_n = sum(1 for c in candidates if c["decision"] == "pending")
    print(f"[OK] 候选 {len(candidates)} 条；已标记 drop={drop_n}，pending={pending_n}")
    print(f"[OK] cuts.json -> {out_path}")
    print(f"[OK] 审阅表     -> {review_path}")
    if pending_n:
        print("[NEXT] 请审阅后执行：python mark_fillers.py <media> --segments <segments.json> "
              "--set drop=<id...> --set keep=<id...>，再运行 apply_cuts.py")
    return 0


if __name__ == "__main__":
    sys.exit(main())
