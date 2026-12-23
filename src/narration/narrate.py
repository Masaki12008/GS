"""配布用短縮版のページ画像に、機械の声の読み上げを付けて動画（MP4）にする。
使い方：python3 src/narration/narrate.py [最初のページ] [最後のページ]（全ページは 1 21）
  入力：output/若穂地区_住民説明会資料_配布用短縮版.pdf、docs/音声説明_原稿.md（「## Nページ」ごとの文）
  出力：output/音声説明_配布用短縮版.mp4（ページを絞ったときは _p1-3 のように付く）
必要なもの：pip install pyopenjtalk、ffmpeg、pdftoppm、HTS Voice "Mei"（環境変数 MEI_VOICE に mei_normal.htsvoice のパス）
音声：Open JTalk、HTS Voice "Mei"（Copyright (c) 2009-2018 Nagoya Institute of Technology, CC BY 3.0）"""
import os, re, sys, subprocess, tempfile, wave
import numpy as np
import pyopenjtalk

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
PDF = os.path.join(ROOT, "output/若穂地区_住民説明会資料_配布用短縮版.pdf")
SCRIPT = os.path.join(ROOT, "docs/音声説明_原稿.md")
VOICE = os.environ.get("MEI_VOICE", "")
SPEED = float(os.environ.get("SPEED", "1.1"))

# 読み間違えやすい言葉の読み（左を右に置き換えてから読ませる。画面の文字は変わらない）
READ = [("小中一貫", "しょうちゅういっかん"), ("中1ギャップ", "ちゅういちギャップ"), ("川田", "かわだ"),
        ("⇔", "と"), ("〜", "から"), ("、、", "、")]

def pages(path):
    txt = open(path, encoding="utf-8").read()
    out = {}
    for m in re.finditer(r"^## (\d+)ページ[^\n]*\n(.*?)(?=^## |\Z)", txt, re.S | re.M):
        body = re.sub(r"【[^】]*】", "", m.group(2))
        lines = [l.strip() for l in body.splitlines() if l.strip() and not l.startswith(("---", "- ", "#"))]
        out[int(m.group(1))] = lines
    return out

def speak(eng, lines):
    sr = eng.get_sampling_frequency()
    parts = []
    for line in lines:
        for a, b in READ:
            line = line.replace(a, b)
        for sent in [s for s in re.split(r"(?<=[。！？])", line) if s.strip()]:
            x = eng.synthesize(pyopenjtalk.extract_fullcontext(sent))
            parts += [x, np.zeros(int(sr * 0.35))]
        parts.append(np.zeros(int(sr * 0.3)))
    y = np.concatenate(parts) if parts else np.zeros(sr)
    return np.clip(y * 1.6, -32768, 32767).astype(np.int16), sr

def main():
    first = int(sys.argv[1]) if len(sys.argv) > 1 else 1
    last = int(sys.argv[2]) if len(sys.argv) > 2 else 21
    if not VOICE or not os.path.exists(VOICE):
        sys.exit("MEI_VOICE に mei_normal.htsvoice のパスを入れてください")
    eng = pyopenjtalk.HTSEngine(VOICE.encode())
    eng.set_speed(SPEED)
    text = pages(SCRIPT)
    suffix = "" if (first, last) == (1, 21) else f"_p{first}-{last}"
    out = os.path.join(ROOT, f"output/音声説明_配布用短縮版{suffix}.mp4")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run(["pdftoppm", "-png", "-r", "144", "-f", str(first), "-l", str(last), PDF, f"{d}/pg"], check=True)
        segs = []
        for n in range(first, last + 1):
            img = next(f for f in sorted(os.listdir(d)) if re.fullmatch(rf"pg-0*{n}\.png", f))
            y, sr = speak(eng, text.get(n, []))
            pad = np.zeros(int(sr * 0.8), dtype=np.int16)
            y = np.concatenate([pad, y, pad])
            wav = f"{d}/a{n}.wav"
            with wave.open(wav, "wb") as w:
                w.setnchannels(1); w.setsampwidth(2); w.setframerate(sr); w.writeframes(y.tobytes())
            seg = f"{d}/s{n}.mp4"
            subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-loop", "1", "-framerate", "2", "-i", f"{d}/{img}", "-i", wav,
                            "-vf", "scale=1920:1080:force_original_aspect_ratio=decrease,pad=1920:1080:(ow-iw)/2:(oh-ih)/2:white,format=yuv420p",
                            "-c:v", "libx264", "-tune", "stillimage", "-r", "2", "-c:a", "aac", "-b:a", "128k", "-ar", "48000", "-shortest", seg], check=True)
            segs.append(seg)
            print(f"{n}ページ {len(y) / sr:.0f}秒")
        with open(f"{d}/list.txt", "w") as f:
            f.writelines(f"file '{s}'\n" for s in segs)
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", f"{d}/list.txt", "-c", "copy",
                        "-metadata", "comment=音声：Open JTalk、HTS Voice Mei（Copyright (c) 2009-2018 Nagoya Institute of Technology, CC BY 3.0）", out], check=True)
    print("ok", out)

if __name__ == "__main__":
    main()
