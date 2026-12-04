"""広告カードのスクリーンショットをOCRし、画像内の文字を judge.py の規則で判定する。
OCRは誤読が多いため、画像内の指摘は「要目視確認」として扱う。"""
import json, os, re, subprocess, sys
from concurrent.futures import ThreadPoolExecutor
from PIL import Image
sys.path.insert(0, os.path.dirname(__file__))
from judge import RULES

cap, src, dst = sys.argv[1], sys.argv[2], sys.argv[3]
shots = os.path.join(cap, "creatives")
CRE = {}
for f in sorted(os.listdir(shots)):
    if f.endswith(".jpg"): CRE.setdefault(f.split("_")[0], []).append(f)
OCR_RULES = {"比較優良","著名人","虚偽","体験談","費用強調・キャンペーン","物品等による誘引","販売名の表示","未承認・適応外の可能性","ビフォーアフター"}
cache_p = os.path.join(shots, "_ocr.json")
cache = json.load(open(cache_p)) if os.path.exists(cache_p) else {}

def ocr(f):
    i = f[:-4]
    if i in cache: return i, cache[i]
    im = Image.open(os.path.join(shots, f)).convert("L"); w, h = im.size
    im = im.resize((w*2, h*2), Image.LANCZOS)
    tmp = f"/tmp/ocr_{i}.png"; im.save(tmp)
    out = subprocess.run(["tesseract", tmp, "-", "-l", "jpn", "--psm", "11"], capture_output=True, text=True, env={**os.environ, "OMP_THREAD_LIMIT": "1"}, timeout=120).stdout
    os.remove(tmp)
    return i, re.sub(r"\s+", " ", out).strip()

rows = json.load(open(src))
files = [f for fs in CRE.values() for f in fs]
with ThreadPoolExecutor(4) as ex:
    for i, t in ex.map(ocr, files): cache[i] = t
json.dump(cache, open(cache_p, "w"), ensure_ascii=False)

for r in rows:
    r["card"] = f'img/cards/{r["id"]}.jpg' if os.path.exists(os.path.join(cap, "cards", r["id"] + ".jpg")) else None
    r["creatives"] = [f"img/creatives/{f}" for f in CRE.get(r["id"], [])]
    r["image"] = r["creatives"][0] if r["creatives"] else r["card"]
    r["ocr"] = " / ".join(cache.get(f[:-4], "") for f in CRE.get(r["id"], []))
    r["video"] = "この動画の再生で" in r["text"]
    r["text"] = r["text"].replace("この動画の再生で何らかのエラーが発生しました。 詳しくはこちら", "").strip()
    if not r["medical"] or not r["ocr"]: continue
    t = r["ocr"].replace(" ", "")
    have = {h["rule"] for h in r["hits"]}
    for rid, sev, pat, law, quote in RULES:
        if rid not in OCR_RULES or rid in have: continue
        m = re.search(pat, t)
        if m:
            r["hits"].append({"rule": rid, "sev": "中", "match": "画像内（OCR）:" + m.group(0), "law": law, "quote": quote, "ocr": True})
    if r["level"] == "目立った問題表現なし" and r["hits"]:
        r["level"] = "要確認"
json.dump(rows, open(dst, "w"), ensure_ascii=False, indent=1)
from collections import Counter
print(len(cache), len(CRE), Counter(r["level"] for r in rows), sum(1 for r in rows for h in r["hits"] if h.get("ocr")))
