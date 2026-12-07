#!/usr/bin/env python3
"""医院のHPに入っている広告用の計測タグを調べる（ブラウザ不要）。

使い方: python3 check_site_tags.py https://example-clinic.com/ [https://別ドメイン/ ...]

HPのHTMLと、その中のGoogleタグマネージャー（GTM）の設定ファイルを読み、
Meta（Facebook）ピクセル・Google広告・LINE・Yahoo!広告などのタグがあるかを出力する。
タグがある＝その媒体に広告を出している（または出していた）手がかりになる。
"""
import re
import sys
import urllib.request

UA = "Mozilla/5.0 (compatible; site-tag-check)"


def get(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=20) as r:
        return r.read().decode("utf-8", "replace")


PATTERNS = {
    "GTMコンテナ": r"GTM-[A-Z0-9]{5,}",
    "Google広告（AW-）": r"AW-[0-9]{6,}",
    "Googleアナリティクス4（G-）": r"\bG-[A-Z0-9]{8,}\b",
    "旧Googleアナリティクス（UA-）": r"UA-[0-9]+-[0-9]+",
    "Metaピクセル": r"connect\.facebook\.net|fbq\(",
    "LINEタグ": r"tr\.line\.me|line-tag|_ltq",
    "Yahoo!広告": r"yjads|ytag\(|s\.yimg\.jp/images/listing",
    "TikTokピクセル": r"analytics\.tiktok\.com",
    "Instagram": r"instagram\.com/[A-Za-z0-9_.]+",
}


def scan(text):
    out = {}
    for k, p in PATTERNS.items():
        hits = sorted(set(re.findall(p, text)))
        if hits:
            out[k] = hits[:5]
    pid = sorted(set(re.findall(r'"vtp_pixelId":"([0-9]+)"', text)))
    if pid:
        out["MetaピクセルID"] = pid
    ev = sorted(set(re.findall(r'"vtp_customEventName":"([^"]+)"', text)))
    if ev:
        out["Metaで計っている行動"] = ev
    conv = sorted(set(re.findall(r'"vtp_conversionId":"([0-9]+)"', text)))
    if conv:
        out["Google広告のコンバージョンID"] = conv
    funcs = sorted(set(re.findall(r'"function":"(__(?:awct|sp|gclidw|baut|ytag)[a-z_0-9]*)"', text)))
    if funcs:
        out["GTM内の広告系タグ"] = funcs
    return out


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    for url in sys.argv[1:]:
        print(f"== {url}")
        try:
            html = get(url)
        except Exception as e:  # noqa: BLE001
            print(f"  取得できなかった: {e}")
            continue
        res = scan(html)
        for gtm in res.get("GTMコンテナ", []):
            try:
                js = get(f"https://www.googletagmanager.com/gtm.js?id={gtm}")
                for k, v in scan(js).items():
                    if k == "GTMコンテナ":
                        continue
                    res.setdefault(k, [])
                    res[k] = sorted(set(res[k]) | set(v))
            except Exception as e:  # noqa: BLE001
                print(f"  {gtm} の中身は取得できなかった: {e}")
        if not res:
            print("  広告・解析のタグは見つからなかった")
        for k, v in res.items():
            print(f"  {k}: {', '.join(v)}")


if __name__ == "__main__":
    main()
