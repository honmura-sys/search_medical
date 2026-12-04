"""判定済みJSONから診療科別の一覧Excelを作る。"""
import json, sys
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
sys.path.insert(0, __import__("os").path.dirname(__file__))
from judge import RULES

src, dst, asof = sys.argv[1], sys.argv[2], sys.argv[3]
IMGDIR = sys.argv[4] if len(sys.argv) > 4 else None  # site/ フォルダ（img/... を含む）
import os, tempfile
from PIL import Image as PImage
from openpyxl.drawing.image import Image as XImage
THUMB = tempfile.mkdtemp()
def thumb(rel):
    if not IMGDIR or not rel: return None
    p = os.path.join(IMGDIR, rel)
    if not os.path.exists(p): return None
    im = PImage.open(p).convert("RGB"); im.thumbnail((150, 150))
    out = os.path.join(THUMB, os.path.basename(p)); im.save(out, quality=80)
    return out
rows = json.load(open(src))
CATS = ["美容外科","美容皮膚科","眼科","歯科（審美・矯正）","AGA・薄毛","医療ダイエット","婦人科・その他自由診療"]
FILL = {"問題の可能性が高い":"F8D7DA","要確認":"FFF3CD","目立った問題表現なし":"D1E7DD","対象外（医療機関以外）":"E9ECEF"}
HEAD = PatternFill("solid", fgColor="1F3A5F"); HF = Font(bold=True, color="FFFFFF")
thin = Side(style="thin", color="BBBBBB"); BOX = Border(left=thin,right=thin,top=thin,bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

def header(ws, cols, widths):
    ws.append(cols)
    for i,(c,w) in enumerate(zip(cols,widths),1):
        cell=ws.cell(row=ws.max_row,column=i); cell.fill=HEAD; cell.font=HF; cell.alignment=WRAP; cell.border=BOX
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes=f"A{ws.max_row+1}"

wb = Workbook()
# --- サマリー
ws = wb.active; ws.title = "サマリー"
ws.append([f"Meta広告ライブラリ 医療系広告 調査一覧（日本・配信中の広告／取得日 {asof}）"]); ws["A1"].font=Font(bold=True,size=14)
ws.append(["判定は広告文テキストのみの機械的な一次判定です。画像・動画・遷移先は未確認。最終判断は所管の保健所・自治体です。"])
ws.append([])
header(ws, ["診療科","検索キーワード（配信中の広告数の目安）","取得広告数","うち医療機関","問題の可能性が高い","要確認","目立った問題表現なし","多い指摘（上位3）"],[20,46,10,10,12,10,12,48])
kwtot = defaultdict(dict)
for r in rows: kwtot[r["cat"]][r["kw"]] = r["total"] or "取得不可"
for c in CATS:
    rs=[r for r in rows if r["cat"]==c]; med=[r for r in rs if r["medical"]]
    lv=Counter(r["level"] for r in med)
    top=Counter(h["rule"] for r in med for h in r["hits"] if h["rule"]!="リスク・副作用の記載なし").most_common(3)
    ws.append([c," ／ ".join(f"{k}：{v}" for k,v in kwtot[c].items()),len(rs),len(med),lv["問題の可能性が高い"],lv["要確認"],lv["目立った問題表現なし"],"、".join(f"{k}({n})" for k,n in top)])
    for cell in ws[ws.max_row]: cell.alignment=WRAP; cell.border=BOX
ws.append([])
ws.append(["注意：比較優良・体験談などは語句で検出しているため、医師の解説投稿などで誤検出があります。「1ヶ月後」等は文中にあればビフォーアフターとして検出します（写真の有無は未確認）。"])
# --- 広告主別（営業先リスト）
wa = wb.create_sheet("広告主別")
header(wa, ["広告主","診療科","配信中の広告（取得分）","最古の掲載開始日","問題の可能性が高い","要確認","主な指摘"],[34,30,12,14,12,10,50])
by=defaultdict(list)
for r in rows:
    if r["medical"]: by[r["advertiser"]].append(r)
for adv, rs in sorted(by.items(), key=lambda kv:(-len(kv[1]), kv[0])):
    lv=Counter(r["level"] for r in rs)
    top=Counter(h["rule"] for r in rs for h in r["hits"] if h["rule"]!="リスク・副作用の記載なし").most_common(3)
    wa.append([adv,"、".join(sorted({r["cat"] for r in rs})),len(rs),min((r["start"] or "9999") for r in rs),lv["問題の可能性が高い"],lv["要確認"],"、".join(k for k,_ in top)])
    for cell in wa[wa.max_row]: cell.alignment=WRAP; cell.border=BOX
wa.auto_filter.ref=f"A1:G{wa.max_row}"
# --- 判定基準
wb2 = wb.create_sheet("判定基準と根拠")
header(wb2, ["指摘区分","重さ","検出する表現（正規表現）","根拠条文","ガイドラインの記載（抜粋）"],[20,8,50,36,70])
for rid,sev,pat,law,quote in RULES: wb2.append([rid,sev,pat,law,quote])
wb2.append(["自由診療の表示不足","中","価格表示があるのに「自由診療」等の記載がない","GL第3-2 4④⑤","公的医療保険が適用されない旨…及び標準的な費用を併記する場合に限って広告可能"])
wb2.append(["リスク・副作用の記載なし","中","自由診療系の広告で他の指摘があり、リスク・副作用の記載がない","GL第3-3 2③④","インターネット上のバナー広告…スポンサーとして表示されるもの…は、①を満たさない（＝Meta広告では限定解除できない）"])
wb2.append([]); wb2.append(["出典","","医業若しくは歯科医業又は病院若しくは診療所に関する広告等に関する指針（医療広告等ガイドライン）令和8年3月30日最終改正","","https://www.mhlw.go.jp/content/001683594.pdf"])
wb2.append(["出典","","医療広告規制におけるウェブサイト等の事例解説書（第6版）第2章 SNS・動画広告における事例","","https://www.mhlw.go.jp/content/001683116.pdf"])
for row in wb2.iter_rows(min_row=2):
    for cell in row: cell.alignment=WRAP
# --- 診療科別
COLS=["画像","判定","広告主","広告文（抜粋）","掲載開始日","検索キーワード","指摘（区分：該当表現）","根拠条文","広告ライブラリ","画像内の文字（OCR）"]
W=[22,16,26,70,12,14,40,40,20,50]
order={"問題の可能性が高い":0,"要確認":1,"目立った問題表現なし":2,"対象外（医療機関以外）":3}
for c in CATS:
    s=wb.create_sheet(c.replace("（","(").replace("）",")")[:30])
    header(s,COLS,W); 
    for r in sorted([r for r in rows if r["cat"]==c], key=lambda r:(order[r["level"]], r["advertiser"])):
        s.append(["" if r.get("image") else ("動画広告" if r.get("video") else ""),r["level"],r["advertiser"],r["text"],r["start"],r["kw"],
                  "\n".join(f'{h["rule"]}：{h["match"]}' for h in r["hits"]),
                  "\n".join(sorted({h["law"] for h in r["hits"]})), "広告を開く", r.get("ocr","")[:500]])
        i=s.max_row
        for cell in s[i]: cell.alignment=WRAP; cell.border=BOX
        s.cell(row=i,column=2).fill=PatternFill("solid",fgColor=FILL[r["level"]])
        link=s.cell(row=i,column=9); link.hyperlink=r["url"]; link.font=Font(color="0563C1",underline="single")
        t=thumb(r.get("image"))
        if t:
            xi=XImage(t); s.add_image(xi, f"A{i}"); s.row_dimensions[i].height=max(118, xi.height*0.75+4)
    s.auto_filter.ref=f"A1:J{s.max_row}"
wb.save(dst); print("saved", dst)
