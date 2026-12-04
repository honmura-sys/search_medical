"""営業リスト医院のMeta広告確認結果をExcel/CSVにまとめる。"""
import json, re, sys, csv, os
from collections import defaultdict
sys.path.insert(0, os.path.dirname(__file__))
from judge import judge, MED
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

res = json.load(open(sys.argv[1])); out_xlsx, out_csv, asof = sys.argv[2], sys.argv[3], sys.argv[4]
LOC = {"三原": r"三原|本郷", "尾道": r"尾道|御調|みつぎ|因島|向島", "福山": r"福山|神辺|駅家|松永|沼隈|新市", "三原・尾道": r"三原|尾道"}
# (医院名の正規表現, 所在地の確認が必要か, 判定に使う分類)
M = {1:(r"越智眼科",0,"眼科"),2:(r"みはら眼科|神辺クリニック",0,"眼科"),3:(r"幸の鳥",0,"婦人科・その他自由診療"),4:(r"よしだレディース",0,"婦人科・その他自由診療"),
 5:(r"かた・?ひざ・?こし",0,"婦人科・その他自由診療"),6:(r"河底",0,"歯科（審美・矯正）"),7:(r"クラーク矯正",0,"歯科（審美・矯正）"),8:(r"マコト矯正",0,"歯科（審美・矯正）"),
 9:(r"おのみち矯正",0,"歯科（審美・矯正）"),10:(r"いしいクリニック",1,"婦人科・その他自由診療"),11:(r"福山南病院",0,"婦人科・その他自由診療"),12:(r"村上記念病院",1,"婦人科・その他自由診療"),
 13:(r"宗斉会",0,"婦人科・その他自由診療"),14:(r"福山検診所|中国労働衛生協会",0,"婦人科・その他自由診療"),15:(r"興生総合病院",0,"婦人科・その他自由診療"),16:(r"ささき皮膚科",1,"美容皮膚科"),
 17:(r"梅田形成",0,"美容外科"),18:(r"小林歯科",1,"歯科（審美・矯正）"),19:(r"まつだ歯科",1,"歯科（審美・矯正）"),20:(r"たなかクリニック",1,"AGA・薄毛"),
 21:(r"セントラル病院",1,"婦人科・その他自由診療"),22:(r"おおつき内科",0,"その他"),23:(r"やまぐち皮ふ科",1,"美容皮膚科"),24:(r"しんぞうクリニック",0,"その他"),
 25:(r"沼南クリニック|しんがい内科",0,"その他"),26:(r"あおば歯科",1,"歯科（審美・矯正）"),27:(r"いとう歯科",1,"歯科（審美・矯正）"),28:(r"湘南美容",1,"美容外科"),
 29:(r"TCB|東京中央美容外科",1,"美容外科"),30:(r"(?<!中央)東京美容外科",1,"美容外科"),31:(r"AGAスキン",1,"AGA・薄毛"),32:(r"尾道総合病院",0,"その他"),
 33:(r"みつぎ総合病院",0,"その他"),34:(r"三原赤十字",0,"その他"),35:(r"福山医療センター",0,"その他")}
ORDER = {"問題の可能性が高い":0,"要確認":1,"目立った問題表現なし":2}

clinics = {}
for r in res:
    if r["no"]: clinics.setdefault(r["no"], {"name":r["name"],"city":r["city"],"queries":[],"notes":set(),"ads":{}})
for r in res:
    if not r["no"]: continue
    c = clinics[r["no"]]; c["queries"].append(r["q"]);
    if r.get("note"): c["notes"].add(r["note"])
    pat, needloc, cat = M[r["no"]]
    for ad in r["ads"]:
        blob = ad["advertiser"] + " " + ad["text"]
        if not ad.get("id") or not re.search(pat, blob): continue
        if needloc and not re.search(LOC[c["city"]], blob): continue
        lv, hits = judge(ad, cat) if cat != "その他" else judge(ad, "")
        c["ads"][ad["id"]] = {**ad, "level": lv, "hits": hits, "url": f"https://www.facebook.com/ads/library/?id={ad['id']}"}

thin = Side(style="thin", color="BBBBBB"); BOX = Border(left=thin,right=thin,top=thin,bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top"); HEAD = PatternFill("solid", fgColor="1F3A5F")
FILL = {"あり":"F8D7DA","なし":"E9ECEF","要再確認":"FFF3CD","関連広告のみ":"FFF3CD","あり（提携先が出稿）":"F8D7DA","関連法人が出稿":"FFF3CD"}
OVR = {6: ("関連広告のみ", "院長の河底晴紀氏が登壇する歯科医師向けセミナーの広告（広告主：MID-G）。患者向けの医院広告ではない"),
       25: ("あり（提携先が出稿）", "沼南クリニックのダイエット外来を提携先のフィットネス（healthup_fitness_smile）が、医療アートメイクを提携先（hana.artmake）が広告。医院自身のページの広告は見つからず"),
       14: ("関連法人が出稿", "中国労働衛生協会（福山本部）がページ紹介型の広告を配信。福山検診所の名前は広告文になく、関係は要確認")}
def header(ws, cols, widths):
    ws.append(cols)
    for i,(c,w) in enumerate(zip(cols,widths),1):
        cell=ws.cell(row=ws.max_row,column=i); cell.fill=HEAD; cell.font=Font(bold=True,color="FFFFFF"); cell.alignment=WRAP; cell.border=BOX
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes=f"A{ws.max_row+1}"

COLS = ["No.","医院名","市","Meta広告","配信中の件数","終了した広告の件数","最古の掲載開始日","広告ページ名","主な訴求（最新の広告より）","代表的な広告URL","規制の一次判定（最も重いもの）","主な指摘","検索した語","備考"]
rows = []
for no in sorted(clinics):
    c = clinics[no]; ads = sorted(c["ads"].values(), key=lambda a: a.get("start") or "", reverse=True)
    flaky = any("不調" in n for n in c["notes"])
    has = "あり" if ads else ("要再確認" if flaky else "なし")
    act = sum(1 for a in ads if a["status"]=="配信中"); fin = len(ads)-act
    oldest = min((a["start"] for a in ads if a.get("start")), default="")
    pages = "、".join(sorted({a["advertiser"] for a in ads}))
    appeal = ads[0]["text"][:150] if ads else ""
    rep = (sorted(ads, key=lambda a:(a["status"]!="配信中", ORDER[a["level"]]))[0]["url"] if ads else "")
    worst = min((a["level"] for a in ads), key=lambda l: ORDER[l], default="")
    hits = "、".join(sorted({h["rule"] for a in ads for h in a["hits"] if h["rule"]!="リスク・副作用の記載なし"}))
    note = "チェーン：福山院を名指しした広告のみ集計" if no in (28,29,30,31) else ""
    if flaky: note = (note+"／" if note else "") + "検索時に広告ライブラリが不調で、0件が正しいか確認できず"
    if no in OVR: has, note = OVR[no][0], (note+"／" if note else "") + OVR[no][1]
    rows.append([no,c["name"],c["city"],has,act,fin,oldest,pages,appeal,rep,worst,hits,"／".join(c["queries"]),note])

# 地域検索（リスト外の地元医院）
listed = [re.compile(M[n][0]) for n in M]
reg = defaultdict(lambda: {"ads":{}, "cities":set()})
for r in res:
    if r["no"]: continue
    for ad in r["ads"]:
        blob = ad["advertiser"] + " " + ad["text"]
        if not ad.get("id") or not re.search(LOC[r["city"]], blob): continue
        if not re.search(r"クリニック|医院|歯科|病院|皮膚科|眼科|形成外科|美容外科|内科|医師|ドクター", blob): continue
        if re.search(r"美容室|ヘア|髪質|縮毛|整体|整骨|鍼|サロン|賃貸|マンション|入居者", blob): continue
        if any(p.search(blob) for p in listed): continue
        if re.search(r"求人|スタッフ募集|採用", ad["text"]): continue
        lv, hits = judge(ad, "婦人科・その他自由診療")
        g = reg[ad["advertiser"]]; g["cities"].add(r["city"])
        g["ads"][ad["id"]] = {**ad, "level": lv, "hits": hits, "url": f"https://www.facebook.com/ads/library/?id={ad['id']}"}
RCOLS = ["広告主（ページ名）","地域","配信中の件数","最古の掲載開始日","主な訴求（最新の広告より）","代表的な広告URL","規制の一次判定（最も重いもの）","主な指摘"]
rrows = []
for adv, g in sorted(reg.items(), key=lambda kv: -len(kv[1]["ads"])):
    ads = sorted(g["ads"].values(), key=lambda a: a.get("start") or "", reverse=True)
    rrows.append([adv,"・".join(sorted(g["cities"])),len(ads),min((a["start"] for a in ads if a.get("start")), default=""),ads[0]["text"][:150],ads[0]["url"],
                  min((a["level"] for a in ads), key=lambda l: ORDER[l]),"、".join(sorted({h["rule"] for a in ads for h in a["hits"] if h["rule"]!="リスク・副作用の記載なし"}))])

wb = Workbook(); ws = wb.active; ws.title = "営業リスト医院"
ws.append([f"営業リスト35医院のMeta広告出稿状況（Meta広告ライブラリ・日本／配信中と過去の広告／取得日 {asof}）"]); ws["A1"].font=Font(bold=True,size=13)
ws.append(["医院名で検索し、広告ページ名または広告文に医院名（よくある名前は所在地も）が含まれる広告だけを数えています。規制の判定は医療広告等ガイドライン（令和8年3月30日最終改正）による広告文の機械的な一次判定です。"])
ws.append([])
header(ws, COLS, [5,28,10,10,9,9,12,26,50,30,16,30,24,30])
for row in rows:
    ws.append(row); i=ws.max_row
    for cell in ws[i]: cell.alignment=WRAP; cell.border=BOX
    ws.cell(row=i,column=4).fill=PatternFill("solid",fgColor=FILL[row[3]])
    if row[9]: ws.cell(row=i,column=10).hyperlink=row[9]; ws.cell(row=i,column=10).font=Font(color="0563C1",underline="single")
ws2 = wb.create_sheet("広告の明細")
header(ws2, ["No.","医院名","広告ページ名","状態","掲載開始日","掲載終了日","広告文","規制の一次判定","指摘（区分：該当表現）","根拠条文","広告URL"],[5,24,24,8,12,12,60,16,34,34,30])
for no in sorted(clinics):
    for a in sorted(clinics[no]["ads"].values(), key=lambda a: a.get("start") or "", reverse=True):
        ws2.append([no,clinics[no]["name"],a["advertiser"],a["status"],a["start"],a["end"],a["text"],a["level"],"\n".join(f'{h["rule"]}：{h["match"]}' for h in a["hits"]),"\n".join(sorted({h["law"] for h in a["hits"]})),a["url"]])
        for cell in ws2[ws2.max_row]: cell.alignment=WRAP; cell.border=BOX
ws3 = wb.create_sheet("リスト外の地元医院")
ws3.append(["「福山／尾道／三原 ＋ クリニック・歯科・病院・美容」で配信中の広告を検索し、所在地の記載がある医療系の広告主を抽出（営業リストの医院は除外）"]); ws3.append([])
header(ws3, RCOLS, [30,12,10,12,60,30,16,30])
for row in rrows:
    ws3.append(row)
    for cell in ws3[ws3.max_row]: cell.alignment=WRAP; cell.border=BOX
    ws3.cell(row=ws3.max_row,column=6).hyperlink=row[5]
wb.save(out_xlsx)
with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f); w.writerow(COLS); w.writerows(rows)
with open(out_csv.replace(".csv","_リスト外.csv"), "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f); w.writerow(RCOLS); w.writerows(rrows)
print("clinics with ads:", [(r[0], r[1], r[4], r[5]) for r in rows if r[3]=="あり"])
print("recheck:", [r[1] for r in rows if r[3]=="要再確認"]); print("regional advertisers:", len(rrows))
