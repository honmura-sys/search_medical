"""北口サイネージ営業リスト7院＋おきとう歯科：Meta広告・Google広告の有無と中身、HPのCV導線と計測タグ。
usage: python3 scripts/build_kita.py data/kita data/local output/北口サイネージ7院とおきとう_ネット広告とCV [google.json]"""
import json, sys, csv, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

K, L, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
G = json.load(open(sys.argv[4])) if len(sys.argv) > 4 and os.path.exists(sys.argv[4]) else None
lp = json.load(open(f'{K}/lp.json'))
det = json.load(open(f'{L}/details.json'))['ads']
gn = json.load(open(f'{L}/gat_names.json'))
olp = json.load(open(f'{K}/okito_lp.json'))['https://okitodental.com/']

def tags(v):
    if not v or v.get('status') != 200: return ''
    out = []
    if v['meta_pixel_ids']: out.append('Metaピクセル ' + ','.join(v['meta_pixel_ids']))
    if v['ga4']: out.append('GA4 ' + ','.join(v['ga4']))
    if v['google_ads']: out.append('Google広告タグ ' + ','.join(v['google_ads']))
    if v['gtm']: out.append('GTM ' + ','.join(v['gtm']))
    if v['line_tag']: out.append('LINE Tag')
    out += v['other_tags']
    return ' / '.join(out) or 'なし'

def gcell(domain, default):
    if not G: return default
    d = G['domains'].get(domain)
    if not d or d.get('sorry'): return default
    return f"{d['total']}件（広告主：{'、'.join(d['advs']) or '—'}）" if d['total'] not in ('0', '?') else 'なし（0件）'

GPEND = '未確認（Googleの透明性センターが一時的にアクセス制限中）'
C = [  # 順位, No, 院名, url, Meta, Metaの中身, Google既定, Google補足, 予約導線, CVの取り方（見立て）, 営業での使い方
 (1, 9, 'イロドリ矯正歯科', 'https://irodori-oc.com/', 'なし', '', GPEND, '',
  '自院のWeb予約ページ（/yoyaku/）、電話',
  'HPに来た人をWeb予約ページと電話で受ける形。GA4とGTMで来訪は計測しているが、広告タグはなく、ネット広告での集客はしていない',
  '広告で人を集める仕組みを持っていない＝駅で院名を覚えてもらい、検索→HP→Web予約に流す導線がそのまま使える'),
 (2, 42, 'ROSE CLINIC（ローズクリニック）', 'https://roseclinic-fukuyama.com/', 'なし', '', GPEND, '',
  'HPを開けず確認できず（httpsの証明書が別サイトのもの）',
  'HPがブラウザで警告になり、ネット経由の予約が取りにくい状態。来院はほぼ紹介・通りがかり・Instagramと見られる',
  'HPが警告で開けない点は、先方も気づいていない可能性がある。訪問時の話題になる（直すまでは駅で見せても検索後の受け皿が弱い）'),
 (3, 26, 'VIVACE CLINIC 福山院', 'https://vivace-clinic.com/', 'なし', '', GPEND, '',
  'フリーダイヤル（新規／通院中で番号を分けている）',
  'Google広告のコンバージョンタグ（AW-）を入れており、検索広告→HP→電話・予約の計測をしている可能性が高い。チェーンの本部側で運用',
  'すでにネット広告で獲得単価を見ている院。「ネットで探す前に院名を知っている人を増やす」＝指名検索を増やす役割で提案'),
 (4, 23, '渡辺矯正歯科', 'https://www.w-orthod.com/', 'なし', '', GPEND, '',
  '電話（084-926-3200を文字で掲載。タップで発信するリンクやWeb予約はなし）',
  '計測タグもネット広告もない。HPは症例と治療費の説明が中心で、来院は紹介と電話が中心と見られる',
  'ネットを使っていない分、駅前で院名を覚えてもらう接点が効きやすい'),
 (5, 19, 'ファーストデンタル福山', 'https://fukuyama-haisha.dental/', 'なし', '', GPEND, '',
  '予約フォーム（/contact/「インターネット予約」）、電話',
  'GA4を3つ・GTMを入れていて、HPの計測には手をかけている。HPの予約フォームと電話で受ける形。広告タグはない',
  '計測に関心がある院。サイネージ掲出前後で「院名の検索数」「電話数」を比べる効果測定の提案が通りやすい'),
 (6, 27, '荒木医院', 'https://www.araki-cl.com/', 'あり（2件・配信中）',
  '12月平日限定キャンペーン：①全身脱毛 66,000円→54,000円ほか ②ニューリバイブジータ（自己血の注入治療）132,000円→108,000円。どちらも「お電話にてご予約」。リンク先 araki-cl.com はwwwなしで開けない',
  'なし（araki-cl.com で0件。「医療法人荒木医院」名義の20件は大阪府箕面市の別医院）', '',
  '電話（Meta広告も電話予約へ誘導）',
  'Meta広告で値引きを見せて電話で予約を取る形。広告のリンク先が開けず、HPにピクセルもないため、広告からの反応は計測できていない',
  '広告に前向きでキャンペーンを打つ院。ただ値引き表示は医療広告のルール上指摘されやすく、駅の表示は院名・診療内容・分数までに収める提案に'),
 (7, 22, '小川矯正歯科', 'https://www.ogawa-ortho.com/', 'なし', '', GPEND, '',
  'Web予約（stransaの予約システム）、電話',
  'HP→Web予約の導線がある。GA4・GTMで来訪は計測、広告タグはない',
  'Web予約があるので、駅で院名→検索→Web予約の流れが作りやすい'),
]
DOM = {1: 'irodori-oc.com', 2: 'roseclinic-fukuyama.com', 3: 'vivace-clinic.com', 4: 'w-orthod.com', 5: 'fukuyama-haisha.dental', 6: 'araki-cl.com', 7: 'ogawa-ortho.com'}

H1 = ['順位', 'No', '院名', 'HP', 'Meta広告', 'Meta広告の中身', 'Google広告', 'HPの予約導線', 'HPの計測タグ', 'CVの取り方（見立て）', '営業での使い方', '確認方法と限界']
rows1 = []
LIM = ('Meta：広告ライブラリ（日本・配信中＋過去）を院名・ドメインで検索、2026/12/7。'
       'Google：広告の透明性センター（日本・全期間）。HP：スマホ表示で開き、読み込み時に動くタグを確認（予約ボタンを押したときのイベントは未確認）')
for c in C:
    r, no, name, url, meta, mbody, gdef, _, rsv, cv, sales = c
    v = lp.get(url)
    rows1.append([r, no, name, url, meta, mbody, gcell(DOM[r], gdef), rsv, tags(v) if v and v.get('status') == 200 else '確認できず', cv, sales, LIM])
# おきとう（参考：リスト外）
g_ok = len([x for x in gn if x['query'] == 'おきとう歯科0'])
rows1.append(['参考', '', 'おきとう歯科クリニック（リスト外・神辺町）', 'https://okitodental.com/', 'あり（1件・配信中）',
  'インビザライン「315症例・完了率98.4%」「調整料込み55万円〜」「無料カウンセリング」。リンク先はMeta内の簡易LP（インスタントエクスペリエンス）',
  gcell('okitodental.com', f'あり（{g_ok}件、2025/12〜2026/12/3）'),
  'Web予約（デンタマップ）、フリーダイヤル', tags(olp) + '（Squarespace製のHP）',
  'Google検索・地図の広告とMeta広告でインビザラインを訴求→HPまたはMeta内LP→デンタマップでWeb予約／フリーダイヤル。HPに計測タグがなく、広告からの予約数は広告側で測れていない',
  '自費矯正の広告に月々予算を使っている院。北口サイネージの候補として追加を検討（駅から距離はある）', LIM])

# おきとう 広告一覧
H2 = ['媒体', '広告ID', '開始日／最終掲載日', '状態', '形式', 'バリエーション数', '文面', 'リンク先', '確認URL', '備考']
rows2 = []
a = det['2352301535519706']
rows2.append(['Meta（Instagram）', '2352301535519706', a['start'] + ' 開始', a['status'], '画像', '1', a['body'], 'Meta内の簡易LP（fb.com/canvas_doc）',
              'https://www.facebook.com/ads/library/?id=2352301535519706', 'ボタン「詳しくはこちら」。院名・ドメイン・電話番号など5通りで検索して、見つかった広告はこの1件のみ'])
for x in gn:
    if x['query'] != 'おきとう歯科0': continue
    parts = [p for p in (x.get('text') or '').split(' / ') if 'おきとう' in p or 'okitodental' in p]
    rows2.append(['Google', x['url'].split('/creative/')[1].split('?')[0], x.get('last', '') + ' 最終掲載', '', x.get('format', ''), x.get('variations', '') or '',
                  '\n'.join(dict.fromkeys(parts)), 'okitodental.com', x['url'],
                  '文面は透明性センターのプレビューから取得。プレビューに他の広告の文面が混ざることがあり、どの広告の文面かは1件ずつは特定できていない'])

wb = Workbook()
def sheet(ws, H, rows, widths):
    ws.append(H)
    for cc in ws[1]:
        cc.font = Font(bold=True, color='FFFFFF'); cc.fill = PatternFill('solid', fgColor='1F4E78'); cc.alignment = Alignment(wrap_text=True, vertical='center')
    for r in rows: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for cc in row: cc.alignment = Alignment(wrap_text=True, vertical='top')
    for i, w in enumerate(widths): ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = 'D2'
ws = wb.active; ws.title = '北口7院_まとめ'
sheet(ws, H1, rows1, [6, 5, 26, 28, 14, 50, 30, 30, 34, 50, 50, 40])
sheet(wb.create_sheet('おきとう歯科_広告一覧'), H2, rows2, [16, 22, 20, 8, 8, 8, 70, 26, 40, 40])
if G:
    H3 = ['検索', '広告主', '最終掲載日', '形式', 'バリエーション数', '文面（プレビュー）', 'スクショ', 'URL']
    rows3 = [[c['src'], c.get('advertiser'), c.get('last'), c.get('format'), c.get('total'),
              '\n'.join(t for v in c.get('vars', []) for t in v['texts'])[:2000], ', '.join(os.path.basename(v['shot']) for v in c.get('vars', [])), c['url']]
             for c in G['creatives']]
    sheet(wb.create_sheet('Google広告_詳細'), H3, rows3, [24, 24, 14, 8, 8, 80, 30, 40])
wb.save(OUT + '.xlsx')
with open(OUT + '.csv', 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f); w.writerow(H1); w.writerows(rows1)
print(len(rows1), len(rows2))
