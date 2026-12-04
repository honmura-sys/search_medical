"""地元医院（三原・尾道・福山の営業リスト外）＋関連ページの広告：誘導先とCV導線、Google広告。
usage: python3 scripts/build_local_cv.py data/local output/地元医院_広告の誘導とCV"""
import json, sys, re, csv
sys.path.insert(0, 'scripts')
from judge import judge
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
D, OUT = sys.argv[1], sys.argv[2]
det = json.load(open(f'{D}/details.json')); lp = json.load(open(f'{D}/lp.json'))
gc = json.load(open(f'{D}/gat_creatives.json')); gn = json.load(open(f'{D}/gat_names.json'))

KUBUN = {'中国労働衛生協会': '関連（No.14）', 'MID-G': '関連（No.6）', 'healthup_fitness_smile': '関連（No.25提携先）', 'hana.artmake': '関連（No.25提携先）'}
CAT = {'おきとう歯科クリニック': '歯科（審美・矯正）', 'さくら歯科クリニック': '歯科（審美・矯正）', '南青山マウスピース矯正歯科福山院': '歯科（審美・矯正）',
       'asmile.ezo': '歯科（審美・矯正）', 'hana.artmake': '美容皮膚科'}
FMT = {'1065904058954508': 'カルーセル', '2352301535519706': '画像', '1627102715124304': '画像', '1819794855581583': '画像', '29326508766976061': '画像',
       '1087515657378129': '画像', '1143799284654775': '画像', '1442851044711924': '画像', '1239945347965458': '画像'}
SIG = {'M12 6.022C12 2.696 9.314': 'Facebook', 'M6 3.227a2.773 2.773 0 1': 'Instagram', 'M6.006.06c1.72 0 2.923.4': 'Threads'}
NOTE_COMMON = '過去・終了分は広告ライブラリのページ単位一覧が取得できず、検索で見つかった広告のみ。'

def ltype(u):
    if not u: return 'リンクなし（ページへの「いいね！」広告）'
    if 'canvas_doc' in u: return 'Metaインスタントエクスペリエンス（Meta内LP）'
    if 'instagram.com' in u: return 'Instagramプロフィール'
    if 'zoom.us' in u: return 'Zoomウェビナー登録'
    return '医院サイト/LP'

def lpinfo(u):
    if u == 'http://araki-cl.com/': u = 'https://www.araki-cl.com/'
    return lp.get(u)

H = ['広告主', '区分', '広告ID', '状態', '開始日', '終了日', '配信先', '形式', '複数バージョン', 'ボタン文言', 'リンク先URL', 'リンク先の種類', '本文全文',
     'LPタイトル', 'CV導線（Web予約）', 'CV導線（LINE）', 'CV導線（電話）', 'CV導線（フォーム数）', 'Metaピクセル', 'Metaイベント', 'GA4', 'Google広告(AW-)', 'GTM', 'LINE Tag', 'その他タグ',
     '規制判定', '該当表現', '広告ライブラリURL', 'FBページURL', '備考']
rows = []
for aid, a in det['ads'].items():
    adv = a['advertiser']; pg = det['pages'].get(adv, {})
    links = [u for u in a['landing'] if 'instagram.com/_u/' not in u] or a['landing']
    main = next((u for u in links if 'instagram.com' not in u), links[0] if links else '')
    place = sorted({v for s in a['sigs'] for k, v in SIG.items() if s.startswith(k)})
    btn = [b for b in a['btns'] if b not in (adv, a.get('page_name'), 'Interest', 'いいね！') and ' | ' not in b and not re.fullmatch(r'[A-Z0-9.\-]+|instagram\.com|「いいね！」.*', b)]
    L = lpinfo(main) if ltype(main) == '医院サイト/LP' else None
    notes = [NOTE_COMMON]
    if main == 'http://araki-cl.com/': notes.append('広告のリンク先 araki-cl.com はDNSで名前解決できず（リンク切れの可能性）。www.araki-cl.com で確認。')
    if ltype(main) != '医院サイト/LP': notes.append(f'リンク先が{ltype(main)}のためLP・タグ確認なし。')
    if L:
        notes.append('タグは読み込み時の発火のみ観測（予約クリック等のイベントは操作が必要なため未確認）。')
        if L.get('blocked_hosts'): notes.append('通信を遮断された外部ホストあり：' + ', '.join(L['blocked_hosts'][:5]))
    if a['videos'] == 0 and a['imgs'] == 0: notes.append('動画（再生エラー表示）')
    lvl, hits = judge({'advertiser': adv, 'text': a['body']}, CAT.get(adv, ''))
    j = lambda k: ', '.join(L.get(k, [])) if L else ''
    rows.append([adv, KUBUN.get(adv, 'リスト外の地元医院'), aid, a['status'], a['start'], a['end'], '/'.join(place),
        FMT.get(aid, '動画' if a['imgs'] == 0 else '画像'), 'あり' if a['multi'] else 'なし', ' / '.join(dict.fromkeys(btn)),
        '\n'.join(links), ltype(main), a['body'], L['title'] if L else '', j('rsv'), j('line'), j('tel'), (L['forms'] if L else ''),
        j('meta_pixel_ids'), j('meta_events'), j('ga4'), j('google_ads'), j('gtm'), j('line_tag'), j('other_tags'),
        lvl, ' / '.join(f"{h['rule']}「{h['match']}」({h['law']})" for h in hits),
        f'https://www.facebook.com/ads/library/?id={aid}', pg.get('page_url', ''), ' '.join(notes)])

# Google
GH = ['対象医院', '広告主（透明性センター表記）', '広告主の正式名', '本人確認', '検索方法', '最終掲載日', 'フォーマット', 'バリエーション数', '広告文（プレビューから取得）', '透明性センターURL', '備考']
grows = []
LOCAL = {'さくら歯科クリニック': 'さくら歯科クリニック（府中市）', '株式会社ワンエイト': 'さくら歯科クリニック（府中市）', '株式会社エースディレクション': '越智歯科昭和町医院（asmile.ezo）'}
for r in gc:
    adv = r.get('advertiser'); t = r.get('text', '')
    note = ''
    if adv != 'さくら歯科クリニック':
        note = '代理店アカウントからの出稿（ドメイン検索で一致）。'
        parts = [p for p in t.split(' / ') if 'sakuradent' in p or 'ochi' in p]
        if not parts: note += 'プレビューは別の広告の文面が表示され、この広告の文面は取得できず。'
        t = ' / '.join(parts)
    grows.append([LOCAL.get(adv, adv), adv, adv, '確認済み', 'ドメイン ' + r['domain'], r.get('last'), r.get('format'), r.get('variations') or '', t, r['url'], note])
for r in gn:
    q = r['query']
    if q == 'すずき歯科0' or q == '荒木医院0':
        continue  # 別地域の同名医院（旭川・箕面）
    grows.append([{'おきとう歯科0': 'おきとう歯科クリニック（福山市神辺町）', 'すずき歯科1': '医療法人すずき歯科クリニック（福山市春日町）'}[q], r.get('advertiser'), r.get('legal'), '確認済み',
                  '広告主名検索', r.get('last'), r.get('format'), r.get('variations') or '', r.get('text', ''), r['url'], ''])
SUM = [['医院', 'Google広告', '件数', '補足'],
 ['さくら歯科クリニック', 'あり', '26', '自院アカウント18件＋代理店（株式会社ワンエイト）8件。地図検索（ローカル検索広告）中心、最終掲載2026/12/3'],
 ['おきとう歯科クリニック', 'あり', '12', '医療法人社団碧雄会名義。インビザライン訴求、okitodental.com。動画・画像・テキスト'],
 ['医療法人すずき歯科クリニック', 'あり', '5', 'suzuki-smile.com、地図検索広告。旭川の同名医院（11件）は別医院のため除外'],
 ['越智歯科昭和町医院（asmile.ezo）', 'あり', '3', '代理店（株式会社エースディレクション）経由で ochi-dentalclinic.com に誘導。文面は取得できず'],
 ['南青山マウスピース矯正歯科 福山院', 'なし', '0', 'minamiaoyama-mouthpiece.com のドメイン検索で0件'],
 ['荒木医院（福山）', 'なし', '0', 'araki-cl.com で0件。広告主名「医療法人荒木医院」（20件）は大阪府箕面市の別医院'],
 ['おひさまこどもクリニック', 'なし', '0', 'ohisamakodomo-cl.jp で0件、広告主名検索でも該当なし'],
 ['（関連）中国労働衛生協会・MID-G・提携先2件', '未確認', '', 'リスト外の地元医院を優先したため対象外'],
 ['', '', '', '出典：Google 広告の透明性センター（地域=日本、全期間）、2026/12/4確認。期間中に配信のあった広告のみ表示され、クリック数・費用は非公開']]

wb = Workbook(); ws = wb.active; ws.title = 'Meta広告_誘導とCV'
def sheet(ws, H, rows, widths):
    ws.append(H)
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F4E78'); c.alignment = Alignment(wrap_text=True, vertical='center')
    for r in rows: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')
    for i, w in enumerate(widths): ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = 'B2'
sheet(ws, H, rows, [22, 16, 19, 8, 11, 9, 18, 9, 9, 22, 34, 22, 60, 30, 30, 20, 14, 8, 18, 12, 14, 16, 14, 10, 12, 8, 40, 30, 30, 50])
sheet(wb.create_sheet('Google広告'), GH, grows, [28, 24, 30, 9, 26, 14, 10, 9, 70, 40, 40])
sheet(wb.create_sheet('Google広告_医院別'), SUM[0], SUM[1:], [36, 10, 6, 90])
wb.save(OUT + '.xlsx')
with open(OUT + '.csv', 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f); w.writerow(H); w.writerows(rows)
with open(OUT + '_Google広告.csv', 'w', newline='', encoding='utf-8-sig') as f:
    w = csv.writer(f); w.writerow(GH); w.writerows(grows)
print(len(rows), len(grows))
for r in rows: print(r[0], r[2], r[6], r[7], r[9], r[11], r[25], r[26][:80])
