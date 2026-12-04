// リンク先ページを開き、タイトル・CV導線・計測タグ（ソースと実際の通信の両方）を調べる。
// 使い方: node lp_check.js urls.json out.json
const { chromium } = require('playwright');
const fs = require('fs');
const [inf, outf] = process.argv.slice(2);
const urls = JSON.parse(fs.readFileSync(inf));
const uniq = a => [...new Set(a.filter(Boolean))];
(async()=>{
  const b = await chromium.launch(); const out = {};
  for (const url of urls){
    const ctx = await b.newContext({locale:'ja-JP', viewport:{width:390,height:844}, userAgent:'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1'});
    const p = await ctx.newPage(); const reqs = []; const blocked = new Set();
    p.on('request', r => reqs.push(r.url()));
    p.on('requestfailed', r => { try { blocked.add(new URL(r.url()).host); } catch(e){} });
    const res = {url};
    try {
      const resp = await p.goto(url, {waitUntil:'domcontentloaded', timeout:45000});
      res.status = resp ? resp.status() : null;
      await p.waitForTimeout(8000);
      await p.evaluate(()=>window.scrollTo(0, document.body.scrollHeight)); await p.waitForTimeout(2000);
      res.final_url = p.url(); res.title = await p.title();
      const html = await p.content();
      const src = html + '\n' + reqs.join('\n');
      res.meta_pixel_ids = uniq([...src.matchAll(/fbq\(\s*['"]init['"]\s*,\s*['"](\d{6,})['"]/g)].map(m=>m[1]).concat(reqs.filter(u=>/facebook\.com\/tr\/?\?/.test(u)).map(u=>new URL(u).searchParams.get('id'))));
      res.meta_events = uniq([...src.matchAll(/fbq\(\s*['"]track(?:Custom)?['"]\s*,\s*['"]([^'"]+)['"]/g)].map(m=>m[1]).concat(reqs.filter(u=>/facebook\.com\/tr\/?\?/.test(u)).map(u=>new URL(u).searchParams.get('ev'))));
      res.ga4 = uniq([...src.matchAll(/\b(G-[A-Z0-9]{6,12})\b/g)].map(m=>m[1]));
      res.ua = uniq([...src.matchAll(/\b(UA-\d{4,10}-\d{1,3})\b/g)].map(m=>m[1]));
      res.google_ads = uniq([...src.matchAll(/\b(AW-\d{6,12})(?:\/[\w-]+)?/g)].map(m=>m[0]).concat(reqs.filter(u=>/(googleadservices|doubleclick)\.(com|net)\/pagead\/(viewthrough)?conversion\/(\d+)/.test(u)).map(u=>'AW-'+u.match(/conversion\/(\d+)/)[1])));
      res.gtm = uniq([...src.matchAll(/\b(GTM-[A-Z0-9]{4,10})\b/g)].map(m=>m[1]));
      res.line_tag = uniq([...src.matchAll(/tagId['"]?\s*:\s*['"]([0-9a-f-]{20,})['"]/g)].map(m=>m[1]).concat(reqs.filter(u=>/tr\.line\.me\/tag\.gif/.test(u)).map(u=>new URL(u).searchParams.get('t')||'LINE Tagの通信あり')));
      if (/line-scdn\.net\/n\/line_tag|_lt\(\s*['"]init/.test(src) && !res.line_tag.length) res.line_tag = ['LINE Tagのコードあり（ID取得不可）'];
      res.other_tags = uniq([/yahoo\.co\.jp\/.*(s_retargeting|conversion)|yjtag|ytag\(/.test(src)&&'Yahoo!広告タグ', /analytics\.tiktok\.com|ttq\.load/.test(src)&&'TikTokピクセル', /clarity\.ms/.test(src)&&'Microsoft Clarity', /ptengine/.test(src)&&'Ptengine', /hotjar/.test(src)&&'Hotjar']);
      const cv = await p.evaluate(()=>{
        const as=[...document.querySelectorAll('a')]; const h=as.map(a=>a.href);
        const tel=[...new Set(h.filter(x=>x.startsWith('tel:')).map(x=>x.slice(4)))];
        const line=[...new Set(h.filter(x=>/line\.me|lin\.ee/.test(x)))];
        const rsv=[...new Set(h.filter(x=>/epark|dentamap|haisha-yoyaku|airrsv|reserva|hotpepper|caloo|ssl\.|yoyaku|reserve|booking|stores\.jp|coubic|select-type|jmty|medical-force|clinics|cs-kiosk|apo-toolboxes|toreta|reserv/.test(x)&&!/line\.me/.test(x)))].slice(0,5);
        const forms=[...document.querySelectorAll('form')].filter(f=>f.querySelectorAll('input:not([type=hidden]),textarea,select').length>=2).length;
        const txt=document.body.innerText;
        const words=['Web予約','WEB予約','ネット予約','オンライン予約','LINE','友だち追加','お電話','電話予約','無料カウンセリング','お問い合わせ','資料請求','申し込','予約'].filter(w=>txt.includes(w));
        return {tel, line, rsv, forms, words};
      });
      Object.assign(res, cv);
    } catch(e) { res.error = e.message.split('\n')[0]; }
    res.blocked_hosts = [...blocked];
    out[url] = res; fs.writeFileSync(outf, JSON.stringify(out, null, 1));
    console.log(url, res.status||res.error||'');
    await ctx.close();
  }
  await b.close(); console.log('DONE');
})();
