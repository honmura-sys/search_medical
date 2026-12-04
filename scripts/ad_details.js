// 広告主ページごとに広告ライブラリの全広告（配信中・終了）を一覧にし、各広告の詳細（配信先・形式・ボタン・リンク先・本文）を取る。
// 使い方: node ad_details.js seeds.json out.json   seeds: [{advertiser, seed_id}]
const { chromium } = require('playwright');
const fs = require('fs');
const [seedf, outf] = process.argv.slice(2);
const seeds = JSON.parse(fs.readFileSync(seedf));
const PLAT_ORDER = ['Facebook','Instagram','Audience Network','Messenger','Threads'];
const out = fs.existsSync(outf) ? JSON.parse(fs.readFileSync(outf)) : {pages:{}, ads:{}, sigs:{}};
const save = () => fs.writeFileSync(outf, JSON.stringify(out, null, 1));
async function openAd(ctx, id){
  const p = await ctx.newPage();
  for (let a=0;a<3;a++){
    await p.goto('https://www.facebook.com/ads/library/?id='+id,{waitUntil:'domcontentloaded',timeout:60000});
    const ok = await p.waitForFunction(()=>[...document.querySelectorAll('div[role=dialog]')].some(x=>x.innerText.includes('ライブラリID')),{timeout:25000}).then(()=>true).catch(()=>false);
    if (ok) break; await p.waitForTimeout(10000);
  }
  await p.waitForTimeout(3000);
  const r = await p.evaluate(()=>{
    const d=[...document.querySelectorAll('div[role=dialog]')].find(x=>x.innerText.includes('ライブラリID')); if(!d) return null;
    const t=d.innerText;
    const pageA=[...d.querySelectorAll('a')].find(a=>/facebook\.com\/(\d+|[^/?]+)\/?$/.test(a.href)&&!a.href.includes('/ads/'));
    const sp=[...d.querySelectorAll('span')].find(e=>e.textContent.trim()==='プラットフォーム');
    const sigs=sp?[...sp.parentElement.querySelectorAll('svg path')].map(x=>x.getAttribute('d')).filter(Boolean).map(s=>s.slice(0,24)):[];
    const links=[...d.querySelectorAll('a')].map(a=>a.href).filter(h=>h.includes('l.facebook.com/l.php')||/^https?:\/\/(?!www\.facebook\.com|l\.facebook)/.test(h));
    const btns=[...d.querySelectorAll('[role=button],a')].map(e=>e.innerText.trim()).filter(s=>s&&s.length<=20&&!/広告の詳細|閉じる|ドロップダウン|ログイン|ライブラリ|プライバシー|利用規約|Cookie|よくある|システム|広告と|ブランド/.test(s));
    return {text:t, page:pageA?pageA.href:'', pageName:pageA?pageA.innerText.trim():'', sigs, links, btns,
      videos:d.querySelectorAll('video').length, imgs:[...d.querySelectorAll('img')].filter(i=>i.naturalWidth>=250).length,
      multi:t.includes('複数のバージョン')};
  });
  await p.close(); return r;
}
function decode(h){ try{ const u=new URL(h); if(u.hostname==='l.facebook.com') return decodeURIComponent(u.searchParams.get('u')||''); return h; }catch(e){return h;} }
function parseText(t){
  const status=/非アクティブ/.test(t)?'終了':'配信中';
  const range=t.match(/(\d{4}\/\d{2}\/\d{2})\s*[-～〜]\s*(\d{4}\/\d{2}\/\d{2})/);
  const start=(t.match(/掲載開始日[:：]\s*(\d{4}\/\d{2}\/\d{2})/)||[])[1]||(range&&range[1])||'';
  const end=range?range[2]:'';
  const lines=t.split('\n').map(s=>s.replace(/​/g,'').trim()).filter(Boolean);
  const si=lines.indexOf('スポンサー広告'); let body=si>=0?lines.slice(si+1):[];
  const stop=body.findIndex(l=>/^[A-Z0-9][A-Z0-9.\-]*\.[A-Z]{2,}(\/.*)?$/.test(l)||/^(閉じる|この動画の再生で)/.test(l));
  if(stop>=0) body=body.slice(0,stop);
  const disp=lines.filter(l=>/^[A-Z0-9][A-Z0-9.\-]*\.[A-Z]{2,}$/.test(l));
  return {status,start,end,body:body.join('\n'),display:[...new Set(disp)]};
}
async function listPage(ctx, pid){
  const p=await ctx.newPage(); const ids=new Set();
  for (let a=0;a<(+process.env.LIST_TRIES||1) && !ids.size;a++){
    await p.goto(`https://www.facebook.com/ads/library/?active_status=all&ad_type=all&country=JP&view_all_page_id=${pid}&search_type=page&media_type=all`,{waitUntil:'domcontentloaded',timeout:60000});
    await p.waitForTimeout(10000);
    for(let s=0;s<8;s++){ const t=await p.innerText('body'); for(const m of t.matchAll(/ライブラリID[:：]\s*(\d+)/g)) ids.add(m[1]);
      await p.evaluate(()=>window.scrollTo(0,document.body.scrollHeight)); await p.waitForTimeout(2500); }
    if(!ids.size) await p.waitForTimeout(20000);
  }
  await p.close(); return [...ids];
}
(async()=>{
  const b=await chromium.launch(); const ctx=await b.newContext({locale:'ja-JP',viewport:{width:1280,height:1600}});
  for (const s of seeds){
    if (out.pages[s.advertiser]?.done && (out.pages[s.advertiser].listed || !process.env.RELIST)) continue;
    const seed=await openAd(ctx, s.seed_id);
    const pm=seed&&seed.page.match(/facebook\.com\/([^/?]+)\/?$/); const pid=pm?pm[1]:'';
    let ids=[]; if(/^\d+$/.test(pid)) ids=await listPage(ctx,pid);
    const listed=ids.length>0;
    for(const k of (s.known_ids||[s.seed_id])) if(!ids.includes(k)) ids.push(k);
    out.pages[s.advertiser]={page_id:pid,page_url:seed?seed.page:'',ids,listed,done:false}; save();
    for (const id of ids){
      if (out.ads[id]) continue;
      const r=id===s.seed_id?seed:await openAd(ctx,id);
      if(!r){ out.ads[id]={advertiser:s.advertiser,error:'広告を開けず'}; save(); continue; }
      const pt=parseText(r.text);
      r.sigs.forEach(g=>{out.sigs[g]=(out.sigs[g]||0)+1});
      out.ads[id]={advertiser:s.advertiser,page_name:r.pageName,...pt,sigs:r.sigs,multi:r.multi,videos:r.videos,imgs:r.imgs,
        btns:[...new Set(r.btns)],landing:[...new Set(r.links.map(decode))],videoText:r.text.includes('この動画の再生で')};
      save();
    }
    out.pages[s.advertiser].done=true; save();
    console.log(`${s.advertiser}: page ${pid}, ${ids.length}件`);
  }
  await b.close(); console.log('DONE');
})();
