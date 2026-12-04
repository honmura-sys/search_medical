// 営業リスト医院・地名キーワードで広告ライブラリ（日本、配信中＋過去）を検索し、結果をJSONに保存する。
// 0件のときは対照キーワードで不調でないか確かめ、不調なら待って再検索する。
const { chromium } = require('playwright');
const fs = require('fs');
const [qfile, outfile] = process.argv.slice(2);
const Q = JSON.parse(fs.readFileSync(qfile));   // [{no, name, q, st, status}]
function parse(t){
  const total=(t.match(/検索結果: ([^\n]*)/)||[,''])[1];
  const parts=t.split('広告の詳細を見る'); const ads=[];
  for(let i=1;i<parts.length;i++){
    const prev=parts[i-1].split(/ライブラリID/).slice(-2).join('ライブラリID');
    const id=[...parts[i-1].matchAll(/ライブラリID[:：]\s*(\d+)/g)].pop();
    const dt=[...parts[i-1].matchAll(/(\d{4}\/\d{2}\/\d{2})(?:\s*[-～〜]\s*(\d{4}\/\d{2}\/\d{2}))?/g)].pop();
    const status=/非アクティブ/.test(prev.split('\n').slice(-30).join('\n'))?'終了':'配信中';
    let lines=parts[i].split('\n').map(s=>s.replace(/​/g,'').trim()).filter(Boolean);
    const si=lines.indexOf('スポンサー広告'); const adv=si>0?lines[si-1]:lines[0];
    let body=lines.slice(si+1); const end=body.findIndex(l=>/^(アクティブ|非アクティブ)$/.test(l)||l.startsWith('ライブラリID'));
    if(end>=0) body=body.slice(0,end);
    ads.push({id:id&&id[1],start:dt&&dt[1],end:dt&&dt[2]||'',status,advertiser:adv,text:body.join(' ').replace(/[\ud800-\udfff]/g,'').slice(0,500)});
  }
  return {total,ads};
}
async function search(b,q,st,status,scrolls){
  const p=await b.newPage({locale:'ja-JP'});
  const url='https://www.facebook.com/ads/library/?active_status='+status+'&ad_type=all&country=JP&q='+encodeURIComponent(q)+'&search_type='+st+'&media_type=all';
  let best={total:'',ads:[],none:false};
  try{
    await p.goto(url,{waitUntil:'domcontentloaded',timeout:60000});
    try{await p.waitForFunction(()=>/ライブラリID|一致する広告はありません/.test(document.body.innerText),{timeout:30000});}catch(e){}
    await p.waitForTimeout(2500);
    for(let s=0;s<=scrolls;s++){
      const t=await p.innerText('body'); const r=parse(t); r.none=t.includes('一致する広告はありません');
      if(r.ads.length>=best.ads.length) best=r;
      if(r.none) break;
      await p.evaluate(()=>window.scrollTo(0,document.body.scrollHeight)); await p.waitForTimeout(3000);
    }
  }catch(e){best.err=e.message.split('\n')[0];}
  await p.close(); return best;
}
(async()=>{
  const out=fs.existsSync(outfile)?JSON.parse(fs.readFileSync(outfile)):[];
  const done=new Set(out.map(o=>o.q+'|'+o.status));
  for(const item of Q){
    if(done.has(item.q+'|'+item.status)) continue;
    let r, note='';
    for(let a=0;a<4;a++){
      const b=await chromium.launch();
      r=await search(b,item.q,item.st||'keyword_unordered',item.status||'all',item.scrolls||2);
      if(r.ads.length){await b.close();break;}
      const ctl=await search(b,'ハイフ','keyword_exact_phrase','active',0);
      await b.close();
      if(ctl.ads.length){note='対照検索で正常を確認した上で0件';break;}
      note='広告ライブラリが不調（対照検索も0件）';
      await new Promise(x=>setTimeout(x,60000*(a+1)));
    }
    out.push({...item,total:r.total,ads:r.ads,note});
    fs.writeFileSync(outfile,JSON.stringify(out,null,1));
    console.log(`${out.length}/${Q.length} ${item.q} → ${r.ads.length}件 ${note}`);
  }
  console.log('DONE');
})();
