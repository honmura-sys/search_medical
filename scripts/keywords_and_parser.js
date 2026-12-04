const { chromium } = require('playwright');
const fs = require('fs');
const Q = {
 '美容外科': ['美容外科','二重整形','脂肪吸引','豊胸'],
 '美容皮膚科': ['美容皮膚科','医療脱毛','ハイフ','シミ取り'],
 '眼科': ['ICL','多焦点眼内レンズ','レーシック','眼科'],
 '歯科（審美・矯正）': ['マウスピース矯正','インプラント','ホワイトニング','セラミック矯正'],
 'AGA・薄毛': ['AGA','薄毛治療'],
 '医療ダイエット': ['GLP-1','メディカルダイエット'],
 '婦人科・その他自由診療': ['婦人科形成','オンライン診療','再生医療'],
};
function parse(t){
  const total=(t.match(/約?([\d,]+)件の結果/)||[])[0]||'';
  const parts=t.split('広告の詳細を見る');
  const ads=[];
  for(let i=1;i<parts.length;i++){
    const prev=parts[i-1];
    const id=[...prev.matchAll(/ライブラリID: (\d+)/g)].pop();
    const dt=[...prev.matchAll(/掲載開始日: ([\d\/]+)/g)].pop();
    const multi=/この広告には複数のバージョンがあります/.test(prev.split(/ライブラリID/).pop());
    let lines=parts[i].split('\n').map(s=>s.replace(/​/g,'').trim()).filter(Boolean);
    const si=lines.indexOf('スポンサー広告');
    const adv=si>0?lines[si-1]:lines[0];
    let body=lines.slice(si+1);
    const end=body.findIndex(l=>/^(アクティブ|非アクティブ)$/.test(l)||l.startsWith('ライブラリID'));
    if(end>=0) body=body.slice(0,end);
    ads.push({id:id&&id[1],start:dt&&dt[1],multi,advertiser:adv,text:body.join(' ').slice(0,400)});
  }
  return {total,ads};
}
(async()=>{
  const b=await chromium.launch();
  const out=[];
  for(const [cat,kws] of Object.entries(Q)) for(const kw of kws){
    const p=await b.newPage({locale:'ja-JP'});
    try{
      await p.goto('https://www.facebook.com/ads/library/?active_status=active&ad_type=all&country=JP&q='+encodeURIComponent(kw)+'&search_type=keyword_exact_phrase&media_type=all',{waitUntil:'domcontentloaded',timeout:60000});
      try{await p.waitForFunction(()=>document.body.innerText.includes('ライブラリID')||document.body.innerText.includes('0件'),{timeout:40000});}catch(e){} await p.waitForTimeout(3000);
      for(let s=0;s<5;s++){await p.mouse.wheel(0,6000);await p.waitForTimeout(2500);}
      const r=parse(await p.innerText('body'));
      console.error(cat,kw,r.total,r.ads.length);
      out.push({cat,kw,...r});
    }catch(e){console.error(cat,kw,'ERR',e.message);}
    await p.close(); await new Promise(r=>setTimeout(r,4000));
  }
  fs.writeFileSync('raw.json',JSON.stringify(out,null,1));
  await b.close();
})();
