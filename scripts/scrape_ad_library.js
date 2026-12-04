const { chromium } = require('playwright');
const fs = require('fs');
const src=fs.readFileSync(__dirname+'/keywords_and_parser.js','utf8');
const Q=eval('('+src.match(/const Q = (\{[\s\S]*?\n\});/)[1]+')');
const parse=eval('('+src.match(/function parse\(t\)\{[\s\S]*?\n\}/)[0]+')');
async function run(kw){
  const b=await chromium.launch();
  const p=await b.newPage({locale:'ja-JP'});
  let best={total:'',ads:[]};
  try{
    await p.goto('https://www.facebook.com/ads/library/?active_status=active&ad_type=all&country=JP&q='+encodeURIComponent(kw)+'&search_type=keyword_exact_phrase&media_type=all',{waitUntil:'domcontentloaded',timeout:60000});
    await p.waitForTimeout(10000);
    for(let s=0;s<6;s++){
      const t=await p.innerText('body');
      const r=parse(t); r.total=(t.match(/検索結果: ([^\n]*)/)||[,''])[1];
      if(r.ads.length>=best.ads.length) best=r;
      await p.evaluate(()=>window.scrollTo(0,document.body.scrollHeight));
      await p.waitForTimeout(3000);
    }
  }catch(e){console.error('ERR',kw,e.message);}
  await b.close();
  return best;
}
(async()=>{
  const out=[];
  for(const [cat,kws] of Object.entries(Q)) for(const kw of kws){
    let r;
    for(let a=0;a<3;a++){ r=await run(kw); if(r.ads.length) break; await new Promise(x=>setTimeout(x,15000)); }
    console.log(cat,kw,r.total,r.ads.length);
    out.push({cat,kw,...r});
    fs.writeFileSync('raw2.json',JSON.stringify(out,null,1));
  }
})();
