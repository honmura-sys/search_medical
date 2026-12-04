// 広告ID単位で広告ライブラリを開き、広告カードのスクリーンショットと原寸のクリエイティブ画像を保存する。
// 使い方: node capture_by_id.js judged.json 出力フォルダ 並列数
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
const [src, out, par='3'] = process.argv.slice(2);
fs.mkdirSync(path.join(out,'cards'),{recursive:true}); fs.mkdirSync(path.join(out,'creatives'),{recursive:true});
const ids = JSON.parse(fs.readFileSync(src)).filter(r=>r.medical).map(r=>r.id)
  .filter(id=>!fs.existsSync(path.join(out,'cards',id+'.jpg')));
let next = 0, done = 0;
async function worker(){
  const b = await chromium.launch(); const ctx = await b.newContext({locale:'ja-JP', viewport:{width:1280,height:1600}});
  while (next < ids.length) {
    const id = ids[next++]; const p = await ctx.newPage();
    try {
      for (let a=0; a<3; a++) {
        await p.goto('https://www.facebook.com/ads/library/?id='+id,{waitUntil:'domcontentloaded',timeout:60000});
        try { await p.waitForSelector('div[role=dialog] img', {timeout:20000}); break; } catch(e) { await p.waitForTimeout(8000); }
      }
      await p.waitForTimeout(2500);
      const card = p.locator('div[role=dialog]').filter({hasText:'ライブラリID'}).first();
      let target = card;
      const inner = await card.evaluateHandle(d=>{ let e=[...d.querySelectorAll('span')].find(s=>/ライブラリID/.test(s.textContent)); while(e && !(e.querySelectorAll('img').length && e.getBoundingClientRect().height>300)) e=e.parentElement; return e; });
      if (inner.asElement()) target = inner.asElement();
      await target.screenshot({path:path.join(out,'cards',id+'.jpg'), type:'jpeg', quality:72});
      const srcs = await card.evaluate(d=>[...d.querySelectorAll('img')].filter(i=>i.naturalWidth>=300).map(i=>i.src).slice(0,3));
      for (let k=0;k<srcs.length;k++) { try { const ip = await ctx.newPage(); const res = await ip.goto(srcs[k],{timeout:30000}); if (res && res.ok()) fs.writeFileSync(path.join(out,'creatives',`${id}_${k}.jpg`), await res.body()); await ip.close(); } catch(e){ if(process.env.DBG) console.log('IMGERR', e.message.split('\n')[0]); } }
      done++; if (done % 10 === 0) console.log(`${done}/${ids.length}`);
    } catch(e) { console.log('ERR', id, e.message.split('\n')[0]); }
    await p.close();
  }
  await b.close();
}
Promise.all(Array.from({length:+par}, worker)).then(()=>console.log('DONE', done, '/', ids.length));
