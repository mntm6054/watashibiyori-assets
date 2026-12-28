// 占いのいい日さがし（ヌナが買った道具）から、指定した日の「暦」の文を取り出す。
// 使い方: node nagi-ops/tools/iihi.js 2027-01-08
// 出力: その日の見出し・どんな日・伸びた5つの形（5つ）・暦の最初の2〜3行。中身はリポジトリに保存しない。
const {chromium}=require('playwright');
(async()=>{
  const d=process.argv[2]; if(!/^\d{4}-\d{2}-\d{2}$/.test(d||'')){console.log('日付を 2027-01-08 の形で');process.exit(1)}
  const [Y,M,D]=d.split('-').map(Number);
  const b=await chromium.launch();const p=await b.newPage();
  await p.goto('https://uranai-iihi.netlify.app/',{waitUntil:'networkidle',timeout:60000});
  await p.getByRole('button',{name:'暦',exact:true}).first().click();
  const now=new Date(Date.now()+9*3600e3);let diff=(Y-now.getUTCFullYear())*12+(M-1-now.getUTCMonth());
  for(;diff>0;diff--)await p.getByRole('button',{name:'次の月'}).click();
  for(;diff<0;diff++)await p.getByRole('button',{name:'前の月'}).click();
  const cells=p.locator('button').filter({hasText:new RegExp('^'+D+'(\\D|$)')});
  await cells.first().click();await p.waitForTimeout(300);
  const out=await p.evaluate(async()=>{
    const hs=[...document.querySelectorAll('h3')];const sec=h=>hs.find(x=>x.textContent.trim()==h);
    const r=[];const h2=document.querySelector('#detail h2, .detail h2, h2');
    const day=sec('どんな日');if(day){r.push('【どんな日】');day.nextElementSibling.querySelectorAll('li').forEach(li=>r.push('・'+li.textContent.trim()))}
    const s5=sec('伸びた5つの形で作る');
    if(s5){const sg=s5.nextElementSibling,sz=sg.nextElementSibling;const bs=[...sg.querySelectorAll('button')];
      for(const bt of bs){bt.click();await new Promise(z=>setTimeout(z,80));
        const z=s5.nextElementSibling.nextElementSibling;r.push('【伸びた形：'+bt.textContent.trim()+'】');r.push(z.innerText.replace(/コピー\s*$/,'').trim())}}
    const hk=sec('占術に合わせた、最初の2〜3行');
    if(hk){r.push('【暦の最初の2〜3行】');let n=hk.nextElementSibling;while(n&&n.tagName!='H3'){const t=n.innerText.replace(/コピー\s*$/,'').trim();if(t)r.push(t+'\n--');n=n.nextElementSibling}}
    return r.join('\n')});
  console.log(d+'\n'+out);await b.close()})().catch(e=>{console.log('開けませんでした：'+e.message);process.exit(1)});
