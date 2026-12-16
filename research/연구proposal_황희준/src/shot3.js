const { chromium } = require('playwright');
(async()=>{const b=await chromium.launch();
const p=await b.newPage({deviceScaleFactor:2,viewport:{width:1160,height:900}});
await p.goto('file://'+__dirname+'/framework.html');await p.waitForTimeout(300);
await p.locator('.wrap').screenshot({path:__dirname+'/../fig_framework.png'});
const h=await p.evaluate(()=>document.querySelector('.wrap').offsetHeight);
await p.pdf({path:__dirname+'/../fig_framework.pdf',width:'1120px',height:(h+2)+'px',printBackground:true,pageRanges:'1'});
await b.close()})()
