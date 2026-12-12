const { chromium } = require('playwright');
(async()=>{const b=await chromium.launch();
for (const [f,w,o] of [['flow.html',1040,'fig_flow.png'],['vars.html',1140,'fig_vars.png']]){
const p=await b.newPage({deviceScaleFactor:2,viewport:{width:w,height:600}});
await p.goto('file://'+__dirname+'/'+f);await p.waitForTimeout(300);await p.locator('.wrap').screenshot({path:__dirname+'/../'+o});}
await b.close()})()
