const {chromium}=require('playwright');
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1800,height:900},deviceScaleFactor:+process.argv[3]||1});
await p.goto('file://'+process.cwd()+'/mindmap.html');await p.waitForTimeout(300);await p.screenshot({path:process.argv[2]});await b.close();})();
