import { chromium } from 'playwright';
import fs from 'node:fs/promises';
const output='showcase/consulting/assets';
await fs.mkdir(output,{recursive:true});
await fs.rm(output+'/07-clinic-workspace.png',{force:true});
const browser=await chromium.launch({headless:true,args:['--no-sandbox']});
const page=await browser.newPage({viewport:{width:1536,height:960},deviceScaleFactor:1.25});
const tasks=[
  {file:'01-tms-overview.png',name:'TMS Tracker - Overview',url:'https://brendannyates.github.io/tms-tracker/demo-v2-original.html'},
  {file:'02-tms-schedule.png',name:'TMS Tracker - Scheduling',url:'https://brendannyates.github.io/tms-tracker/demo-v2-original.html',click:'Schedule'},
  {file:'03-esketamine-overview.png',name:'Esketamine Tracker - Treatment Scheduling',url:'https://brendannyates.github.io/esk-tracker/taskpane.html?demo=1',click:'Schedule'},
  {file:'04-esketamine-medication.png',name:'Esketamine Tracker - Medication Operations',url:'https://brendannyates.github.io/esk-tracker/taskpane.html?demo=1',click:'Meds'},
  {file:'05-ir-portal.png',name:'IR Portal - Workflows',url:'https://brendannyates.github.io/IR-Portal/taskpane.html?demo=1'},
  {file:'06-eligibility-benefits.png',name:'Eligibility - Benefits & Patient Responsibility',url:'https://brendannyates.github.io/sohar-eligibility-addin/dashboard.html?fees=1#benefits'},
  {file:'07-portfolio-gallery.png',name:'Portfolio - Application Directory',url:'https://brendannyates.github.io/projects-app/showcase/'},
  {file:'08-project-management.png',name:'Project Management - Overview',url:'https://brendannyates.github.io/projects-app/?demo=1'},
  {file:'09-bay-planning.png',name:'Clinical Bay Planning - Builder',url:'https://brendannyates.github.io/bay-map-builder/'}
];
const items=[];
const pharmacy=/\b(?:Besse|Genoa|CVS|Walgreens|Rite\s*Aid|Safeway\s*Pharmacy|Walmart\s*Pharmacy)\b/gi;
const brand=/\b(?:Mindful Health Solutions|Radial Health)\b/gi;
for(const task of tasks){
 const consoleErr=[];
 page.removeAllListeners('console');
 page.on('console',msg=>{if(msg.type()==='error')consoleErr.push(msg.text().slice(0,100))});
 const r=await page.goto(task.url,{waitUntil:'domcontentloaded',timeout:40000});
 await page.waitForTimeout(1300);
 if(task.file==='05-ir-portal.png'){
  try{
    const field=page.locator('#whoNew');
    if(await field.isVisible({timeout:500})){
      await field.fill('Consulting Demo');
      const btn=page.locator('button[data-act="addUser"]');
      if(await btn.isVisible({timeout:700}))await btn.click({timeout:1700});
      await page.waitForTimeout(700);
    }
  }catch(e){console.log('IR ONBOARDING',e.message.slice(0,150))}
 }
 if(task.click){
  try{
    const b=page.getByRole('button',{name:new RegExp('^'+task.click+'(?:\\s|$)','i')}).first();
    if(await b.isVisible({timeout:900}))await b.click({timeout:2000});
  }catch(e){console.log('NAVIGATION',task.file,e.message.slice(0,110))}
 }
 if(task.file==='03-esketamine-overview.png'){
   try{ await page.getByRole('button',{name:/Mon 12\/21/}).first().click({timeout:1900});await page.waitForTimeout(300); }catch(e){console.log('ESK DATE',e.message.slice(0,120))}
 }
 if(task.file==='09-bay-planning.png'){
   try{
     await page.getByRole('button',{name:'Start from a template'}).click({timeout:2500});
     await page.locator('button[data-act="tpl"][data-id="one-room"]').click({timeout:2500});
     await page.waitForTimeout(700);
   }catch(e){console.log('BAY TEMPLATE',e.message.slice(0,120))}
 }
 await page.waitForTimeout(450);
 await page.evaluate(({sourcePharmacy,sourceBrand})=>{
   const pharmacies=new RegExp(sourcePharmacy,'gi'), brands=new RegExp(sourceBrand,'gi');
   const walker=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);
   let node;
   while(node=walker.nextNode()){
     if(!node.nodeValue || !node.nodeValue.trim() || node.parentElement?.closest('script,style,noscript'))continue;
     node.nodeValue=node.nodeValue.replace(pharmacies,'Partner Pharmacy').replace(brands,'Healthcare Organization');
   }
   for(const el of document.querySelectorAll('[placeholder],[title],[aria-label],[alt],input[value]')){
     for(const attr of ['placeholder','title','aria-label','alt','value']){
       if(el.hasAttribute(attr))el.setAttribute(attr,el.getAttribute(attr).replace(pharmacies,'Partner Pharmacy').replace(brands,'Healthcare Organization'));
     }
   }
   const css=document.createElement('style');
   css.id='consulting-redactions';
   css.textContent='img,picture,[role="img"],[class*="logo" i],[id*="logo" i],svg[aria-label*="logo" i]{visibility:hidden!important}*,*:before,*:after{background-image:none!important}header .mark{visibility:hidden!important}body{scroll-behavior:auto!important}';
   document.head.appendChild(css);
 },{sourcePharmacy:pharmacy.source,sourceBrand:brand.source});
 const content=await page.locator('body').innerText({timeout:10000}).catch(()=> '');
 const matches=content.match(pharmacy)||[];
 if(matches.length)throw new Error(task.file+': pharmacy redaction failed '+matches.join(','));
 await page.screenshot({path:output+'/'+task.file,animations:'disabled',timeout:20000});
 const stats=await fs.stat(output+'/'+task.file);
 console.log('SCREENSHOT',JSON.stringify({file:task.file,http:r?.status(),bytes:stats.size,visibleText:content.length,consoleErrors:consoleErr.slice(0,2)}));
 items.push({file:task.file,name:task.name,original:task.url,description:'Original interface with logos and pharmacy names redacted for consulting'});
}
await browser.close();
await fs.writeFile('showcase/consulting/screenshots.json',JSON.stringify(items,null,2));
