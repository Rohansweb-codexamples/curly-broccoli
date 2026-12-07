/** Rohans Web App Store backend. Run setup() once, then deploy as a Web App. */
const CFG={SHEET:"Apps",DB:"RW_STORE_DB",ADMIN:"RW_STORE_ADMIN"};
function setup(){
 const p=PropertiesService.getScriptProperties();let id=p.getProperty(CFG.DB),ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.create("Rohans Web App Store");
 p.setProperty(CFG.DB,ss.getId());let sh=ss.getSheetByName(CFG.SHEET)||ss.insertSheet(CFG.SHEET);
 if(sh.getLastRow()===0){sh.appendRow(["id","name","category","tagline","description","url","icon","image","featured","status","createdAt","updatedAt"]);sh.setFrozenRows(1);sh.getRange(1,1,1,12).setFontWeight("bold").setBackground("#ff792e");}
 if(sh.getLastRow()===1){
  const now=new Date().toISOString();
  sh.getRange(2,1,6,12).setValues([
   ["games-hub","Games Hub","Games","Your browser game collection","Explore a collection of browser games in the Rohans Web Games Hub.","https://gamehub.rohansweb.co.uk/","GH","",true,"published",now,now],
   ["christmas-world","Christmas World","Games","A festive world to explore","Explore the Christmas calendar, village and festive activities.","https://home.rohansweb.co.uk/Xmas/","XW","",true,"published",now,now],
   ["nature-race","NatureRace","Games","Race through the outdoors","A nature-themed racing game from Rohans Web.","https://home.rohansweb.co.uk/NatureRace/","NR","",false,"published",now,now],
   ["three-seeds","Three Seeds Resources","Education","Resources for curious minds","Learning resources, topics and presentations.","https://3seeds.rohansweb.co.uk/","3S","",true,"published",now,now],
   ["sprout","Sprout","Creative","Create and publish websites","Build and publish your own websites with Sprout.","https://home.rohansweb.co.uk/sprout/","SP","",false,"published",now,now],
   ["galaxy-explorer","Galaxy Explorer","Games","Explore the galaxy","Travel through an interactive 3D galaxy.","https://home.rohansweb.co.uk/Galaxy-Explorer/index.html","GE","",false,"published",now,now]
  ]);
 }
 if(!p.getProperty(CFG.ADMIN)){let pw=Utilities.getUuid().replace(/-/g,"").slice(0,20);p.setProperty(CFG.ADMIN,pw);Logger.log("ADMIN PASSWORD: "+pw);}
 Logger.log("Database: "+ss.getUrl());Logger.log("Copy the ADMIN PASSWORD from this execution log.");
}
function resetAdminPassword(){let pw=Utilities.getUuid().replace(/-/g,"").slice(0,22);PropertiesService.getScriptProperties().setProperty(CFG.ADMIN,pw);Logger.log("NEW ADMIN PASSWORD: "+pw);}
function doGet(e){let p=e.parameter||{},out;try{let action=p.action||"apps";if(action==="apps")out={ok:true,apps:read_().filter(a=>a.status==="published")};else if(action==="adminApps"){auth_(p.key);out={ok:true,apps:read_()};}else out={ok:false,error:"Unknown action"};}catch(x){out={ok:false,error:x.message};}let s=JSON.stringify(out),cb=String(p.callback||"");if(cb&&/^[\w$]+$/.test(cb))return ContentService.createTextOutput(cb+"("+s+")").setMimeType(ContentService.MimeType.JAVASCRIPT);return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);}
function doPost(e){let out;try{let raw=e.parameter&&e.parameter.payload;if(!raw)throw Error("Missing payload");let p=JSON.parse(raw);auth_(p.key);if(p.action==="adminApps")out={ok:true,apps:read_()};else if(p.action==="saveApp")out=save_(p.app||{});else if(p.action==="deleteApp")out=remove_(p.id);else throw Error("Unknown action");}catch(x){out={ok:false,error:x.message};}let json=JSON.stringify(out).replace(/</g,"\\u003c");return HtmlService.createHtmlOutput('<script>(function(){var message={type:"rw-api",result:'+json+'};try{window.top.postMessage(message,"*");}catch(e){try{parent.postMessage(message,"*");}catch(ignore){}}})();</script>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);}
function read_(){let v=sheet_().getDataRange().getValues();if(v.length<2)return[];let h=v[0];return v.slice(1).filter(r=>r[0]).map(r=>{let a={};h.forEach((k,i)=>a[k]=r[i]);a.featured=a.featured===true||String(a.featured)==="true";a.status=String(a.status||"draft");return a;});}
function save_(a){let name=clean_(a.name,70),url=safe_(a.url),image=a.image?safe_(a.image):"";if(!name)throw Error("App name is required");if(!url)throw Error("Enter a valid http or https app URL");if(a.image&&!image)throw Error("Icon image URL is invalid");let lock=LockService.getScriptLock();lock.waitLock(10000);try{let sh=sheet_(),v=sh.getDataRange().getValues(),id=clean_(a.id,80)||Utilities.getUuid(),now=new Date().toISOString(),idx=-1,created=now;for(let i=1;i<v.length;i++)if(String(v[i][0])===id){idx=i+1;created=v[i][10]||now;break;}let row=[id,name,clean_(a.category,40)||"Other",clean_(a.tagline,70),clean_(a.description,350),url,clean_(a.icon,3),image,a.featured===true,a.status==="published"?"published":"draft",created,now];if(idx>0)sh.getRange(idx,1,1,row.length).setValues([row]);else sh.appendRow(row);return{ok:true,id:id};}finally{lock.releaseLock();}}
function remove_(id){if(!id)throw Error("Missing app ID");let sh=sheet_(),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)){sh.deleteRow(i+1);return{ok:true};}throw Error("App not found");}
function sheet_(){let id=PropertiesService.getScriptProperties().getProperty(CFG.DB);if(!id)throw Error("Run setup() in Apps Script first");let ss=SpreadsheetApp.openById(id),sh=ss.getSheetByName(CFG.SHEET);if(!sh)throw Error("Apps sheet missing; run setup() again");return sh;}
function auth_(key){let p=PropertiesService.getScriptProperties().getProperty(CFG.ADMIN);if(!p)throw Error("Run setup() first");if(!key||String(key)!==p)throw Error("Incorrect admin password");}
function clean_(v,n){return String(v==null?"":v).replace(/[<>]/g,"").trim().slice(0,n);}
function safe_(v){v=String(v||"").trim();if(v.indexOf("https://")!==0&&v.indexOf("http://")!==0)return "";for(let i=0;i<v.length;i++){if(v.charCodeAt(i)<=32)return "";}return v;}
