const fs=require('fs'),vm=require('vm');
let NOW=Date.parse('2026-11-30T10:00:00+08:00');
const RealDate=Date;
class FDate extends RealDate{constructor(...a){a.length?super(...a):super(NOW)} static now(){return NOW}}
const pushes=[],replies=[];
function mkSheet(name){const s={name,data:[],
 getLastRow(){return s.data.length},getLastColumn(){return Math.max(0,...s.data.map(r=>r.length))},
 getRange(r,c,nr=1,nc=1){return{setValues(v){for(let i=0;i<nr;i++)for(let j=0;j<nc;j++){(s.data[r-1+i]=s.data[r-1+i]||[])[c-1+j]=v[i][j]}return this},
  setValue(v){(s.data[r-1]=s.data[r-1]||[])[c-1]=v},getValue(){return s.data[r-1][c-1]},
  getValues(){const w=s.getLastColumn();return s.data.slice(r-1,r-1+nr).map(row=>Array.from({length:w},(_,j)=>row[c-1+j]===undefined?'':row[c-1+j]))},setFontWeight(){return this}}},
 setFrozenRows(){},appendRow(v){s.data.push(v.slice())},deleteRow(i){s.data.splice(i-1,1)},deleteRows(i,n){s.data.splice(i-1,n)}};return s}
const sheets={};const ss={getId(){return 'SID'},setSpreadsheetTimeZone(){},getSheetByName(n){return sheets[n]||null},insertSheet(n){return sheets[n]=mkSheet(n)},getSheets(){return Object.values(sheets)},deleteSheet(s){delete sheets[s.name]}};
sheets['工作表1']=mkSheet('工作表1');
const props={LINE_TOKEN:'x'};
const ctx={Date:FDate,console,JSON,String,Math,Number,isNaN,Array,Object,Error,
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>props[k]=v,deleteProperty:k=>delete props[k]})},
 SpreadsheetApp:{create:()=>ss,openById:()=>ss},
 CacheService:{getScriptCache:()=>({get:()=>null,put(){}})},
 LockService:{getScriptLock:()=>({waitLock(){},tryLock(){return true},releaseLock(){}})},
 Utilities:{getUuid:()=>'ab-cd',formatDate:(d)=>new RealDate(d.getTime()+8*3600e3).toISOString().slice(5,16).replace('T',' ').replace('-','/')},
 ContentService:{createTextOutput:t=>t},
 ScriptApp:{getProjectTriggers:()=>[],newTrigger:()=>{const b={timeBased:()=>b,everyMinutes:()=>b,atHour:()=>b,everyDays:()=>b,inTimezone:()=>b,create:()=>b};return b},getService:()=>({getUrl:()=>'https://x/exec'})},
 UrlFetchApp:{fetch(url,o){if(/push|multicast/.test(url)){pushes.push(JSON.parse(o.payload));return{getResponseCode:()=>200,getContentText:()=>'{}'}}
  if(/reply/.test(url)){replies.push(JSON.parse(o.payload).messages[0].text);return{getResponseCode:()=>200,getContentText:()=>'{}'}}
  if(/summary/.test(url))return{getResponseCode:()=>200,getContentText:()=>'{"groupName":"中友店-王小姐團體"}'};
  const m=url.match(/member\/(\w+)|profile\/(\w+)/);return{getResponseCode:()=>200,getContentText:()=>JSON.stringify({displayName:'名_'+(m[1]||m[2])})}}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(process.argv[2],'utf8'),ctx);
const post=(ev,k='abcd')=>ctx.doPost({parameter:{k},postData:{contents:JSON.stringify({events:[ev]})}});
const gmsg=(uid,text,type='text')=>post({type:'message',timestamp:NOW,source:{type:'group',groupId:'G1',userId:uid},message:{type,text}});
const pend=()=>sheets['待回問題'].data.slice(1).map(r=>[r[3],r[5],r[6]].join('|'));
let fail=0;const ok=(c,m)=>{console.log((c?'✅':'❌')+' '+m);if(!c)fail++};
ctx.setup();
ok(props.WEBHOOK_KEY==='abcd'&&props.BIND_CODE,'setup 產生暗號與綁定碼');
ok(!sheets['工作表1'],'刪掉預設空白分頁');
// 綁定
post({type:'message',replyToken:'r',source:{type:'user',userId:'BOSS'},message:{type:'text',text:'綁定 '+props.BIND_CODE}});
ok(sheets['通知對象'].data.length===2&&replies[0].includes('綁定完成'),'經營者綁定成功');
post({type:'message',replyToken:'r',source:{type:'user',userId:'X'},message:{type:'text',text:'綁定 000000'}});
ok(sheets['通知對象'].data.length===2,'錯的綁定碼不收');
// 暗號錯
gmsg('C1','請問明天還有位子嗎');
ok(sheets['待回問題'].data.length===2,'客人問題開始計時');
post({type:'message',timestamp:NOW,source:{type:'group',groupId:'G1',userId:'C9'},message:{type:'text',text:'請問?'}},'wrong');
ok(sheets['待回問題'].data.length===2,'暗號錯的網址不處理');
ok(sheets['群組'].data[1][1]==='中友店-王小姐團體','群組名稱自動抓到');
NOW+=3*60e3; gmsg('C1','大概8位');           // 客人自己補充（非問句）不算回覆
ok(pend()[0].endsWith('待回'),'客人自己補充不算回覆');
NOW+=2*60e3; gmsg('C1','幾點可以到？');        // 追問併入
ok(sheets['待回問題'].data.length===2&&pend()[0].includes('幾點可以到'),'客人追問併入原問題、不重新計時');
NOW+=4*60e3; ctx.checkPending();
ok(pushes.length===0,'9 分鐘還不提醒');
NOW+=1*60e3; ctx.checkPending();
ok(pushes.length===1&&pushes[0].to==='BOSS','10 分鐘私訊經營者');
console.log('---- 提醒內容 ----\n'+pushes[0].messages[0].text+'\n------');
ctx.checkPending(); ok(pushes.length===1,'同一則不重複提醒');
gmsg('S1','有的，幫您保留 14:00');
ok(pend()[0].endsWith('已回覆')&&sheets['待回問題'].data[1][9]==='名_S1','店員回覆後結案、記下回覆者');
// 兩位客人同時問
gmsg('C2','可以帶外食嗎'); NOW+=60e3; gmsg('C3','停車場在哪？');
ok(pend().filter(x=>x.endsWith('待回')).length===2,'兩位客人各自計時');
NOW+=60e3; gmsg('S1','',"sticker");
ok(pend().filter(x=>x.endsWith('待回')).length===0,'店員回貼圖也算回覆');
// 合併提醒
gmsg('C4','有素食嗎'); gmsg('C5','怎麼付款？'); NOW+=11*60e3; ctx.checkPending();
ok(pushes.length===2&&pushes[1].messages[0].text.includes('（2 則）'),'同一分鐘多則合併成一則');
// 不監控
sheets['群組'].data[1][3]='N'; gmsg('C6','請問有開嗎'); ok(sheets['待回問題'].data.length===6,'監控設 N 的群組不計時');
sheets['群組'].data[1][3]='Y';
// 問句判斷
const Q=['請問明天有開嗎','幾點關門','這個多少錢','可以改時間嗎','那小孩呢','有停車位？'],N=['好的謝謝','大概8位','收到','14:00 見','👍'];
ok(Q.every(ctx.isQuestion_)&&!N.some(ctx.isQuestion_),'問句判斷：'+Q.filter(t=>!ctx.isQuestion_(t)).concat(N.filter(ctx.isQuestion_)).join(',')||'全對');
// 狀態指令
post({type:'message',replyToken:'r',source:{type:'user',userId:'BOSS'},message:{type:'text',text:'狀態'}});
ok(replies.at(-1).includes('監控中群組：1'),'私訊「狀態」可查：'+replies.at(-1).replace('\n',' / '));
// 清理
NOW+=91*86400e3; ctx.dailyCleanup();
ok(sheets['紀錄'].data.length===1&&sheets['待回問題'].data.length===1,'清理 90 天前已結案資料');
console.log(fail?'有 '+fail+' 項失敗':'全部通過');
