const SS=SpreadsheetApp, P=PropertiesService, summary='學期總表', config='配分設定';
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('雲端成績簿｜教師實作課')}
function setup_(){const b=SS.getActive();if(b.getSheets().length!==1||b.getSheets()[0].getLastRow())throw Error('請使用全新的空白試算表');P.getScriptProperties().setProperty('template',b.getId())}
function clean_(v){v=String(v||'').trim();if(!v||v.length>60||/^[=+@-]|[\[\]*?:\/\\\n\r]/.test(v))throw Error('請使用簡短文字，避免特殊符號或空白名稱');return v}
function weights_(rows){
 const w=new Map();
 for(const [k,v] of rows){let key=clean_(k);if(w.has(key)||!(+v>0&&+v<=100))throw Error('類別不能重複，配分須大於零');w.set(key,+v)}
 if(Math.abs([...w.values()].reduce((a,b)=>a+b,0)-100)>1e-7)throw Error('配分合計須為 100');return w
}
function style_(s,n){s.setFrozenRows(2);s.setFrozenColumns(2);s.getRange(1,1,2,n).setBackground('#126759').setFontColor('white').setFontWeight('bold');s.setColumnWidths(1,n,128);s.setColumnWidth(1,168)}
function createBook(x){
 let title=clean_(x.title), w=weights_(x.rows), count=Number(x.count);
 if(!Number.isInteger(count)||count<1||count>80||w.size>10||!['欄位','分頁','檔案'].includes(x.mode))throw Error('請檢查設定');
 let template=DriveApp.getFileById(P.getScriptProperties().getProperty('template'));
 let folder=DriveApp.createFolder(title), book=SS.openById(template.makeCopy('00 '+title,folder).getId());
 let main=book.getSheets()[0].setName(summary), cfg=book.insertSheet(config);
 let id=Utilities.getUuid();
 cfg.getRange(1,1,2,4).setValues([['評量類別','配分 %','預設新增方式','資料夾 ID'],['下方可修改','合計 100',x.mode,folder.getId()]]);
 cfg.getRange('E1:F2').setValues([['成績簿識別碼','人數'],[id,count]]);
 cfg.getRange(3,1,w.size,2).setValues([...w]);style_(cfg,6);
 let roster=Array.from({length:count},(_,i)=>[i+1,'']);
 main.getRange(3,1,count,2).setValues(roster);main.getRange(3,2,count).setBackground('#fff1c6');
 for(const k of w.keys())source_(book.insertSheet((book.getSheets().length-1)+' '+k),k,id,roster,'第 1 次');
 SS.flush();sync_(book);book.setActiveSheet(main);SS.flush();return book.getUrl()
}
function column_(s,c,n,label){
 if(c>s.getMaxColumns())s.insertColumnAfter(c-1);
 s.getRange(1,c,2,1).setValues([[label],[100]]).setBackground('#126759').setFontColor('white');
 s.getRange(3,c,n).setBackground('#ecf8f4').setDataValidation(SS.newDataValidation().requireFormulaSatisfied('=OR(ISBLANK(INDIRECT(ADDRESS(ROW(),COLUMN()))),ISNUMBER(INDIRECT(ADDRESS(ROW(),COLUMN()))),INDIRECT(ADDRESS(ROW(),COLUMN()))="缺考",INDIRECT(ADDRESS(ROW(),COLUMN()))="待補")').setAllowInvalid(false).build())
}
function source_(s,k,id,r,label){
 s.getRange('A1:B2').setValues([['座號',k],['下方填分數 →','右側填滿分 →']]);s.getRange('A1').setNote(id);s.getRange('B1').setNote(Utilities.getUuid());
 s.getRange(3,1,r.length,2).setValues(r);style_(s,3);column_(s,3,r.length,label)
}
function onOpen(){SS.getUi().createMenu('成績管理').addItem('新增一次評量','addGrade').addItem('更新總表與姓名','refresh').addItem('每小時自動更新','enableSync').addItem('停止自動更新','disableSync').addToUi()}
function settings_(b){
 let s=b.getSheetByName(config),[,,mode,folder,id,n]=s.getRange('A2:F2').getValues()[0];
 let w=weights_(s.getRange(3,1,s.getLastRow()-2,2).getValues()),r=b.getSheetByName(summary).getRange(3,1,n,2).getValues();
 if(r.some(([a,name],i)=>a!==i+1||String(name).startsWith('=')))throw Error('請保持總表座號從 1 依序排列，姓名不得以等號開頭');
 let parents=DriveApp.getFileById(b.getId()).getParents();if(!parents.hasNext()||parents.next().getId()!==folder)throw Error('請將主檔放回原本的成績資料夾');return {mode,folder,id,n,w,r}
}
function addGrade(){
 let b=SS.getActive(),u=SS.getUi(),s=b.getActiveSheet(),{mode,folder,id,n,w,r}=settings_(b);
 let k=s.getRange('B1').getValue();if(!w.has(k)||s.getRange('A1').getNote()!==id)return u.alert('請先點選要新增的評量分頁，例如「1 小考」。');
 let q=u.prompt('新增「'+k+'」','輸入評量名稱，例如「第三課」。預設新增'+mode+'，可在配分設定 C2 修改。',u.ButtonSet.OK_CANCEL);
 if(q.getSelectedButton()!==u.Button.OK)return;
 let label=clean_(q.getResponseText());
 if(mode==='欄位'){let c=s.getLastColumn()+1;column_(s,c,n,label);s.getRange(3,c).activate()}
 else if(mode==='分頁'){let tab=b.insertSheet(k.slice(0,30)+' '+label);source_(tab,k,id,r,label);b.setActiveSheet(tab)}
 else if(mode==='檔案'){let f=SS.create(k+' '+label);DriveApp.getFileById(f.getId()).moveTo(DriveApp.getFolderById(folder));source_(f.getSheets()[0],k,id,r,label);u.showModalDialog(HtmlService.createHtmlOutput('<a target="_blank" href="'+f.getUrl()+'">開啟新評量檔案 ↗</a>'),'已建立評量')}
 else throw Error('C2 請填欄位、分頁或檔案')
}
function collect_(data,w,acc,n){
 let k=data[0][1];if(!w.has(k)||data.length!==n+2)throw Error('類別或名單不符');
 let seen=new Set();
 for(let i=2;i<data.length;i++){
 let a=data[i][0];if(!Number.isInteger(a)||a<1||a>n||seen.has(a))throw Error('座號錯誤或重複');seen.add(a);
 for(let j=2;j<data[0].length;j++){
 let v=data[i][j],max=data[1][j];
 if(!data[0][j]||typeof max!=='number'||max<=0)throw Error('請檢查第 '+(j+1)+' 欄標題與滿分');
 if(v===''||v==='缺考'||v==='待補')continue;
 if(typeof v!=='number'||v<0||v>max)throw Error('座號 '+a+' 的「'+data[0][j]+'」分數有誤');
 acc[a-1].get(k).push(v/max*100)
 }}
}
function results_(acc,w){return acc.map(m=>{
 let total=0,values=[...w].map(([k,p])=>{let arr=m.get(k);if(!arr.length)return '';let avg=arr.reduce((a,b)=>a+b,0)/arr.length;total+=avg*p/100;return avg});
 return [...values,values.includes('')?'未齊':total]
})}
function sync_(b){
 let lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
 let {folder,id,n,w,r}=settings_(b),acc=r.map(()=>new Map([...w.keys()].map(k=>[k,[]]))),num=0;
 let seenTabs=new Set();function read(f){for(let s of f.getSheets()){
 if(s.getRange('A1').getNote()!==id)continue;
 let key=s.getRange('B1').getNote();if(!key||seenTabs.has(key))throw Error('發現重複或缺少識別碼的評量：'+s.getName()+'。請使用成績管理選單新增。');seenTabs.add(key);let data=s.getDataRange().getValues();
 try{collect_(data,w,acc,n)}catch(e){throw Error(f.getName()+'／'+s.getName()+'：'+e.message)}
 if(f.getId()===b.getId())s.getRange(3,2,n).setValues(data.slice(2).map(row=>[r[row[0]-1][1]]));num++
 }}
 read(b);let files=DriveApp.getFolderById(folder).getFilesByType(MimeType.GOOGLE_SHEETS);
 while(files.hasNext()){let f=files.next();if(f.getId()!==b.getId()&&!f.getName().startsWith('00 ')){let other=SS.openById(f.getId());if(!other.getSheetByName(config))read(other)}}
 let t=b.getSheetByName(summary),c=w.size+3;
 t.getRange(1,1,2,c).setValues([['座號','姓名',...w.keys(),'加權成績'],['更新 '+Utilities.formatDate(new Date(),'Asia/Taipei','MM/dd HH:mm'),'在下方填寫',...[...w.values()].map(v=>v+'%'),'暫計']]);style_(t,c);
 t.getRange(3,3,n,c-2).setValues(results_(acc,w)).setNumberFormat('0.00');
 SS.flush();return num
 }finally{lock.releaseLock()}
}
function refresh(){let b=SS.getActive();b.toast('已彙整 '+sync_(b)+' 個評量分頁','更新成功')}
function disableSync(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='scheduled_').forEach(t=>ScriptApp.deleteTrigger(t))}
function enableSync(){let b=SS.getActive();sync_(b);disableSync();P.getUserProperties().setProperty('book',b.getId());ScriptApp.newTrigger('scheduled_').timeBased().everyHours(1).create();b.toast('已啟用每小時更新')}
function scheduled_(){sync_(SS.openById(P.getUserProperties().getProperty('book')))}

