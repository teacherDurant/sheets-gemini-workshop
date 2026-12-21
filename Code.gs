const SS=SpreadsheetApp, P=PropertiesService, summary='學期總表', config='配分設定';
const TEMPLATE='1u65tYdLvaZhRHbIu0bw6uFfoWdGOIwXVVo8mfnVkakk';
function doGet(){return HtmlService.createHtmlOutput(PAGE).setTitle('雲端成績簿').addMetaTag('viewport','width=device-width, initial-scale=1')}
function wizard(){SS.getUi().showModalDialog(HtmlService.createHtmlOutput(PAGE).setWidth(990).setHeight(680),'建立成績表')}
function clean_(v){v=String(v||'').trim();if(!v||v.includes('｜')||v.length>60||/^[=+@-]|[\[\]*?:\/\\\n\r]/.test(v))throw Error('請使用簡短文字，避免特殊符號或空白名稱');return v}
function weights_(rows){
 const w=new Map();
 for(const [k,v] of rows){let key=clean_(k);if(w.has(key)||!(+v>0&&+v<=100))throw Error('類別不能重複，配分須大於零');w.set(key,+v)}
 if(Math.abs([...w.values()].reduce((a,b)=>a+b,0)-100)>1e-7)throw Error('配分合計須為 100');return w
}
function style_(s,n){s.setFrozenRows(2);s.setFrozenColumns(2);s.getRange(1,1,2,n).setBackground('#126759').setFontColor('white').setFontWeight('bold');s.setColumnWidths(1,n,128);s.setColumnWidth(1,168)}
function createBook(x){
 let title=clean_(x.title), w=weights_(x.rows), count=Number(x.count);
 if(!Number.isInteger(count)||count<1||count>80||w.size>10||!['欄位','分頁','檔案'].includes(x.mode))throw Error('請檢查設定');
 let template=DriveApp.getFileById(TEMPLATE);
 let folder=DriveApp.createFolder(title), book=SS.openById(template.makeCopy('00 '+title,folder).getId());
 let main=book.getSheets()[0].setName(summary), cfg=book.insertSheet(config);
 let id=Utilities.getUuid();
 cfg.getRange(1,1,2,4).setValues([['評量類別','配分 %','預設新增方式','資料夾 ID'],['下方可修改','合計 100','欄位',folder.getId()]]);
 cfg.getRange('E1:F2').setValues([['成績簿識別碼','人數'],[id,count]]);
 cfg.getRange(3,1,w.size,2).setValues([...w]);style_(cfg,6);
 let roster=Array.from({length:count},(_,i)=>[i+1,'']);
 main.getRange(3,1,count,2).setValues(roster);main.getRange(3,2,count).setBackground('#fff1c6');
 let links=[['開啟學期總表',book.getUrl()],['查看資料夾',folder.getUrl()]];
 if(x.mode==='欄位'){
 let s=book.insertSheet('登分頁');source_(s,'共同登分',id,roster,'第一筆');s.getRange('A2').setNote('combined');
 let c=3;for(let k of w.keys())column_(s,c++,count,k+'｜第 1 次')
 }else for(let k of w.keys()){
 if(x.mode==='分頁')source_(book.insertSheet((book.getSheets().length-1)+' '+k),k,id,roster,'第 1 次');
 else {let f=file_(book,folder.getId(),k,id,roster,'第 1 次');links.push([k,f.getUrl()])}
 }
 cfg.getRange('C2').setDataValidation(SS.newDataValidation().requireValueInList(['欄位','分頁','檔案'],true).setAllowInvalid(false).build());
 SS.flush();sync_(book);book.setActiveSheet(main);SS.flush();return links
}
function file_(b,folder,k,id,r,label){
 let f=SS.create('評量 '+k+' '+label);DriveApp.getFileById(f.getId()).moveTo(DriveApp.getFolderById(folder));
 source_(f.getSheets()[0],k,id,r,label);
 let t=b.getSheetByName('評量檔案')||b.insertSheet('評量檔案');
 if(!t.getLastRow()) {t.appendRow(['類別','評量','開啟檔案']);t.setColumnWidth(3,420);t.setFrozenRows(1)}
 t.appendRow([k,label,f.getUrl()]);return f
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
function onOpen(){if(SS.getActive().getSheetByName('跨科總表')){SS.getUi().createMenu('成績管理').addItem('重新抓取各科成績','crossRefresh').addToUi();return}if(!SS.getActive().getSheetByName(config)){SS.getUi().createMenu('成績管理').addItem('建立我的成績表','wizard').addToUi();return }SS.getUi().createMenu('成績管理').addItem('新增一次評量','addGrade').addItem('重建公式與同步外部檔案','refresh').addItem('每小時同步外部檔案','enableSync').addItem('停止跨檔同步','disableSync').addToUi()}
function settings_(b){
 let s=b.getSheetByName(config),[,,mode,folder,id,n]=s.getRange('A2:F2').getValues()[0];
 let w=weights_(s.getRange(3,1,s.getLastRow()-2,2).getValues()),r=b.getSheetByName(summary).getRange(3,1,n,2).getValues();
 if(r.some(([a,name],i)=>a!==i+1||String(name).startsWith('=')))throw Error('請保持總表座號從 1 依序排列，姓名不得以等號開頭');
 let parents=DriveApp.getFileById(b.getId()).getParents();if(!parents.hasNext()||parents.next().getId()!==folder)throw Error('請將主檔放回原本的成績資料夾');return {mode,folder,id,n,w,r}
}
function addGrade(){
 let b=SS.getActive(),u=SS.getUi(),s=b.getActiveSheet(),{mode,folder,id,n,w,r}=settings_(b);
 let k=s.getRange('B1').getValue(),combined=s.getRange('A2').getNote()==='combined';
 if(combined||s.getRange('A1').getNote()!==id){
 let choose=u.prompt('選擇評量類別',[...w.keys()].map((v,i)=>(i+1)+' '+v).join('　')+'。請輸入編號',u.ButtonSet.OK_CANCEL);
 if(choose.getSelectedButton()!==u.Button.OK)return;
 k=[...w.keys()][Number(choose.getResponseText())-1]
 }
 if(!w.has(k))return u.alert('沒有此類別');
 let q=u.prompt('新增「'+k+'」','請輸入評量名稱。新增方式為「'+mode+'」，可到配分設定 C2 修改。',u.ButtonSet.OK_CANCEL);
 if(q.getSelectedButton()!==u.Button.OK)return;
 let label=clean_(q.getResponseText());
 if(mode==='欄位'){
 let t=combined?s:b.getSheets().find(t=>t.getRange('A1').getNote()===id&&(t.getRange('B1').getValue()===k||t.getRange('A2').getNote()==='combined'));
 if(!t){let list=b.getSheetByName('評量檔案').getDataRange().getValues().find(row=>row[0]===k&&String(row[2]).startsWith('https:'));if(!list)throw Error('找不到評量檔案');t=SS.openByUrl(list[2]).getSheets()[0];if(t.getRange('A1').getNote()!==id||t.getRange('B1').getValue()!==k)throw Error('評量檔案不符')}
 let c=t.getLastColumn()+1;column_(t,c,n,(t.getRange('A2').getNote()==='combined'?k+'｜':'')+label);
 if(t.getParent().getId()===b.getId()){b.setActiveSheet(t);t.getRange(3,c).activate()}else open_(t.getParent())
 }else if(mode==='分頁'){let tab=b.insertSheet(k.slice(0,30)+' '+label);source_(tab,k,id,r,label);b.setActiveSheet(tab)}
 else if(mode==='檔案')open_(file_(b,folder,k,id,r,label))
 else throw Error('C2 請填欄位、分頁或檔案');SS.flush();sync_(b)
}
function open_(f){SS.getUi().showModalDialog(HtmlService.createHtmlOutput('<a target="_blank" href="'+f.getUrl()+'">開啟評量檔案 ↗</a>'),'已新增評量')}
function gradeFormula_(sources,r,n,category){
 const parts=sources.map(({name,combined})=>{
 const q="'"+name.replace(/'/g,"''")+"'!", end=n+2;
 const mask=combined?'*(LEFT('+q+'$C$1:$1,LEN('+category+')+1)='+category+'&"｜")':'';
 return 'LET(scores,INDEX('+q+'$C$3:$'+end+',MATCH($A'+r+','+q+'$A$3:$A$'+end+',0),0),maxima,'+q+'$C$2:$2,ARRAYFORMULA(IF(ISNUMBER(scores)'+mask+',IF((scores<0)+(scores>IF(maxima="",100,maxima))+(IF(maxima="",100,maxima)<=0),NA(),scores*100/IF(maxima="",100,maxima)),"")))'
 });
 return parts.length?'=IFERROR(LET(points,HSTACK('+parts.join(',')+'),IF(SUM(ARRAYFORMULA(N(ISERROR(points))))>0,"檢查分數",IF(COUNT(points),AVERAGE(points),""))),"檢查分數")':'=""'
}
function finalFormula_(r,n){let last=String.fromCharCode(66+n),a='C'+r+':'+last+r,b='C$2:'+last+'$2';return '=IF(ABS(SUM('+b+')-1)>0.000001,"檢查配分",IF(COUNTIF('+a+',"檢查分數"),"檢查分數",IF(COUNT('+a+')<'+n+',"未齊",ROUND(SUMPRODUCT('+a+','+b+'),2))))'}
function sync_(b){
 let lock=LockService.getUserLock();lock.waitLock(15000);
 try{
 let {folder,id,n,w,r}=settings_(b),cats=[...w.keys()],groups=cats.map(()=>[]),keys=new Set(),num=0;
 let t=b.getSheetByName(summary),c=w.size+3;
 function register(s,external){
 if(s.getRange('A1').getNote()!==id)return;
 let key=s.getRange('B1').getNote(),k=s.getRange('B1').getValue(),combined=s.getRange('A2').getNote()==='combined';
 if(!key||keys.has(key))throw Error('重複的評量，請從成績管理選單新增');
 keys.add(key);
 if(!combined&&!w.has(k))throw Error('請確認分頁的 B1 類別名稱：'+s.getName());
 let name=s.getName();
 if(external){
 let data=s.getDataRange().getValues();
 if(data.length!==n+2)throw Error('名單人數不符');
 name='_外部_'+key;
 let mirror=b.getSheetByName(name)||b.insertSheet(name);
 if(mirror.getMaxColumns()<data[0].length)mirror.insertColumnsAfter(mirror.getMaxColumns(),data[0].length-mirror.getMaxColumns());
 mirror.clearContents();mirror.getRange(1,1,data.length,data[0].length).setValues(data.map(row=>row.map(v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v)));
 if(!mirror.isSheetHidden())mirror.hideSheet();
 let names=data.slice(2).map(row=>[r[row[0]-1][1]]);
 if(names.some((v,i)=>v[0]!==data[i+2][1]))s.getRange(3,2,n).setValues(names)
 }else{
 let names=s.getRange(3,2,n),current=names.getValues(),formulas=names.getFormulas();
 for(let i=0;i<n;i++)if(current[i][0]===''&&!formulas[i][0])formulas[i][0]='=IFERROR(VLOOKUP(A'+(i+3)+',\'學期總表\'!$A$3:$B$'+(n+2)+',2,FALSE)&"","")';
 if(current.every((row,i)=>!row[0]||formulas[i][0]))names.setFormulas(formulas)
 }
 cats.forEach((cat,j)=>{if(combined||cat===k)groups[j].push({name,combined})});num++
 }
 for(let s of b.getSheets())register(s,false);
 let index=b.getSheetByName('評量檔案');
 if(index)for(let row of index.getDataRange().getValues().slice(1)){
 let other=SS.openByUrl(row[2]),p=DriveApp.getFileById(other.getId()).getParents();
 if(!p.hasNext()||p.next().getId()!==folder||other.getSheetByName(config))throw Error('請確認評量檔案仍在原資料夾');
 let before=num;for(let s of other.getSheets())register(s,true);if(before===num)throw Error('評量檔案無法辨識')
 }
 t.getRange(1,1,2,c).setValues([['座號','姓名',...cats,'加權成績'],[index?'跨檔 '+Utilities.formatDate(new Date(),'Asia/Taipei','MM/dd HH:mm'):'公式自動更新','在下方填寫',...cats.map((v,i)=>"='配分設定'!B"+(i+3)+"/100"),'加權總分']]);style_(t,c);
 t.getRange(2,3,1,w.size).setNumberFormat('0.00%');
 t.getRange(3,3,n,c-2).setFormulas(r.map((_,i)=>[...groups.map((g,j)=>gradeFormula_(g,i+3,n,String.fromCharCode(67+j)+'$1')),finalFormula_(i+3,w.size)])).setNumberFormat('0.00');
 SS.flush();return num
 }finally{lock.releaseLock()}
}

function refresh(){let b=SS.getActive();b.toast('已彙整 '+sync_(b)+' 個評量分頁','更新成功')}
function disableSync(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='scheduled_').forEach(t=>ScriptApp.deleteTrigger(t))}
function enableSync(){let b=SS.getActive();sync_(b);disableSync();P.getUserProperties().setProperty('book',b.getId());ScriptApp.newTrigger('scheduled_').timeBased().everyHours(1).create();b.toast('已啟用每小時更新')}
function scheduled_(){sync_(SS.openById(P.getUserProperties().getProperty('book')))}


const CROSS='跨科總表',LOG='科目來源';
function folderId_(url){
 const raw=String(url||'').trim(),m=raw.match(/^https:\/\/drive\.google\.com\/(?:drive\/(?:u\/\d+\/)?)?folders\/([\w-]+)(?:[/?#].*)?$/);
 const id=m?m[1]:raw;
 if(!/^[\w-]{10,}$/.test(id))throw Error('請貼上雲端硬碟的資料夾網址。');
 return id
}
function parseTitle_(title){
 let s=title.replace(/^00[ _-]+/,'').trim(),m=s.match(/^(\d{2,4}(?:學年度)?\s*(?:上學期|下學期|第一學期|第二學期)\s+.+?)\s+(\S+)$/);
 return m?[m[1],m[2]]:['其他檔名（請確認同班）',s]
}
function safeText_(s){return /^[=+@-]/.test(s)?"'"+s:s}
function inspectFolder_(id,deep,group){
 let queue=[DriveApp.getFolderById(id)],files=[],skip=[],seen=new Set(),visited=new Set();
 for(let folder of queue){
 if(visited.has(folder.getId()))continue;visited.add(folder.getId());
 let it=folder.getFilesByType(MimeType.GOOGLE_SHEETS);
 while(it.hasNext()){
 let file=it.next(),title=file.getName();
 if(seen.has(file.getId())||title.startsWith('跨科總表 · '))continue;
 seen.add(file.getId());
 let [g,subject]=parseTitle_(title);
 if(group&&g!==group)continue;
 let book=SS.openById(file.getId()),tab=book.getSheetByName(summary);
 if(!tab){skip.push(title);continue}
 let row=tab.getRange(1,1,1,Math.max(1,tab.getLastColumn())).getDisplayValues()[0].map(x=>x.trim());
 let seat=row.indexOf('座號'),name=row.indexOf('姓名'),grade=row.indexOf('加權成績');
 if(Math.min(seat,name,grade)<0||tab.getLastRow()<3){skip.push(title+'（缺欄位或名單）');continue}
 files.push({group:g,subject,title,url:book.getUrl(),tab,seat,name,grade})
 }
 if(deep){let it=folder.getFolders();while(it.hasNext())queue.push(it.next())}
 }
 return {files,skip}
}
function previewCross(url,deep){
 let {files,skip}=inspectFolder_(folderId_(url),!!deep),groups=new Map();
 for(let x of files){if(!groups.has(x.group))groups.set(x.group,[]);groups.get(x.group).push(x.subject)}
 return {groups:[...groups],skip}
}
function mergeCross_(files){
 if(!files.length)throw Error('找不到可彙整的科目，請確認資料夾、檔名及學期總表。');
 let subjects=new Set(),students=new Map();
 files.sort((a,b)=>a.subject.localeCompare(b.subject,'zh-TW'));
 for(let f of files){
 if(subjects.has(f.subject))throw Error('同一科有多份檔案：'+f.subject+'。請把舊版移出指定範圍。');
 subjects.add(f.subject);
 let seen=new Set(),data=f.tab.getRange(3,1,f.tab.getLastRow()-2,Math.max(f.seat,f.name,f.grade)+1).getValues();
 for(let row of data){
 let raw=String(row[f.seat]).trim(),name=String(row[f.name]).trim(),v=row[f.grade];
 if(!raw&&!name&&(v===''||v==='未齊'))continue;
 if(!/^\d+$/.test(raw)||+raw<1||seen.has(+raw))throw Error(f.title+' 座號缺漏、無效或重複：'+raw);
 let seat=+raw;seen.add(seat);
 if(!students.has(seat))students.set(seat,{name:'',scores:new Map()});
 let s=students.get(seat);
 if(s.name&&name&&s.name!==name)throw Error('座號 '+seat+' 姓名不一致，請確認「'+f.title+'」是否為同班。');
 if(name)s.name=name;
 s.scores.set(f.subject,typeof v==='number'&&Number.isFinite(v)?v:(v===''||v==='未齊'?'未齊':'請檢查'))
 }
 }
 if(!students.size)throw Error('沒有可用的學生座號。');
 let rows=[...students].sort((a,b)=>a[0]-b[0]).map(([seat,s])=>[seat,safeText_(s.name),...[...subjects].map(k=>s.scores.has(k)?s.scores.get(k):'缺座號')]);
 return [['座號','姓名',...[...subjects].map(safeText_)],...rows]
}
function renderCross_(b,info,data,id,deep,group){
 let t=b.getSheetByName(CROSS),log=b.getSheetByName(LOG),w=data[0].length,h=data.length;
 if(t.getMaxColumns()<w)t.insertColumnsAfter(t.getMaxColumns(),w-t.getMaxColumns());
 if(t.getMaxRows()<h)t.insertRowsAfter(t.getMaxRows(),h-t.getMaxRows());
 let oldR=t.getLastRow(),oldC=t.getLastColumn();
 t.getRange(1,1,h,w).setValues(data);
 if(oldR>h)t.getRange(h+1,1,oldR-h,oldC).clearContent();
 if(oldC>w)t.getRange(1,w+1,h,oldC-w).clearContent();
 t.setFrozenRows(1);t.setFrozenColumns(2);t.setColumnWidths(1,w,112);
 t.getRange(1,1,1,w).setFontWeight('bold').setBackground('#126759').setFontColor('white');
 t.getRange(2,3,h-1,w-2).setNumberFormat('0.00').setBackgrounds(data.slice(1).map(row=>row.slice(2).map(x=>typeof x==='number'?'#eff9f5':'#ffefcf')));
 let rows=[['來源資料夾','https://drive.google.com/drive/folders/'+id,deep?'含子資料夾':'僅本層'],['班級',safeText_(group),''],['最後成功更新',Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd HH:mm:ss'),''],['科目','檔名','開啟來源'],...info.files.map(f=>[safeText_(f.subject),safeText_(f.title),f.url]),...info.skip.map(x=>['略過',safeText_(x),''])];
 log.clearContents();if(rows.length>log.getMaxRows())log.insertRowsAfter(log.getMaxRows(),rows.length-log.getMaxRows());
 log.getRange(1,1,rows.length,3).setValues(rows);log.getRange(4,1,1,3).setBackground('#126759').setFontColor('white');log.setColumnWidth(1,145);log.setColumnWidths(2,2,360);
 SS.flush()
}
function buildCross(url,deep,group){
 let id=folderId_(url);if(!group)throw Error('請先選班級');
 let info=inspectFolder_(id,!!deep,group),data=mergeCross_(info.files);
 let b=SS.openById(DriveApp.getFileById(TEMPLATE).makeCopy('跨科總表 · '+group,DriveApp.getRootFolder()).getId());
 b.getSheets()[0].setName(CROSS);b.insertSheet(LOG);
 renderCross_(b,info,data,id,!!deep,group);b.setActiveSheet(b.getSheetByName(CROSS));SS.flush();return b.getUrl()
}
function crossRefresh(){
 let b=SS.getActive(),l=b.getSheetByName(LOG),a=l.getRange('A1:C2').getValues(),id=folderId_(a[0][1]),deep=a[0][2]==='含子資料夾',g=a[1][1];
 if(!g)throw Error('找不到班級設定');
 let info=inspectFolder_(id,deep,g),data=mergeCross_(info.files);
 renderCross_(b,info,data,id,deep,g);b.toast('已更新 '+info.files.length+' 科')
}


const PAGE="<!doctype html><html lang=\"zh-Hant\"><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>雲端成績簿｜建立成績表</title>\n<style>\n*{box-sizing:border-box}body{margin:0;color:#163e38;background:#f8f8f1;font:17px/1.75 \"Microsoft JhengHei\",sans-serif}main,nav{width:min(1080px,92%);margin:auto}nav,.bar{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}nav{padding:20px 0;border-bottom:1px solid #d4ded6}nav b{font-size:21px}button,a{cursor:pointer;font:inherit;font-weight:bold;color:#126759;text-decoration:none;border:none;background:transparent;padding:9px 13px;border-radius:10px}button:hover,a:hover{background:#e4eee6}.go{background:#126759;color:white;padding:13px 21px}.go:hover{background:#09443b}button:disabled{opacity:.5;cursor:wait}.hero,.grid{display:grid;grid-template-columns:1.14fr 1fr;gap:5%;align-items:center;padding:60px 0}h1{font-size:clamp(34px,4.3vw,56px);line-height:1.33;letter-spacing:-1px;margin:18px 0}h2{line-height:1.4}small,.tag{font-size:15px;color:#48685f}.tag{font-weight:bold;letter-spacing:1px}mark{color:inherit;background:linear-gradient(transparent 66%,#ffdf91 66%)}.card,details{background:white;border:1px solid #d8e2da;border-radius:20px;padding:24px;margin:14px 0}.demo{box-shadow:9px 10px #cce1d7;border:1px solid #abc6ba}.demo strong{font-size:32px}table{width:100%;border-collapse:collapse;text-align:center;margin:15px 0}th,td{padding:10px 4px;border:1px solid #dce5df}th{background:#edf6ef;font-size:15px}td:last-child{background:#fff4ce;font-weight:bold}input,select,textarea{font:inherit;border:1px solid #a8c2b8;border-radius:8px;padding:8px;width:100%;color:inherit;background:white}input[type=number]{max-width:110px}label{display:block;margin:12px 0}.grid{align-items:start;padding:10px 0;gap:24px}.row{display:grid;grid-template-columns:1fr 88px 42px;gap:6px;margin:8px 0}summary{font-weight:bold;cursor:pointer}details{padding:17px 22px;border-radius:12px}details[open]{border-color:#126759}summary span{color:#58766c;font-size:15px;float:right}section{padding:32px 0;border-top:1px solid #cfddd4}p{margin:12px 0 20px}.hint{padding:12px;background:#fff2c9;border-radius:10px}#status{white-space:pre-wrap;overflow-wrap:anywhere}.step{font-weight:bold;color:#126759}footer{padding:25px 0 60px} @media(max-width:760px){.hero,.grid{grid-template-columns:1fr;gap:10px;padding:24px 0}.card{padding:16px}nav a{font-size:15px;padding:5px}summary span{float:none;display:block}}\n\n#jump{width:auto;max-width:100%}#lesson{scroll-margin-top:8px}.stage{text-align:center;padding:clamp(16px,4vw,44px);box-shadow:0 6px 0 #d8e7dc}.stage h2{font-size:clamp(26px,4vw,42px);margin:18px 0}.stage #task{font-size:clamp(18px,2vw,24px)}.stage #task button,.demo button{background:#e6f3eb;margin:4px;border:1px solid #b7d7ca}.stage #task button:hover,.demo button:hover{background:#ffecb4}.stage #task b{display:inline-block;padding:8px 14px;background:#f7f5e9;border-radius:10px;margin:4px}.stage #response{min-height:60px;padding:12px;color:#126759;font-weight:bold}#track{display:flex;gap:6px;margin-bottom:22px}#track i{height:6px;background:#e4eee6;border-radius:8px;flex:1}#track .done,[aria-pressed=true]{background:#126759;color:white}#task textarea{font-size:16px}#task a{display:inline-block}.hero{padding:36px 0}#lesson details{padding:10px 18px}#lesson .bar{gap:6px}\n\n.pair{display:grid;grid-template-columns:1fr 1fr;gap:0 14px}.grid{padding-top:0}h1{font-size:34px;margin-bottom:2px}hr{border:none;border-top:1px solid #d4ded6;margin:20px 0}.box{background:#eff6ef;padding:18px;border-radius:14px;margin:16px 0}.box h3{margin:5px 0}#tabs{white-space:pre-wrap}#make{width:100%}#status{margin-top:12px}#status a{display:block;text-decoration:underline}.row{grid-template-columns:1fr 82px 40px}input[type=number]{max-width:100%}#count{width:90px}label{margin:6px 0}details{font-size:16px}main{padding-bottom:40px}\n</style><nav><b>▦　雲端成績簿</b><a target=\"_blank\" href=\"https://drive.google.com/drive/my-drive\">我的雲端硬碟 ↗</a></nav>\n<main><div style=\"display:flex;gap:8px;margin-top:24px\"><button id=\"one\" class=\"go\" onclick=\"switchView(false)\">單科成績表</button><button id=\"many\" onclick=\"switchView(true)\">跨科總表</button></div>\n<div id=\"cross\" hidden><h1>彙整全班各科成績</h1><div class=\"card\"><label>班級資料夾網址<input type=\"url\" id=\"folderLink\" placeholder=\"貼上 Google Drive 資料夾連結\" oninput=\"resetScan()\"></label>\n<label><input style=\"width:auto\" type=\"checkbox\" id=\"deep\" checked onchange=\"resetScan()\"> 一起找子資料夾中的科目</label>\n<button id=\"scan\" class=\"go\" onclick=\"scanFolder()\">找出科目</button><p role=\"status\" id=\"scanMsg\"></p>\n<div id=\"selection\" hidden><label>選擇學期與班級<select id=\"className\" onchange=\"listSubjects()\"></select></label>\n<p id=\"subjects\"></p><small>以座號對齊各科「加權成績」。姓名衝突或同科重複會停止合併。請確認來源同班。</small><br>\n<button class=\"go\" id=\"generate\" onclick=\"createCross()\">建立跨科總表</button></div>\n<p id=\"result\" role=\"status\"></p></div>\n<details><summary>資料夾怎麼整理？</summary>把同班各科資料夾放入一個班級資料夾。每份 Google 試算表須有「學期總表」，第 1 列含座號、姓名、加權成績，第 3 列起是學生。檔名範例「00 115 上學期 三年一班 國語」。其他檔名以完整名稱當科目。<br>總表會放在自己的雲端硬碟根目錄。要更新同一份，請在總表按「成績管理 → 重新抓取各科成績」。</details></div><div id=\"single\">\r\n<h1>建立我的成績表</h1><small>一班一科一個資料夾。建立後，直接在 Google 試算表登分。</small>\n<div class=\"grid\"><div class=\"card\"><b>01　班級資料</b>\n<div class=\"pair\"><label>學年度<input id=\"year\" type=\"number\" value=\"115\" min=\"1\" max=\"999\"></label><label>學期<select id=\"term\"><option>上學期</option><option>下學期</option></select></label>\n<label>班級<input id=\"group\" value=\"三年一班\" maxlength=\"16\"></label><label>科目<input id=\"subject\" value=\"國語\" maxlength=\"16\"></label></div>\n<label>學生人數　<input type=\"number\" id=\"count\" min=\"1\" max=\"80\" value=\"25\"> 人</label>\n<hr><b>02　評量與配分</b><div id=\"rows\"></div><div class=\"bar\"><button onclick=\"add('',10)\">＋ 新增項目</button><b id=\"sum\"></b></div></div>\n<div><div class=\"card\"><b>03　分數要記在哪裡？</b><label><select id=\"mode\"><option value=\"分頁\">每類一個分頁（推薦）</option><option value=\"欄位\">全部放同一頁</option><option value=\"檔案\">每類一份獨立檔案</option></select></label>\n<div class=\"box\"><small>將在你的雲端硬碟建立</small><h3 id=\"preview\"></h3><div id=\"tabs\"></div></div>\n<button id=\"make\" class=\"go\" onclick=\"make()\">建立 Google 成績表 ↗</button><div id=\"status\" role=\"status\"></div></div>\n<details><summary>登分與更新</summary>在學期總表 B3 起填姓名，姓名會自動帶入分頁。到評量頁第 3 列開始登分，第 2 列可改滿分。同一分頁往右貼上分數，總表自動重算。另開分頁請用成績管理。外部檔案須手動或每小時同步。</details>\n<details><summary>怎麼算？</summary>每次先換成百分制，同類平均後依比例加權。空白、待補、缺考先略過，零分計入。某類完全沒分數時顯示「未齊」。</details>\n<details><summary>用 Gemini 想補強活動</summary><textarea rows=\"4\" onclick=\"this.select()\" readonly>虛構的國語班級資料，滿分 10 分，找主旨平均 8.6，推論心情 5.2，辨識因果 6.8。請設計 10 分鐘補強活動和兩題離堂測驗。</textarea><a href=\"https://gemini.google.com/\" target=\"_blank\">開啟 Gemini ↗</a></details>\n</div></div></div></main>\n<script>\nconst el=id=>document.getElementById(id), live=typeof google!=='undefined'&&google.script&&google.script.run;\nfunction rows(){return [...el('rows').children].map(r=>[r.children[0].value.trim(),Number(r.children[1].value)])}\nfunction add(k,v){if(rows().length>=10)return;let r=document.createElement('div');r.className='row';r.innerHTML='<input maxlength=\"24\" aria-label=\"類別\"><input aria-label=\"百分比\" type=\"number\" min=\"0.01\" max=\"100\" step=\"any\"><button aria-label=\"刪除類別\">×</button>';r.children[0].value=k;r.children[1].value=v;r.children[2].onclick=()=>{r.remove();preview()};el('rows').append(r);preview()}\nfunction title(){return ['year','term','group','subject'].map(k=>el(k).value.trim()).join(' ')}\nfunction preview(){let a=rows(),sum=a.reduce((s,r)=>s+r[1],0),mode=el('mode').value;\nel('sum').textContent='合計 '+Number(sum.toFixed(4))+'%';el('sum').style.color=Math.abs(sum-100)<1e-7?'#126759':'#ae4500';\nel('preview').textContent=title();el('tabs').textContent='▦　學期總表 ＋ 配分設定\\n'+(mode==='欄位'?'└　登分頁 ｜ '+a.map(r=>r[0]).join('、'):a.map(r=>(mode==='分頁'?'└　':'▦　')+r[0]).join('\\n'))}\nfor(let k of ['小考','作業','平時表現','期中考','期末考'])add(k,20);\ndocument.querySelector('main').oninput=preview;el('mode').onchange=preview;\nif(!live){el('make').textContent='開啟 Google 雲端建檔工具 ↗';el('status').textContent='請在 Google 版本設定班級和配分。';document.querySelectorAll('input,select,.row button,.bar button').forEach(e=>e.disabled=true)}\nfunction make(){\nif(!live){window.open('DEPLOY_TARGET','_blank');return}\nlet b=el('make'),s=el('status'),a=rows(),count=+el('count').value;\nif(!el('year').checkValidity()||!+el('year').value||!el('group').value.trim()||!el('subject').value.trim()||!Number.isInteger(count)||count<1||count>80||a.some(([k,v])=>!k||v<=0)||new Set(a.map(r=>r[0])).size!==a.length||Math.abs(a.reduce((s,r)=>s+r[1],0)-100)>1e-7){s.textContent='請確認班級、科目、1 至 80 人、類別不重複且配分合計 100%。';return}\nb.disabled=true;s.textContent='正在建立試算表，請稍候…';\ngoogle.script.run.withFailureHandler(e=>{b.disabled=false;s.textContent=e.message+'。請先查看雲端硬碟再重試。'}).withSuccessHandler(data=>{s.textContent='已建立！先在總表 B3 填姓名。';for(let [k,url] of data){let l=document.createElement('a');l.href=url;l.target='_blank';l.textContent=k+' ↗';s.append(l)}b.textContent='再建立一份';b.disabled=false}).createBook({count,title:title(),rows:a,mode:el('mode').value})}\n\nlet found=[],rev=0;\nfunction switchView(m){el('single').hidden=m;el('cross').hidden=!m;el('many').className=m?'go':'';el('one').className=m?'':'go'}\nfunction resetScan(){rev++;el('selection').hidden=true;el('scanMsg').textContent=el('result').textContent='';el('scan').disabled=false;el('generate').disabled=false}\nfunction scanFolder(){\n resetScan();let n=rev;el('scan').disabled=true;el('scanMsg').textContent='正在讀取資料夾…';\n google.script.run.withFailureHandler(e=>{if(n===rev){el('scanMsg').textContent=e.message;el('scan').disabled=false}}).withSuccessHandler(x=>{\n if(n!==rev)return;el('scan').disabled=false;found=x.groups;\n el('scanMsg').textContent=(found.length?'找到 '+found.length+' 組成績。':'找不到含「學期總表」和加權成績的檔案。')+(x.skip.length?' 略過 '+x.skip.length+' 份：'+x.skip.slice(0,5).join('、'):'');\n if(!found.length)return;\n el('className').replaceChildren(...found.map(([k])=>new Option(k,k)));el('selection').hidden=false;listSubjects()\n }).previewCross(el('folderLink').value,el('deep').checked)\n}\nfunction listSubjects(){let a=found[el('className').selectedIndex][1],bad=new Set(a).size!==a.length;\n el('subjects').textContent=a.length+' 科　'+a.join('、')+(bad?'。有重複科目，請移出舊檔再搜尋。':'');el('generate').disabled=bad;el('result').textContent=''}\nfunction createCross(){\n let btn=el('generate'),s=el('result');btn.disabled=true;el('className').disabled=true;s.textContent='正在彙整各科成績…';\n google.script.run.withFailureHandler(e=>{btn.disabled=false;el('className').disabled=false;s.textContent=e.message}).withSuccessHandler(url=>{\n el('className').disabled=false;let a=document.createElement('a');a.target='_blank';a.href=url;a.className='go';a.textContent='開啟跨科總表 ↗';s.replaceChildren(a);s.append('　下次從總表的「成績管理」更新即可。')\n }).buildCross(el('folderLink').value,el('deep').checked,el('className').value)\n}\r\n</script></html>\r\n";