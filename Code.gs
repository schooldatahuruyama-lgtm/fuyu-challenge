const DAYS = Array.from({length:13}, (_,i)=>i<7?'12/'+(25+i):'1/'+(i-6));
const TITLE = '冬休み勉強チャレンジ';

// Trailing underscores prevent client calls through google.script.run.
function setup_() {
  const props=PropertiesService.getScriptProperties();
  if (props.getProperty('FORM')) throw Error('作成済みです。links_ を実行してください。');
  const book=SpreadsheetApp.create(TITLE+'（教員用）');
  book.setSpreadsheetTimeZone('Asia/Tokyo');
  const sheet=book.getSheets()[0].setName('通し番号');
  sheet.getRange('A1').setValue('通し番号（半角4桁）');
  sheet.getRange('A2:A35').setNumberFormat('@');
  sheet.setColumnWidth(1,220);
  const form=FormApp.create(TITLE,false);
  props.setProperties({FORM:form.getId(),BOOK:book.getId()});
  form.setCollectEmail(false).setLimitOneResponsePerUser(false)
    .setPublishingSummary(false).setAllowResponseEdits(false)
    .setDescription('12/25〜1/6｜1日ずつ、その日の合計を入力します。同じ通し番号・学習日の再送信は最新の回答で上書きします。氏名は入力しません。')
    .setConfirmationMessage('送信しました。訂正するときは同じ番号・学習日で合計を再送信してください。');
  const id=form.addTextItem().setTitle('通し番号').setRequired(true);
  id.setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^[0-9]{4}$').setHelpText('半角数字4桁で入力してください').build());
  const day=form.addListItem().setTitle('学習日').setChoiceValues(DAYS).setRequired(true);
  const hours=form.addListItem().setTitle('時間').setChoiceValues(Array.from({length:24},(_,i)=>String(i))).setRequired(true);
  const mins=form.addListItem().setTitle('分').setChoiceValues(Array.from({length:60},(_,i)=>String(i))).setRequired(true);
  props.setProperty('ITEMS',JSON.stringify([id,day,hours,mins].map(x=>x.getId())));
  form.setDestination(FormApp.DestinationType.SPREADSHEET,book.getId());
  links_();
}
function links_(){
  const p=PropertiesService.getScriptProperties();
  console.log(SpreadsheetApp.openById(p.getProperty('BOOK')).getUrl());
  console.log(FormApp.openById(p.getProperty('FORM')).getEditUrl());
}
function roster_(book){
  const ids=book.getSheetByName('通し番号').getRange('A2:A35').getDisplayValues().flat().map(x=>x.trim());
  if(ids.some(x=>!/^\d{4}$/.test(x))||new Set(ids).size!==34) throw Error('名簿を確認してください');
  return ids;
}
function aggregate_(records,ids){
  const allowed=new Set(ids), latest=new Map();
  for(const {timestamp,values} of records){
    const [id,date,h,m]=values;
    const d=DAYS.indexOf(date);
    if(!allowed.has(id)||d<0||!/^\d{1,2}$/.test(h)||!/^\d{1,2}$/.test(m)||+h>23||+m>59||!Number.isFinite(timestamp))continue;
    const key=id+'/'+date;
    if(!latest.has(key)||timestamp>=latest.get(key).timestamp)
      latest.set(key,{timestamp,d,minutes:+h*60+(+m)});
  }
  const days=DAYS.map(()=>({count:0,minutes:0}));
  for(const r of latest.values()){days[r.d].count++;days[r.d].minutes+=r.minutes}
  return days;
}
function getSummary(){
  const cache=CacheService.getScriptCache(),saved=cache.get('daily');
  if(saved)return JSON.parse(saved);
  const p=PropertiesService.getScriptProperties(), keys=JSON.parse(p.getProperty('ITEMS'));
  const ids=roster_(SpreadsheetApp.openById(p.getProperty('BOOK')));
  const form=FormApp.openById(p.getProperty('FORM'));
  const records=form.getResponses().map(r=>{
    const fields=new Map(r.getItemResponses().map(x=>[x.getItem().getId(),String(x.getResponse())]));
    return {timestamp:r.getTimestamp().getTime(),values:keys.map(k=>fields.get(k))};
  });
  const result={days:aggregate_(records,ids),form:form.getPublishedUrl()};
  cache.put('daily',JSON.stringify(result),10);
  return result;
}
function doGet(e){
  if(e&&e.parameter.format==='json')return ContentService.createTextOutput(JSON.stringify(getSummary())).setMimeType(ContentService.MimeType.JSON);
  return HtmlService.createHtmlOutputFromFile('index').setTitle(TITLE).addMetaTag('viewport','width=device-width, initial-scale=1');
}
