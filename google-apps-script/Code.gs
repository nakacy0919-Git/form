/**
 * FormPalette Google Forms bridge. Run setupWorkshop once in Apps Script.
 * GitHub Pages + Apps Script HTML Service. No Vercel or bridge secret.
 */
function setupWorkshop() {
  const active=Session.getActiveUser().getEmail(),owner=Session.getEffectiveUser().getEmail();
  if(!active||active!==owner)throw new Error('Owner-only setup. Run from the Apps Script editor.');
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('FORM_ID')) throw new Error('A form is already configured. Do not overwrite existing responses. Create a new Apps Script project for the revised workshop form.');
  const f=FormApp.create('TimePalette 体験会アンケート');
  f.setDescription('2026年12月12日 ｜ 皆さまのご意見を今後の改善に活かします。').setCollectEmail(false).setLimitOneResponsePerUser(false).setConfirmationMessage('ご協力ありがとうございました。');
  const rating=t=>f.addScaleItem().setTitle(t).setBounds(1,5).setLabels('低い','高い').setRequired(true);
  f.addCheckboxItem().setTitle("体験したモードを選んでください（複数選択可）。").setChoiceValues(["World Journey","World Shuffle","World Quiz Battle","World Adventure","その他・見学"]).setHelpText("選んだモードについてのみ、詳しい質問が表示されます。").setRequired(true);
  f.addScaleItem().setTitle("[World Journey] どのくらい楽しめましたか？").setBounds(1,5).setLabels("楽しくなかった","とても楽しかった").setRequired(false);
  f.addCheckboxItem().setTitle("[World Journey] どんなところが面白かったですか？").setChoiceValues(["世界を旅するような体験","写真を見ながらクイズに挑戦すること","国や地域について新しい知識を得ること","国を巡りながら学ぶこと","その他","特に面白いと感じた点はなかった"]).setHelpText("当てはまるものを選んでください（複数選択可）。").setRequired(false);
  f.addParagraphTextItem().setTitle("[World Journey] 印象に残ったことや改善してほしいことはありますか？").setHelpText("具体的な場面や気づきがあれば、自由に書いてください。").setRequired(false);
  f.addScaleItem().setTitle("[World Shuffle] どのくらい楽しめましたか？").setBounds(1,5).setLabels("楽しくなかった","とても楽しかった").setRequired(false);
  f.addCheckboxItem().setTitle("[World Shuffle] どんなところが面白かったですか？").setChoiceValues(["どんな問題が出るか分からない楽しさ","さまざまな国・地域の問題に出会えること","幅広いジャンルのクイズに挑戦すること","写真を手掛かりに答えを考えること","その他","特に面白いと感じた点はなかった"]).setHelpText("当てはまるものを選んでください（複数選択可）。").setRequired(false);
  f.addParagraphTextItem().setTitle("[World Shuffle] 印象に残ったことや改善してほしいことはありますか？").setHelpText("具体的な場面や気づきがあれば、自由に書いてください。").setRequired(false);
  f.addScaleItem().setTitle("[World Quiz Battle] どのくらい楽しめましたか？").setBounds(1,5).setLabels("楽しくなかった","とても楽しかった").setRequired(false);
  f.addCheckboxItem().setTitle("[World Quiz Battle] どんなところが面白かったですか？").setChoiceValues(["ほかの参加者と競い合うこと","制限時間内に答える緊張感","正解したときの達成感","みんなで盛り上がれること","その他","特に面白いと感じた点はなかった"]).setHelpText("当てはまるものを選んでください（複数選択可）。").setRequired(false);
  f.addParagraphTextItem().setTitle("[World Quiz Battle] 印象に残ったことや改善してほしいことはありますか？").setHelpText("具体的な場面や気づきがあれば、自由に書いてください。").setRequired(false);
  f.addScaleItem().setTitle("[World Adventure] どのくらい楽しめましたか？").setBounds(1,5).setLabels("楽しくなかった","とても楽しかった").setRequired(false);
  f.addCheckboxItem().setTitle("[World Adventure] どんなところが面白かったですか？").setChoiceValues(["冒険するような体験","新しい場所や文化を発見すること","ゲーム感覚で学べること","次に何が起こるかという期待感","その他","特に面白いと感じた点はなかった"]).setHelpText("当てはまるものを選んでください（複数選択可）。").setRequired(false);
  f.addParagraphTextItem().setTitle("[World Adventure] 印象に残ったことや改善してほしいことはありますか？").setHelpText("具体的な場面や気づきがあれば、自由に書いてください。").setRequired(false);
  rating('TimePalette の体験全体はいかがでしたか？');
  rating('画面の見やすさ・操作のしやすさはいかがでしたか？');
  rating('世界の文化や地理への興味は高まりましたか？');
  rating('写真付きクイズは学びに役立つと感じましたか？');
  f.addMultipleChoiceItem().setTitle('授業や学習で TimePalette を使ってみたいですか？').setChoiceValues(['ぜひ使いたい','機会があれば使いたい','まだ分からない','今のところ使う予定はない']).setRequired(true);
  f.addParagraphTextItem().setTitle('良かった点や印象に残ったことを教えてください。');
  f.addParagraphTextItem().setTitle('改善してほしい点や追加してほしい機能はありますか？');
  if(f.supportsAdvancedResponderPermissions())f.setPublished(true);
  f.setAcceptingResponses(true);
  f.setPublishingSummary(false);
  const sheet=SpreadsheetApp.create('TimePalette 体験会アンケート 回答');
  f.setDestination(FormApp.DestinationType.SPREADSHEET,sheet.getId());
  p.setProperty('FORM_ID',f.getId());
  console.log('編集用フォーム: '+f.getEditUrl());console.log('回答一覧: '+sheet.getUrl());console.log('設定完了。ウェブアプリをデプロイしてください。');
}
const WORKSHOP_MODES=["World Journey","World Shuffle","World Quiz Battle","World Adventure"];
const WORKSHOP_SELECTOR="体験したモードを選んでください（複数選択可）。";
function normalizeAlias_(alias){
  const value=String(alias||'');
  if(value&&!/^[a-z0-9][a-z0-9-]{0,47}$/.test(value))throw new Error('Invalid form alias');
  return value;
}
function configuredForm_(alias,allowClosed){
  const a=normalizeAlias_(alias),p=PropertiesService.getScriptProperties();
  let f;
  if(a){
    const url=p.getProperty('FORM_URL_'+a);
    if(!url||!/^https:\/\/docs\.google\.com\/forms\/d\/[A-Za-z0-9_-]+\/edit(?:[?#].*)?$/.test(url))throw new Error('Form not registered. Use an editor URL.');
    f=FormApp.openByUrl(url);
  }else{
    const id=p.getProperty('FORM_ID');if(!id)throw new Error('FORM_ID missing');
    f=FormApp.openById(id);
  }
  if(f.collectsEmail()||f.hasLimitOneResponsePerUser()||f.isQuiz())throw new Error('Only anonymous, unrestricted non-quiz forms are supported.');
  if(!allowClosed&&(!f.isAcceptingResponses()||(f.supportsAdvancedResponderPermissions()&&!f.isPublished())))throw new Error('Form is closed.');
  return f;
}
function describe_(item){
  const T=FormApp.ItemType,t=item.getType();let x,type;
  if(t===T.SCALE){x=item.asScaleItem();type=x.getLowerBound()===1&&x.getUpperBound()===5?'rating':'scale';}
  else if(t===T.RATING){x=item.asRatingItem();type='rating';}
  else if(t===T.MULTIPLE_CHOICE){x=item.asMultipleChoiceItem();type='choice';if(x.hasOtherOption())throw new Error('Other input not supported');}
  else if(t===T.CHECKBOX){x=item.asCheckboxItem();type='checkbox';if(x.hasOtherOption())throw new Error('Other input not supported');}
  else if(t===T.LIST){x=item.asListItem();type='list';}
  else if(t===T.TEXT){x=item.asTextItem();type='text';}
  else if(t===T.PARAGRAPH_TEXT){x=item.asParagraphTextItem();type='paragraph';}
  else throw new Error('Unsupported form item: '+t);
  const q={id:String(item.getId()),title:x.getTitle(),help:x.getHelpText()||'',required:x.isRequired(),type:type};
  if(t===T.SCALE){q.min=x.getLowerBound();q.max=x.getUpperBound();q.left=x.getLeftLabel();q.right=x.getRightLabel();}
  if(t===T.RATING){q.min=1;q.max=x.getRatingScaleLevel();}
  if(['choice','checkbox','list'].includes(type))q.options=x.getChoices().map(c=>c.getValue());
  return {q:q,item:x};
}
function surveyState_(alias,allowClosed){
  const f=configuredForm_(alias,allowClosed);
  const items=f.getItems().filter(i=>i.getType()!==FormApp.ItemType.SECTION_HEADER).map(describe_);
  if(!items.length)throw new Error('No supported questions');
  const selector=items.find(({q})=>q.title===WORKSHOP_SELECTOR&&q.type==='checkbox');
  if(selector){items.forEach(({q})=>{const mode=WORKSHOP_MODES.find(m=>selector.q.options.includes(m)&&q.title.startsWith('['+m+'] '));if(mode){q.mode=mode;if(q.type==='rating'||q.type==='scale')q.required=true;}});}
  const form={title:f.getTitle(),description:f.getDescription(),items:items.map(x=>x.q)};
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([f.getId(),form]));
  const revision=Utilities.base64EncodeWebSafe(bytes);
  return {f,items,form,revision};
}
function doGet(e){
  if(e&&e.parameter&&e.parameter.admin==='1')return HtmlService.createHtmlOutput(ADMIN_HTML).setTitle('TimeForm Studio').addMetaTag('viewport','width=device-width, initial-scale=1');
  let alias='';
  try{alias=normalizeAlias_(e&&e.parameter&&e.parameter.form);}catch(err){return HtmlService.createHtmlOutput('Invalid form link');}
  // Send the initial schema with the HTML rather than making the browser start another GAS request.
  let initial;
  try{initial=getSurvey(alias);}catch(err){
    console.error('TimeForm initial schema: '+String(err));
    initial={ok:false};
  }
  const boot=safeScriptJson_({alias:alias,initial:initial});
  const page=SURVEY_HTML.replace('<script>',()=>'<script>const TIMEFORM_BOOT='+boot+';const TIMEFORM_ALIAS=TIMEFORM_BOOT.alias;\n');
  return HtmlService.createHtmlOutput(page).setTitle('TimeForm').addMetaTag('viewport','width=device-width, initial-scale=1, viewport-fit=cover');
}
function safeScriptJson_(value){
  return JSON.stringify(value).replace(/[<>&\u2028\u2029]/g,ch=>'\\u'+ch.charCodeAt(0).toString(16).padStart(4,'0'));
}
function getSurvey(alias){
  const state=surveyState_(alias);
  return {ok:true,form:state.form,revision:state.revision,style:themeSettings_(alias),nativeUrl:state.f.getPublishedUrl()};
}
function submitSurvey(payload){
  if(!payload||typeof payload!=='object')throw new Error('Invalid payload');
  const answers=payload.answers;
  if(!answers||typeof answers!=='object'||Array.isArray(answers)||JSON.stringify(answers).length>32000||Object.keys(answers).length>100)throw new Error('Invalid response');
  const {f,items,revision}=surveyState_(payload.alias);
  if(revision!==payload.revision)return {ok:false,changed:true};
    const a=answers,ids=items.map(x=>x.q.id);
    if(Object.keys(a).some(k=>!ids.includes(k)))throw new Error('Unknown answer');
    const selector=items.find(({q})=>q.title===WORKSHOP_SELECTOR);
    const selected=selector&&Array.isArray(a[selector.q.id])?a[selector.q.id]:[];
    let response=f.createResponse();
    items.forEach(({q,item})=>{
      const v=a[q.id],empty=v===undefined||v===null||(typeof v==='string'&&!v.trim())||(Array.isArray(v)&&!v.length);
      if(q.mode&&!selected.includes(q.mode)){if(!empty)throw new Error('Answer for unselected mode');return;}
      if(empty){if(q.required)throw new Error('Required answer missing');return;}
      if(q.type==='rating'||q.type==='scale'){if(!Number.isInteger(v)||v<q.min||v>q.max)throw new Error('Invalid rating');}
      else if(q.type==='checkbox'){if(!Array.isArray(v)||new Set(v).size!==v.length||v.some(s=>!q.options.includes(s))||(v.includes('特に面白いと感じた点はなかった')&&v.length>1))throw new Error('Invalid options');}
      else if(q.options){if(typeof v!=='string'||!q.options.includes(v))throw new Error('Invalid option');}
      else if(typeof v!=='string'||v.length>3000)throw new Error('Invalid text');
      response=response.withItemResponse(item.createResponse(v));
    });
    response.submit();
    return {ok:true};
}

const TIMEFORM_THEMES={"premium":{"label":"Premium","a":"#6454d9","b":"#393076","bg":"#edf1f9","light":"#efecff"},"ocean":{"label":"Ocean","a":"#126e9d","b":"#16486c","bg":"#e6f5fc","light":"#e1f3fb"},"forest":{"label":"Forest","a":"#24734f","b":"#164333","bg":"#e8f4ec","light":"#e1f2e6"},"sunset":{"label":"Sunset","a":"#a54d68","b":"#743d61","bg":"#fff1ed","light":"#fae9ee"},"midnight":{"label":"Midnight","a":"#53638c","b":"#1d2948","bg":"#e8ecf5","light":"#e9edf8"}};
const TIMEFORM_PUBLIC='https://nakacy0919-git.github.io/form/';
function themeSettings_(alias){
  const raw=PropertiesService.getScriptProperties().getProperty('FORM_STYLE_'+(alias||'default'));
  try{return cleanStyle_(JSON.parse(raw||'{}'));}catch(e){return cleanStyle_({});}
}
function cleanStyle_(s){
  s=s||{};
  return {theme:Object.prototype.hasOwnProperty.call(TIMEFORM_THEMES,s.theme)?s.theme:'premium',sound:['soft','bell','off'].includes(s.sound)?s.sound:'soft',motion:s.motion!==false};
}
function adminAuth_(key){
  const expected=PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if(!expected||expected.length<32||typeof key!=='string'||key.length>200)throw new Error('管理者認証に失敗しました。ADMIN_KEYを確認してください。');
  const x=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key),y=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,expected);
  let diff=0;for(let i=0;i<x.length;i++)diff|=x[i]^y[i];
  if(diff!==0)throw new Error('管理者認証に失敗しました。');
}
function adminList(key){
  adminAuth_(key);
  const p=PropertiesService.getScriptProperties(),props=p.getProperties(),aliases=[];
  if(props.FORM_ID)aliases.push('');
  Object.keys(props).filter(k=>k.startsWith('FORM_URL_')).sort().forEach(k=>{const a=k.slice(9);if(/^[a-z0-9][a-z0-9-]{0,47}$/.test(a))aliases.push(a);});
  return aliases.map(alias=>{
    try{const state=surveyState_(alias,true);return {alias,title:state.form.title,questions:state.form.items.length,style:themeSettings_(alias),url:TIMEFORM_PUBLIC+(alias?'?form='+encodeURIComponent(alias):'')};}
    catch(e){return {alias,title:'フォームを読み込めません',questions:0,style:themeSettings_(alias),url:TIMEFORM_PUBLIC+(alias?'?form='+encodeURIComponent(alias):'')};}
  });
}
function adminRegister(key,payload){
  adminAuth_(key);
  if(!payload||payload.confirm!==true)throw new Error('公開許可を確認してください。');
  const alias=normalizeAlias_(payload.alias);
  if(!alias||alias==='default')throw new Error('識別名を指定してください（default は予約済み）。');
  const url=String(payload.url||'').trim(),m=url.match(/^https:\/\/docs\.google\.com\/forms\/d\/([A-Za-z0-9_-]+)\/edit(?:[?#].*)?$/);
  if(!m)throw new Error('Googleフォームの編集用URLを入力してください。');
  const canonical='https://docs.google.com/forms/d/'+m[1]+'/edit',f=FormApp.openByUrl(canonical);
  if(f.collectsEmail()||f.hasLimitOneResponsePerUser()||f.isQuiz()||!f.isAcceptingResponses()||(f.supportsAdvancedResponderPermissions()&&!f.isPublished()))throw new Error('匿名・一般公開・回答受付中のアンケートのみ登録できます。');
  const items=f.getItems().filter(i=>i.getType()!==FormApp.ItemType.SECTION_HEADER).map(describe_);
  if(!items.length||items.length>100)throw new Error('対応する質問が1〜100問必要です。');
  const p=PropertiesService.getScriptProperties(),lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    if(p.getProperty('FORM_URL_'+alias))throw new Error('識別名が既に使用されています。');
    if(Object.keys(p.getProperties()).filter(k=>k.startsWith('FORM_URL_')).length>=80)throw new Error('登録上限に達しました。');
    p.setProperties({['FORM_URL_'+alias]:canonical,['FORM_STYLE_'+alias]:JSON.stringify(cleanStyle_(payload.style))});
  }finally{lock.releaseLock();}
  return {ok:true,alias};
}
function adminDetail(key,alias){
  adminAuth_(key);const a=normalizeAlias_(alias),state=surveyState_(a,true);
  return {alias:a,form:state.form,style:themeSettings_(a),url:TIMEFORM_PUBLIC+(a?'?form='+encodeURIComponent(a):''),editUrl:state.f.getEditUrl()};
}
function adminSaveStyle(key,alias,style){
  adminAuth_(key);const a=normalizeAlias_(alias);configuredForm_(a,true);
  const safe=cleanStyle_(style);
  PropertiesService.getScriptProperties().setProperty('FORM_STYLE_'+(a||'default'),JSON.stringify(safe));
  return {ok:true,style:safe};
}
function adminStats(key,alias){
  adminAuth_(key);const state=surveyState_(alias,true);
  const since=new Date(Date.now()-30*86400000),all=state.f.getResponses(since),sample=all.slice(-500),rows=state.form.items.map(q=>({id:q.id,title:q.title,type:q.type,n:0,sum:0,counts:new Map()})),byId=new Map(rows.map(r=>[r.id,r]));
  for(const response of sample)for(const answer of response.getItemResponses()){
    const r=byId.get(String(answer.getItem().getId()));if(!r)continue;
    const v=answer.getResponse();if(v==null||v===''||(Array.isArray(v)&&!v.length))continue;r.n++;
    if(r.type==='rating'||r.type==='scale'){const n=Number(v);if(Number.isFinite(n)){r.sum+=n;r.counts.set(String(n),(r.counts.get(String(n))||0)+1);}}
    else if(['choice','checkbox','list'].includes(r.type)){for(const x of (Array.isArray(v)?v:[v]))r.counts.set(String(x),(r.counts.get(String(x))||0)+1);}
  }
  return {total:all.length,sample:sample.length,days:30,questions:rows.map(r=>({title:r.title,type:r.type,n:r.n,average:(r.type==='rating'||r.type==='scale')&&r.n?r.sum/r.n:null,counts:Array.from(r.counts,([label,count])=>({label,count})).sort((a,b)=>b.count-a.count)}))};
}
// HTML is split into short string literals for reliable Apps Script editor paste.
const SURVEY_HTML = [
  "<!doctype html>\n<html lang=\"ja\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=dev",
  "ice-width, initial-scale=1, viewport-fit=cover\"><meta name=\"theme-color\" content=\"#f5f5fb\"><title>Ti",
  "meForm</title>\n<style>\n*{box-sizing:border-box}body{margin:0;background:radial-gradient(ellipse at 9",
  "0% 0,#e9e4ff,transparent 55%),#f5f5fb;color:#22243a;font-family:system-ui,-apple-system,\"Hiragino Sa",
  "ns\",sans-serif;line-height:1.6}button,input,textarea{font:inherit}button{cursor:pointer;touch-action",
  ":manipulation}button:focus-visible,input:focus-visible,textarea:focus-visible{outline:3px solid #534",
  "6c8;outline-offset:4px}main{max-width:790px;margin:auto;padding:26px 18px 64px}header{display:flex;a",
  "lign-items:center;justify-content:space-between;gap:12px}.brand{font-size:23px;font-weight:850;lette",
  "r-spacing:-1px}.brand span{color:#6554d7}.sub{font-size:12px;color:#686a80;letter-spacing:1px}.sound",
  "{border:1px solid #d8d5e9;border-radius:30px;padding:10px 16px;background:white;color:#42445b}.hero{",
  "margin:25px 0 16px;background:#29234c;color:white;padding:24px 26px;border-radius:24px;position:rela",
  "tive;overflow:hidden}.hero:after{content:\"\";width:180px;height:180px;border:28px solid #8070e64d;bor",
  "der-radius:50%;position:absolute;right:-55px;top:-60px;pointer-events:none}.eyebrow{font-size:12px;f",
  "ont-weight:700;letter-spacing:2px;color:#c7baff}h1{font-size:clamp(23px,5vw,34px);line-height:1.3;ma",
  "rgin:8px 0}h2{font-size:clamp(21px,4vw,29px);line-height:1.45;margin:9px 0 22px;overflow-wrap:anywhe",
  "re}.hero p{font-size:14px;margin:0;color:#eeeafa}.notice{font-size:13px;color:#705424;background:#ff",
  "f4d9;border-radius:12px;padding:10px 14px;margin:12px 0}.progressline{display:flex;justify-content:s",
  "pace-between;font-size:13px;color:#686a80;margin:20px 0 8px}.track{height:8px;background:#e4e1ef;bor",
  "der-radius:10px;overflow:hidden}.fill{height:100%;background:#6b59df;border-radius:10px;transition:w",
  "idth .3s}.panel{background:#fff;border:1px solid #e9e7f0;box-shadow:0 12px 35px #28204b0b;border-rad",
  "ius:24px;padding:clamp(20px,4vw,36px);margin-top:20px;animation:appear .24s ease}.kicker{color:#6454",
  "c7;font-weight:800;font-size:13px;letter-spacing:1px}.req{font-size:12px;color:#9c3558;margin-left:8",
  "px}.hint{color:#66697c;font-size:14px}.choices{display:grid;gap:12px}.option{border:2px solid #e7e5f",
  "0;background:#faf9fd;min-height:66px;padding:15px 18px;border-radius:16px;text-align:left;color:#272",
  "73d;display:flex;align-items:center;gap:13px;font-weight:650}.option.selected{border-color:#6654d7;b",
  "ackground:#eeeaff;color:#4131a1}.option:active,.star:active{transform:scale(.97)}.mark{width:24px;he",
  "ight:24px;flex-shrink:0;border:2px solid #b6b2cb;border-radius:50%;display:grid;place-items:center}.",
  "multi .mark{border-radius:7px}.selected .mark{background:#6654d7;border-color:#6654d7;color:white}.s",
  "tars{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:6px}.star{border:1px solid #e9e6",
  "f2;background:#faf9fd;border-radius:15px;min-width:0;padding:14px 0;color:#a5a2b5;font-size:clamp(26",
  "px,7vw,49px);line-height:1.2}.star.on{background:#fff4d6;color:#b87800;border-color:#f0d18a}.star sm",
  "all{display:block;font-size:13px;color:#606074;margin-top:7px}.ratinglabel{text-align:center;font-we",
  "ight:700;color:#6554c7;margin:16px 0 0;min-height:26px}.scale{display:flex;gap:8px;flex-wrap:wrap}.s",
  "cale button{flex:1;min-width:44px;min-height:54px;border:2px solid #e7e5f0;border-radius:12px;backgr",
  "ound:#faf9fd;color:#333}.scale button.selected{background:#6654d7;color:white;border-color:#6654d7}t",
  "extarea,input[type=text],input[type=date],input[type=time]{width:100%;border:2px solid #e4e1ed;borde",
  "r-radius:15px;padding:16px;background:#fbfaff;color:#222;min-height:56px}textarea{min-height:155px;r",
  "esize:vertical}.nav{display:flex;gap:12px;margin-top:24px}.nav button{border:0;border-radius:16px;mi",
  "n-height:58px;font-weight:750;padding:12px 24px}.back{background:#efedf6;color:#4c4963}.next{backgro",
  "und:#6353d4;color:white;flex:1;box-shadow:0 6px 16px #6353d433}.next:disabled{opacity:.48;cursor:not",
  "-allowed}.error{color:#a52c49;font-size:14px;white-space:pre-wrap}.done{text-align:center;padding:40",
  "px 15px}.check{display:grid;place-items:center;margin:auto;width:90px;height:90px;border-radius:50%;",
  "background:#e6f7ed;color:#177c50;font-size:56px}.foot{text-align:center;font-size:12px;color:#747488",
  ";margin:22px 0}.confetti{position:fixed;pointer-events:none;top:-15px;width:9px;height:16px;animatio",
  "n:fall 1.7s ease-in forwards;z-index:5}@keyframes fall{to{transform:translateY(105vh) rotate(600deg)",
  ";opacity:0}}@keyframes appear{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:transl",
  "ateY(0)}}@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transitio",
  "n:none!important}.confetti{display:none}}\n.mode-icon{font-size:28px;line-height:1.2}.option span:las",
  "t-child{overflow-wrap:anywhere}\n/* TimeForm / premium responsive design */\n:root{color-scheme:light;",
  "--ink:#171c35;--muted:#666d87;--accent:#6454d9;--gold:#be7b12;--line:#e4e5f0}\nbody{color:var(--ink);",
  "background:radial-gradient(ellipse at 12% 3%,#d8dfff 0,transparent 45%),radial-gradient(ellipse at 1",
  "00% 45%,#f6e2ff 0,transparent 44%),linear-gradient(155deg,#f5f7ff,#edf1f9 55%,#f8f7ff);min-height:10",
  "0vh}\nmain{max-width:940px;padding:32px 24px 64px}header{padding:4px 0 7px}.brand{display:flex;align-",
  "items:center;gap:0;font-size:27px;letter-spacing:-1.5px;font-weight:900}.brand:before{content:\"\";dis",
  "play:inline-block;width:31px;height:31px;margin-right:10px;border-radius:11px;background:radial-grad",
  "ient(circle at 34% 32%,#fff 0 9%,transparent 10%),radial-gradient(circle at 70% 34%,#b9f7e7 0 10%,tr",
  "ansparent 11%),radial-gradient(circle at 35% 70%,#ffd986 0 10%,transparent 11%),linear-gradient(135d",
  "eg,#9d83ff,#5041bb);box-shadow:0 6px 14px #5147b43d}.brand span{color:#6454d9}.sub{font-size:10px;le",
  "tter-spacing:2px;margin-left:42px;font-weight:750}.sound{min-height:44px;box-shadow:0 3px 10px #2925",
  "4a08;background:#ffffffd9;font-weight:650}\n.hero{background:linear-gradient(125deg,#171d40 0%,#39307",
  "6 54%,#6355be 100%);border:1px solid #8577ca40;border-radius:30px;padding:clamp(26px,5vw,46px);margi",
  "n:26px 0 18px;box-shadow:0 18px 48px #35347330;isolation:isolate;min-height:176px}.hero:after{width:",
  "280px;height:280px;right:-80px;top:-120px;border:1px solid #ffffff4d;box-shadow:0 0 0 30px #ffffff0a",
  ",0 0 0 65px #ffffff08;z-index:-1}.hero:before{content:\"\";position:absolute;right:0;bottom:0;inset:0;",
  "background-image:radial-gradient(circle,#fff8 1px,transparent 1.5px);background-size:22px 22px;mask-",
  "image:linear-gradient(90deg,transparent 55%,#000);z-index:-1;opacity:.35}.hero h1{font-size:clamp(27",
  "px,5vw,43px);letter-spacing:-.035em;max-width:90%;margin:14px 0 11px}.hero p{max-width:75ch;white-sp",
  "ace:pre-wrap}.eyebrow{display:inline-flex;align-items:center;gap:8px;background:#ffffff15;border:1px",
  " solid #ffffff35;border-radius:30px;padding:6px 12px;letter-spacing:1.8px;color:#edeaff;font-size:10",
  "px}\n.progressline{margin-top:26px;font-weight:750;letter-spacing:.4px}.track{height:9px;background:#",
  "dfe2f0}.fill{background:linear-gradient(90deg,#5b50d4,#a174ee,#df9dc5);box-shadow:0 0 12px #9981ed80",
  "}.panel{border:1px solid #ffffff;border-radius:30px;padding:clamp(22px,5vw,44px);box-shadow:0 20px 6",
  "5px #31376917,0 2px 5px #28365a06;animation:appear .38s cubic-bezier(.2,.8,.2,1)}.kicker{display:inl",
  "ine-block;background:#efecff;padding:7px 12px;border-radius:30px;font-size:11px;letter-spacing:1.4px",
  "}.panel h2{font-size:clamp(23px,4vw,34px);letter-spacing:-.025em;margin:19px 0 25px}.req{display:inl",
  "ine-block;background:#f4eef6;padding:2px 8px;border-radius:8px;vertical-align:middle;font-weight:650",
  "}.hint{line-height:1.8;white-space:pre-wrap}.choices{gap:14px}.option{position:relative;min-height:7",
  "5px;border:1.5px solid #e2e4f0;background:linear-gradient(140deg,#fff,#f8f8fe);border-radius:19px;pa",
  "dding:18px 20px;box-shadow:0 4px 10px #29325906;transition:background .18s,border .18s,transform .18",
  "s,box-shadow .18s}.option.selected{border:2px solid #7866de;background:linear-gradient(135deg,#f3eff",
  "f,#e9e7ff);box-shadow:0 5px 20px #7761d51c}.option:hover{border-color:#9788e6}.mark{width:27px;heigh",
  "t:27px}.selected .mark{animation:mark-pop .28s ease-out}.mode-grid{grid-template-columns:repeat(2,mi",
  "nmax(0,1fr))}.mode-grid .option{display:grid;grid-template-columns:1fr auto;grid-template-rows:auto ",
  "auto;gap:12px;align-items:start;min-height:126px;padding:20px}.mode-grid .mark{grid-column:2;grid-ro",
  "w:1}.mode-grid .mode-icon{grid-column:1;grid-row:1;font-size:40px}.mode-grid .option span:last-child",
  "{grid-row:2;grid-column:1/-1;font-size:clamp(14px,2.4vw,20px)}.mode-grid .option:nth-child(1){backgr",
  "ound:linear-gradient(140deg,#f1faff,#e4f1ff)}.mode-grid .option:nth-child(2){background:linear-gradi",
  "ent(140deg,#faf5ff,#ede7ff)}.mode-grid .option:nth-child(3){background:linear-gradient(140deg,#fff9e",
  "b,#ffedcc)}.mode-grid .option:nth-child(4){background:linear-gradient(140deg,#f0fff6,#ddf3ea)}.mode-",
  "grid .option:last-child:not(:nth-child(4)){grid-column:1/-1;min-height:64px;display:flex;align-items",
  ":center}\n.stars{gap:12px}.star{padding:18px 0 13px;border:1px solid #e5e5ef;border-radius:20px;backg",
  "round:linear-gradient(145deg,#fff,#f5f5fb);box-shadow:0 4px 10px #242b5208;transition:transform .18s",
  ",background .18s,border .18s;font-size:clamp(27px,7vw,58px);color:#c1c3d1}.star.on{color:#bd7d12;bac",
  "kground:linear-gradient(150deg,#fff9e8,#ffe8b7);border-color:#edc979;text-shadow:0 2px 0 #ffe1a6;box",
  "-shadow:0 5px 20px #f1c66d24}.star[aria-pressed=true]{outline:2px solid #c18b24;outline-offset:2px}.",
  "star small{font-weight:750}.ratinglabel{color:#4f46ac}.scale button{min-height:62px;border-radius:16",
  "px}.scale button.selected{background:linear-gradient(130deg,#7b67e3,#4f47c3)}textarea,input[type=tex",
  "t],input[type=date],input[type=time]{border-radius:18px;background:#f8f9fd;border-color:#e1e4ef;line",
  "-height:1.8}.nav{margin-top:30px}.nav button{border-radius:18px;min-height:64px}.next{background:lin",
  "ear-gradient(120deg,#7460e2,#5149c9);box-shadow:0 10px 25px #6253d43b}.next:hover:not(:disabled){fil",
  "ter:brightness(1.06)}.back:disabled{opacity:.4}.done{position:relative;padding:45px 14px}.check{widt",
  "h:110px;height:110px;box-shadow:0 0 0 12px #e6f7ed80,0 12px 25px #31a36f1f;animation:mark-pop .55s c",
  "ubic-bezier(.18,.8,.22,1.2)}.done h2{font-size:44px}.foot{font-size:11px;letter-spacing:1px}.confett",
  "i{border-radius:3px}.status-tools{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.reload{fon",
  "t-size:12px;border:0;background:none;text-decoration:underline;color:#5145bc;min-height:44px;padding",
  ":4px 10px}.sync-label{font-size:11px;color:#6b7186;font-weight:600}.question-mode{display:block;colo",
  "r:#6254c5;font-size:13px;margin-top:12px;font-weight:800;letter-spacing:.2px}@keyframes mark-pop{0%{",
  "transform:scale(.75)}70%{transform:scale(1.08)}100%{transform:scale(1)}}@media(max-width:480px){main",
  "{padding:20px 14px 48px}.hero{border-radius:23px;min-height:150px}.panel{border-radius:24px}.stars{g",
  "ap:6px}.star{border-radius:13px}.mode-grid .option{min-height:108px;padding:13px}.brand{font-size:23",
  "px}.sub{letter-spacing:.7px}.hero h1{max-width:100%}}@media(prefers-reduced-motion:reduce){*,*:befor",
  "e,*:after{animation:none!important;transition:none!important}}\n[hidden]{display:none!important}.ques",
  "tion-mode{margin-bottom:-6px}[data-theme]{--brand:#6454d9;--deep:#393076;--wash:#edf1f9;--pale:#efec",
  "ff}[data-theme] body{background:radial-gradient(ellipse at 10% 0,var(--pale),transparent 50%),linear",
  "-gradient(140deg,#f8faff,var(--wash))}[data-theme] .hero{background:linear-gradient(125deg,#181d35,v",
  "ar(--deep),var(--brand))}[data-theme] .brand span,[data-theme] .question-mode,[data-theme] .kicker,[",
  "data-theme] .ratinglabel,[data-theme] .reload{color:var(--brand)}[data-theme] .kicker{background:var",
  "(--pale)}[data-theme] .next,[data-theme] .selected .mark,[data-theme] .scale button.selected{backgro",
  "und:var(--brand);border-color:var(--brand)}[data-theme] .option.selected{background:var(--pale);bord",
  "er-color:var(--brand);color:var(--deep)}[data-theme] .fill{background:linear-gradient(90deg,var(--de",
  "ep),var(--brand))}[data-motion=off] *,[data-motion=off] *:before,[data-motion=off] *:after{animation",
  ":none!important;transition:none!important}[data-motion=off] .confetti{display:none}.connection-skele",
  "ton{display:grid;gap:12px;padding:8px 0}.connection-skeleton i{height:18px;background:#e9e8f2;border",
  "-radius:8px;animation:tf-loading 1.4s ease-in-out infinite alternate}.connection-skeleton i:nth-chil",
  "d(2){width:72%}.connection-skeleton i:nth-child(3){height:54px}.connection-actions{display:flex;flex",
  "-wrap:wrap;gap:10px;margin-top:12px;align-items:center}.native-link{display:inline-flex;min-height:4",
  "4px;align-items:center;color:#5145bc;font-size:13px;font-weight:700;text-decoration:underline}.fill{",
  "width:0}@keyframes tf-loading{to{opacity:.45}}@media(prefers-reduced-motion:reduce){.connection-skel",
  "eton i{animation:none}}</style></head><body><main><header><div><div class=\"brand\">Time<span>Form</sp",
  "an></div><div class=\"sub\">A BETTER WAY TO ASK</div></div><button class=\"sound\" id=\"sound\" aria-press",
  "ed=\"false\">♪ 音 OFF</button></header><section class=\"hero\"><div class=\"eyebrow\">INTERACTIVE SURVEY</d",
  "iv><h1 id=\"title\">TimePalette 体験会アンケート</h1><p id=\"description\">2026年12月12日 ｜ 皆さまのご意見を今後の改善に活かします。</p",
  "></section><div id=\"notice\" class=\"notice\" role=\"status\">接続確認中…</div><div class=\"status-tools\" id=\"s",
  "yncTools\" hidden><span class=\"sync-label\">● Googleフォーム連携</span><button class=\"reload\" id=\"reload\">最新",
  "の質問を読み込む</button></div><div id=\"progress\"><div class=\"progressline\"><span id=\"step\"></span><span id=",
  "\"count\"></span></div><div class=\"track\" role=\"progressbar\" aria-label=\"回答進捗\" aria-valuemin=\"0\" aria-",
  "valuemax=\"100\"><div class=\"fill\" id=\"fill\"></div></div></div><section class=\"panel\" id=\"panel\" aria-",
  "label=\"アンケート\" aria-busy=\"true\"><div class=\"connection-skeleton\" aria-hidden=\"true\"><i></i><i></i><i>",
  "</i></div><p class=\"hint\" role=\"status\">アンケートを準備しています…</p><noscript>JavaScriptを有効にして、ページを再読み込みしてください",
  "。</noscript></section><p class=\"foot\">TIMEFORM · GOOGLE FORMS CONNECTED</p></main>\n<script>\nconst de",
  "mo={title:\"TimePalette 体験会アンケート\",description:\"2026年12月12日 ｜ 皆さまのご意見を今後の改善に活かします。\",items:[\n{\"id\":\"mod",
  "es\",\"type\":\"checkbox\",\"title\":\"体験したモードを選んでください（複数選択可）。\",\"required\":true,\"options\":[\"World Journey\",\"",
  "World Shuffle\",\"World Quiz Battle\",\"World Adventure\",\"その他・見学\"],\"help\":\"選んだモードについてのみ、詳しい質問が表示されます。\"},",
  "\n{\"id\":\"journey_rating\",\"type\":\"rating\",\"title\":\"[World Journey] どのくらい楽しめましたか？\",\"required\":true,\"min",
  "\":1,\"max\":5,\"left\":\"楽しくなかった\",\"right\":\"とても楽しかった\",\"mode\":\"World Journey\"},\n{\"id\":\"journey_good\",\"type\"",
  ":\"checkbox\",\"title\":\"[World Journey] どんなところが面白かったですか？\",\"required\":false,\"options\":[\"世界を旅するような体験\",\"写真",
  "を見ながらクイズに挑戦すること\",\"国や地域について新しい知識を得ること\",\"国を巡りながら学ぶこと\",\"その他\",\"特に面白いと感じた点はなかった\"],\"mode\":\"World Journey\",",
  "\"help\":\"当てはまるものを選んでください（複数選択可）。\"},\n{\"id\":\"journey_comment\",\"type\":\"paragraph\",\"title\":\"[World Journe",
  "y] 印象に残ったことや改善してほしいことはありますか？\",\"required\":false,\"mode\":\"World Journey\",\"help\":\"具体的な場面や気づきがあれば、自由に書いてく",
  "ださい。\"},\n{\"id\":\"shuffle_rating\",\"type\":\"rating\",\"title\":\"[World Shuffle] どのくらい楽しめましたか？\",\"required\":tr",
  "ue,\"min\":1,\"max\":5,\"left\":\"楽しくなかった\",\"right\":\"とても楽しかった\",\"mode\":\"World Shuffle\"},\n{\"id\":\"shuffle_good\"",
  ",\"type\":\"checkbox\",\"title\":\"[World Shuffle] どんなところが面白かったですか？\",\"required\":false,\"options\":[\"どんな問題が出るか",
  "分からない楽しさ\",\"さまざまな国・地域の問題に出会えること\",\"幅広いジャンルのクイズに挑戦すること\",\"写真を手掛かりに答えを考えること\",\"その他\",\"特に面白いと感じた点はなかった\"],\"mo",
  "de\":\"World Shuffle\",\"help\":\"当てはまるものを選んでください（複数選択可）。\"},\n{\"id\":\"shuffle_comment\",\"type\":\"paragraph\",\"t",
  "itle\":\"[World Shuffle] 印象に残ったことや改善してほしいことはありますか？\",\"required\":false,\"mode\":\"World Shuffle\",\"help\":\"具体",
  "的な場面や気づきがあれば、自由に書いてください。\"},\n{\"id\":\"battle_rating\",\"type\":\"rating\",\"title\":\"[World Quiz Battle] どのくらい",
  "楽しめましたか？\",\"required\":true,\"min\":1,\"max\":5,\"left\":\"楽しくなかった\",\"right\":\"とても楽しかった\",\"mode\":\"World Quiz Bat",
  "tle\"},\n{\"id\":\"battle_good\",\"type\":\"checkbox\",\"title\":\"[World Quiz Battle] どんなところが面白かったですか？\",\"require",
  "d\":false,\"options\":[\"ほかの参加者と競い合うこと\",\"制限時間内に答える緊張感\",\"正解したときの達成感\",\"みんなで盛り上がれること\",\"その他\",\"特に面白いと感じた点はなかっ",
  "た\"],\"mode\":\"World Quiz Battle\",\"help\":\"当てはまるものを選んでください（複数選択可）。\"},\n{\"id\":\"battle_comment\",\"type\":\"par",
  "agraph\",\"title\":\"[World Quiz Battle] 印象に残ったことや改善してほしいことはありますか？\",\"required\":false,\"mode\":\"World Quiz ",
  "Battle\",\"help\":\"具体的な場面や気づきがあれば、自由に書いてください。\"},\n{\"id\":\"adventure_rating\",\"type\":\"rating\",\"title\":\"[Wor",
  "ld Adventure] どのくらい楽しめましたか？\",\"required\":true,\"min\":1,\"max\":5,\"left\":\"楽しくなかった\",\"right\":\"とても楽しかった\",\"mo",
  "de\":\"World Adventure\"},\n{\"id\":\"adventure_good\",\"type\":\"checkbox\",\"title\":\"[World Adventure] どんなところが面",
  "白かったですか？\",\"required\":false,\"options\":[\"冒険するような体験\",\"新しい場所や文化を発見すること\",\"ゲーム感覚で学べること\",\"次に何が起こるかという期待感\",\"",
  "その他\",\"特に面白いと感じた点はなかった\"],\"mode\":\"World Adventure\",\"help\":\"当てはまるものを選んでください（複数選択可）。\"},\n{\"id\":\"adventure",
  "_comment\",\"type\":\"paragraph\",\"title\":\"[World Adventure] 印象に残ったことや改善してほしいことはありますか？\",\"required\":false,",
  "\"mode\":\"World Adventure\",\"help\":\"具体的な場面や気づきがあれば、自由に書いてください。\"},\n{id:\"overall\",type:\"rating\",title:\"Ti",
  "mePalette の体験全体はいかがでしたか？\",required:true, min:1,max:5},\n{id:\"ease\",type:\"rating\",title:\"画面の見やすさ・操作のしや",
  "すさはいかがでしたか？\",required:true,min:1,max:5},\n{id:\"interest\",type:\"rating\",title:\"世界の文化や地理への興味は高まりましたか？\",",
  "required:true,min:1,max:5},\n{id:\"learning\",type:\"rating\",title:\"写真付きクイズは学びに役立つと感じましたか？\",required:tru",
  "e,min:1,max:5},\n{id:\"use\",type:\"choice\",title:\"授業や学習で TimePalette を使ってみたいですか？\",required:true,options",
  ":[\"ぜひ使いたい\",\"機会があれば使いたい\",\"まだ分からない\",\"今のところ使う予定はない\"]},\n{id:\"good\",type:\"paragraph\",title:\"良かった点や印象に残ったこ",
  "とを教えてください。\",required:false},\n{id:\"improve\",type:\"paragraph\",title:\"改善してほしい点や追加してほしい機能はありますか？\",requir",
  "ed:false}\n]};\nconst $=id=>document.getElementById(id);let form=demo,answers={},index=0,live=false,bu",
  "sy=false,muted=true,audio,revision=null,nativeUrl='',loading=false,style={theme:'premium',sound:'sof",
  "t',motion:true};const surveyAlias=typeof TIMEFORM_ALIAS==='string'?TIMEFORM_ALIAS:'';let bootstrap=t",
  "ypeof TIMEFORM_BOOT!==\"undefined\"?TIMEFORM_BOOT.initial:null;\nfunction applyStyle(s){style=s||style;",
  "const all={\"premium\":{\"label\":\"Premium\",\"a\":\"#6454d9\",\"b\":\"#393076\",\"bg\":\"#edf1f9\",\"light\":\"#efecff\"",
  "},\"ocean\":{\"label\":\"Ocean\",\"a\":\"#126e9d\",\"b\":\"#16486c\",\"bg\":\"#e6f5fc\",\"light\":\"#e1f3fb\"},\"forest\":{\"",
  "label\":\"Forest\",\"a\":\"#24734f\",\"b\":\"#164333\",\"bg\":\"#e8f4ec\",\"light\":\"#e1f2e6\"},\"sunset\":{\"label\":\"Sun",
  "set\",\"a\":\"#a54d68\",\"b\":\"#743d61\",\"bg\":\"#fff1ed\",\"light\":\"#fae9ee\"},\"midnight\":{\"label\":\"Midnight\",\"a",
  "\":\"#53638c\",\"b\":\"#1d2948\",\"bg\":\"#e8ecf5\",\"light\":\"#e9edf8\"}};const t=all[style.theme]||all.premium;c",
  "onst root=document.documentElement;root.dataset.theme=style.theme;root.dataset.motion=style.motion?'",
  "on':'off';[['--brand',t.a],['--deep',t.b],['--wash',t.bg],['--pale',t.light]].forEach(([k,v])=>root.",
  "style.setProperty(k,v));if(style.sound==='off'){muted=true;$('sound').hidden=true}else $('sound').hi",
  "dden=false;}\nfunction tone(success=false){if(muted||style.sound==='off')return;try{audio=audio||new ",
  "(window.AudioContext||window.webkitAudioContext)();audio.resume().catch(()=>{});(style.sound==='bell",
  "'?(success?[659,880,1047]:[784]):(success?[523,659,784]:[540])).forEach((f,i)=>{const o=audio.create",
  "Oscillator(),g=audio.createGain(),t=audio.currentTime+i*.095;o.type=\"sine\";o.frequency.value=f;g.gai",
  "n.setValueAtTime(0.0001,t);g.gain.exponentialRampToValueAtTime(.07,t+.025);g.gain.exponentialRampToV",
  "alueAtTime(.0001,t+.18);o.connect(g).connect(audio.destination);o.start(t);o.stop(t+.19)})}catch(e){",
  "}}\n$(\"sound\").onclick=()=>{muted=!muted;$(\"sound\").textContent=muted?\"♪ 音 OFF\":\"♪ 音 ON\";$(\"sound\").s",
  "etAttribute(\"aria-pressed\",String(!muted));tone()};\nfunction el(tag,cls,txt){const e=document.create",
  "Element(tag);if(cls)e.className=cls;if(txt!==undefined)e.textContent=txt;return e}\nfunction filled(q",
  "){const v=answers[q.id];return Array.isArray(v)?v.length>0:typeof v===\"string\"?v.trim().length>0:v!=",
  "=undefined&&v!==null}\nfunction valid(q){return !q.required||filled(q)}\nfunction activeItems(){const ",
  "selector=form.items.find(q=>q.title===\"体験したモードを選んでください（複数選択可）。\");const selected=selector&&Array.isAr",
  "ray(answers[selector.id])?answers[selector.id]:[];const visible=form.items.filter(q=>!q.mode||select",
  "ed.includes(q.mode));return selector?[selector,...visible.filter(q=>q.id!==selector.id)]:visible}\nfu",
  "nction pruneHidden(){const active=new Set(activeItems().map(q=>q.id));for(const id of Object.keys(an",
  "swers))if(!active.has(id))delete answers[id]}\nfunction updateProgress(){const visible=activeItems(),",
  "n=visible.filter(filled).length,p=Math.round(n/visible.length*100);$(\"step\").textContent=\"QUESTION \"",
  "+String(index+1).padStart(2,\"0\")+\" / \"+String(visible.length).padStart(2,\"0\");$(\"count\").textContent",
  "=n+\" / \"+visible.length+\" 回答済み\";$(\"fill\").style.width=p+\"%\";$(\"fill\").parentElement.setAttribute(\"ar",
  "ia-valuenow\",p)}\nfunction render(focus=false){const q=activeItems()[index],p=$(\"panel\");p.setAttribu",
  "te(\"aria-busy\",\"false\");p.replaceChildren();if(focus&&style.motion&&!matchMedia(\"(prefers-reduced-mo",
  "tion: reduce)\").matches&&p.animate)p.animate([{opacity:.65,transform:\"translateY(9px)\"},{opacity:1,t",
  "ransform:\"translateY(0)\"}],{duration:300,easing:\"ease-out\"});updateProgress();p.append(el(\"div\",\"kic",
  "ker\",\"QUESTION \"+String(index+1).padStart(2,\"0\")));if(q.mode)p.append(el(\"span\",\"question-mode\",q.mo",
  "de));const h=el(\"h2\",\"\",q.mode?q.title.replace(\"[\"+q.mode+\"] \",\"\"):q.title);h.tabIndex=-1;h.append(e",
  "l(\"span\",\"req\",q.required?\"必須\":\"任意\"));p.append(h);if(q.help)p.append(el(\"p\",\"hint\",q.help));const bo",
  "x=el(\"div\",\"choices\");p.append(box);const change=(v,redraw=true)=>{answers[q.id]=v;pruneHidden();ton",
  "e();if(redraw)render();else{updateProgress();next.disabled=!valid(q)||busy}};\nif(q.type===\"rating\"&&",
  "q.min===1&&q.max===5){box.className=\"stars\";for(let n=1;n<=5;n++){const b=el(\"button\",\"star\"+(answer",
  "s[q.id]>=n?\" on\":\"\"),\"★\");b.type=\"button\";b.setAttribute(\"aria-label\",n+\" / 5\");b.setAttribute(\"aria",
  "-pressed\",String(answers[q.id]===n));b.append(el(\"small\",\"\",String(n)));b.onclick=()=>{change(n);box",
  "Focus(n-1)};box.append(b)}p.append(el(\"div\",\"ratinglabel\",[\"星をタップしてください\",\"1 / 5\",\"2 / 5\",\"3 / 5\",\"4 ",
  "/ 5\",\"5 / 5\"][answers[q.id]||0]));if(q.left||q.right)p.append(el(\"p\",\"hint\",(q.left||\"\")+\" — \"+(q.ri",
  "ght||\"\")))}\nelse if(q.type===\"scale\"||q.type===\"rating\"){box.className=\"scale\";for(let n=q.min;n<=q.",
  "max;n++){const b=el(\"button\",answers[q.id]===n?\"selected\":\"\",String(n));b.setAttribute(\"aria-pressed",
  "\",String(answers[q.id]===n));b.onclick=()=>{change(n);boxFocus(n-q.min)};box.append(b)}if(q.left||q.",
  "right)p.append(el(\"p\",\"hint\",(q.left||\"\")+\" — \"+(q.right||\"\")))}\nelse if([\"choice\",\"checkbox\",\"list\"",
  "].includes(q.type)){const multi=q.type===\"checkbox\";if(multi)box.classList.add(\"multi\");if(q.title==",
  "=\"体験したモードを選んでください（複数選択可）。\")box.classList.add(\"mode-grid\");q.options.forEach((v,i)=>{const on=multi?(",
  "answers[q.id]||[]).includes(v):answers[q.id]===v;const b=el(\"button\",\"option\"+(on?\" selected\":\"\"));b",
  ".type=\"button\";b.setAttribute(\"aria-pressed\",String(on));b.append(el(\"span\",\"mark\",on?\"✓\":\"\"),el(\"sp",
  "an\",\"\",v));if(q.title===\"体験したモードを選んでください（複数選択可）。\"){const icons={\"World Journey\":\"🌍\",\"World Shuffle\":",
  "\"🔀\",\"World Quiz Battle\":\"🏆\",\"World Adventure\":\"🧭\"};if(icons[v])b.insertBefore(el(\"span\",\"mode-icon\",",
  "icons[v]),b.children[1]);}b.onclick=()=>{const none=\"特に面白いと感じた点はなかった\";const previous=answers[q.id]||",
  "[];change(multi?(on?previous.filter(x=>x!==v):v===none?[none]:[...previous.filter(x=>x!==none),v]):v",
  ");boxFocus(i)};box.append(b)})}\nelse{const input=el(q.type===\"paragraph\"?\"textarea\":\"input\");if(q.ty",
  "pe!==\"paragraph\")input.type=q.type===\"date\"?\"date\":q.type===\"time\"?\"time\":\"text\";input.setAttribute(",
  "\"aria-label\",q.title);input.placeholder=\"ここに入力してください\";input.maxLength=3000;input.value=answers[q.id]",
  "||\"\";input.oninput=()=>{answers[q.id]=input.value;updateProgress();next.disabled=!valid(q)||busy};bo",
  "x.append(input)}\nconst error=el(\"p\",\"error\");error.setAttribute(\"role\",\"alert\");p.append(error);cons",
  "t nav=el(\"div\",\"nav\"),back=el(\"button\",\"back\",\"戻る\"),next=el(\"button\",\"next\",index===activeItems().le",
  "ngth-1?\"回答を送信する →\":\"次へ →\");back.disabled=index===0||busy;back.onclick=()=>{index--;render(true)};nex",
  "t.disabled=!valid(q)||busy;next.onclick=async()=>{if(!valid(q)||busy)return;tone();if(index<activeIt",
  "ems().length-1){index++;render(true);return}const missing=activeItems().findIndex(x=>!valid(x));if(m",
  "issing>=0){index=missing;render(true);return}if(!live){finish(false);return}busy=true;next.disabled=",
  "true;back.disabled=true;next.textContent=\"送信中…\";try{const data=await gasCall(\"submitSurvey\",{alias:s",
  "urveyAlias,revision,answers});if(data&&data.changed){error.textContent=\"Googleフォームの内容が更新されました。上の「最新の",
  "質問を読み込む」を押して、再度回答してください。\";busy=false;next.disabled=false;back.disabled=index===0;next.textContent=\"回",
  "答を送信する →\";return}if(!data||!data.ok)throw Error(\"送信できませんでした\");finish(true)}catch(e){error.textConten",
  "t=\"送信できませんでした。回答は画面に残っています。再試行してください。\";busy=false;next.disabled=false;back.disabled=index===0;next.t",
  "extContent=\"回答を送信する →\"}};nav.append(back,next);p.append(nav);if(focus){h.focus();p.scrollIntoView({b",
  "ehavior:\"instant\",block:\"nearest\"})}}\nfunction boxFocus(i){$(\"panel\").querySelectorAll(\".choices but",
  "ton\")[i]?.focus({preventScroll:true})}\nfunction finish(saved){tone(true);$(\"progress\").hidden=true;$",
  "(\"notice\").hidden=true;$(\"syncTools\").hidden=true;const p=$(\"panel\");p.replaceChildren();const d=el(",
  "\"div\",\"done\");d.append(el(\"div\",\"check\",\"✓\"),el(\"h2\",\"\",\"Thank you!\"),el(\"p\",\"\",saved?\"回答を送信しました。ご協力",
  "ありがとうございました。\":\"デモの回答が完了しました。実際の回答は保存されていません。\"));const b=el(\"button\",\"sound\",\"最初に戻る\");b.onclick=()=>{",
  "answers={};index=0;busy=false;$(\"progress\").hidden=false;$(\"notice\").hidden=live;$(\"syncTools\").hidd",
  "en=!live;render(true)};d.append(b);p.append(d);if(style.motion)for(let i=0;i<36;i++){const c=el(\"i\",",
  "\"confetti\");c.style.left=(i*37%100)+\"%\";c.style.background=[\"#6956dc\",\"#e7af32\",\"#45b9a1\",\"#e884a5\"]",
  "[i%4];c.style.animationDelay=(i%9)*.07+\"s\";document.body.append(c);setTimeout(()=>c.remove(),2500)}}",
  "\nfunction gasCall(method,arg){\n  return new Promise((resolve,reject)=>{\n    let settled=false;const ",
  "timer=method===\"getSurvey\"?setTimeout(()=>fail(Error(\"LOAD_TIMEOUT\")),10000):null;\n    function fini",
  "sh(callback,value){if(settled)return;settled=true;if(timer!==null)clearTimeout(timer);callback(value",
  ")}\n    function fail(error){finish(reject,error)}\n    try{const runner=google.script.run.withSuccess",
  "Handler(v=>finish(resolve,v)).withFailureHandler(fail);\n      if(method===\"getSurvey\")runner.getSurv",
  "ey(surveyAlias);else if(method===\"submitSurvey\")runner.submitSurvey(arg);else fail(Error(\"Invalid me",
  "thod\"));\n    }catch(error){fail(error)}\n  });\n}\nfunction acceptSurvey(d){\n  if(!d||!d.ok||!d.form||!",
  "Array.isArray(d.form.items)||!d.form.items.length)throw Error(\"Invalid schema\");\n  form=d.form;revis",
  "ion=d.revision;applyStyle(d.style);live=true;answers={};index=0;\n  const url=String(d.nativeUrl||\"\")",
  ";nativeUrl=/^https:\\/\\/docs\\.google\\.com\\/forms\\/(?:u\\/\\d+\\/)?d\\/(?:e\\/)?[A-Za-z0-9_-]+\\/viewform(?:",
  "[?#].*)?$/.test(url)?url:\"\";\n  $(\"notice\").hidden=true;$(\"progress\").hidden=false;$(\"syncTools\").hid",
  "den=false;\n  document.title=\"TimeForm | \"+form.title;$(\"title\").textContent=form.title;$(\"descriptio",
  "n\").textContent=form.description||\"\";render();\n}\nfunction showConnectionError(error){\n  live=false;$",
  "(\"notice\").hidden=false;$(\"notice\").textContent=error&&error.message===\"LOAD_TIMEOUT\"?\"接続に時間がかかっています",
  "。再試行してください。\":\"アンケートを読み込めませんでした。通信環境と公開設定を確認してください。\";\n  $(\"progress\").hidden=true;$(\"syncTools\").hidd",
  "en=true;\n  const p=$(\"panel\");p.setAttribute(\"aria-busy\",\"false\");p.replaceChildren(el(\"h2\",\"\",\"アンケー",
  "トに接続できません\"));\n  p.append(el(\"p\",\"hint\",\"回答はまだ送信されていません。下のボタンから再試行できます。\"));\n  const actions=el(\"div\",",
  "\"connection-actions\"),b=el(\"button\",\"sound\",\"再試行\");b.type=\"button\";b.onclick=()=>init();actions.appe",
  "nd(b);\n  if(nativeUrl){const link=el(\"a\",\"native-link\",\"Googleフォームで回答する\");link.href=nativeUrl;link.t",
  "arget=\"_blank\";link.rel=\"noopener noreferrer\";actions.append(link)}\n  p.append(actions);\n}\nasync fun",
  "ction init(){\n  if(loading||busy)return;loading=true;\n  try{\n    // GAS supplies the latest schema i",
  "n the first HTML response.\n    if(bootstrap){const initial=bootstrap;bootstrap=null;acceptSurvey(ini",
  "tial);return;}\n    const gas=typeof google!==\"undefined\"&&google.script&&google.script.run;\n    if(g",
  "as){\n      $(\"notice\").hidden=false;$(\"notice\").textContent=\"最新のアンケートを読み込んでいます…\";$(\"syncTools\").hidd",
  "en=true;$(\"progress\").hidden=true;\n      $(\"panel\").setAttribute(\"aria-busy\",\"true\");$(\"panel\").repl",
  "aceChildren(el(\"p\",\"hint\",\"Googleフォームと接続しています…\"));\n      acceptSurvey(await gasCall(\"getSurvey\"));re",
  "turn;\n    }\n    if(typeof TIMEFORM_ALIAS===\"string\"){showConnectionError(Error(\"Google API unavailab",
  "le\"));return;}\n    if(typeof FORMPALETTE_GAS_URL===\"string\"&&FORMPALETTE_GAS_URL){$(\"notice\").hidden",
  "=false;$(\"notice\").textContent=\"アンケートページを開いています…\";$(\"progress\").hidden=true;return;}\n    $(\"notice\")",
  ".textContent=\"プレビュー（Googleフォーム未接続）・回答は保存されません。\";\n    document.title=\"TimeForm | \"+form.title;$(\"titl",
  "e\").textContent=form.title;$(\"description\").textContent=form.description||\"\";render();\n  }catch(erro",
  "r){showConnectionError(error)}finally{loading=false}\n}\n$(\"reload\").onclick=()=>{if(busy)return;if(Ob",
  "ject.keys(answers).length&&!confirm(\"入力済みの回答を消去して最新の質問を読み込みますか？\"))return;init()};\ninit();\n</script><",
  "/body></html>"
].join('');

const ADMIN_HTML = [
  "<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=devi",
  "ce-width,initial-scale=1\"><title>TimeForm Studio</title><style>\n*{box-sizing:border-box}body{margin:",
  "0;background:#f1f3fa;color:#20253b;font:15px/1.65 system-ui,sans-serif}button,input,select{font:inhe",
  "rit}button{cursor:pointer;min-height:44px;border:0;border-radius:12px;padding:10px 16px;background:#",
  "6554d9;color:white;font-weight:700}button:disabled{opacity:.5;cursor:wait}button.alt{background:#e9e",
  "7f7;color:#423b80}input,select{width:100%;border:1px solid #d9deed;border-radius:12px;padding:11px;b",
  "ackground:white;color:#20253b}label{display:block;font-weight:650;margin:12px 0 4px}label.checkbox{d",
  "isplay:flex;align-items:start;gap:10px;font-weight:500}input[type=checkbox]{width:auto;min-width:18p",
  "x;margin-top:5px}a{color:#5141c1;overflow-wrap:anywhere}header{background:linear-gradient(115deg,#17",
  "1d3d,#3b327c,#6554c2);color:white;padding:26px clamp(16px,4vw,44px);display:flex;justify-content:spa",
  "ce-between;align-items:center;gap:12px}header h1{font-size:27px;margin:0;letter-spacing:-1px}header ",
  "p{margin:0;color:#dbd6ff;font-size:12px;letter-spacing:1.4px}main{max-width:1280px;margin:auto;paddi",
  "ng:24px 18px 60px}.shell{display:grid;grid-template-columns:minmax(230px,290px) minmax(0,1fr);gap:18",
  "px}.card{background:#fff;border:1px solid #e4e7f2;border-radius:20px;padding:21px;box-shadow:0 10px ",
  "32px #27325a0b;margin-bottom:18px}.card h2{font-size:20px;margin:0 0 12px}.card h3{font-size:16px;ma",
  "rgin:8px 0}.sub{color:#6e748a;font-size:13px}.row{display:flex;gap:10px;flex-wrap:wrap;align-items:c",
  "enter}.row>*{min-width:0}.list{display:grid;gap:8px}.formbtn{text-align:left;width:100%;background:#",
  "f2f1fc;color:#35314d;overflow-wrap:anywhere}.formbtn.active{background:#6554d9;color:white}.status{c",
  "olor:#9d2343;white-space:pre-wrap;min-height:24px}.tabs{display:flex;gap:8px;flex-wrap:wrap;margin:0",
  " 0 18px}.tabs button{background:#fff;color:#51566b;border:1px solid #e1e4ef}.tabs button.active{back",
  "ground:#6554d9;color:white;border-color:#6554d9}.grid{display:grid;grid-template-columns:minmax(0,1f",
  "r) minmax(0,1fr);gap:14px}.preview-wrap{background:#e5e8f2;padding:15px;border-radius:16px;overflow:",
  "auto}.device{margin:auto;background:#f7f8fc;border:6px solid #25283b;border-radius:21px;min-height:3",
  "30px;max-width:none;padding:14px;transition:width .2s}.phero{border-radius:16px;color:white;backgrou",
  "nd:linear-gradient(135deg,var(--deep),var(--accent));padding:20px;overflow-wrap:anywhere}.phero h3{f",
  "ont-size:20px;margin:8px 0}.pquestion{padding:18px;background:white;border-radius:16px;margin:14px 0",
  ";overflow-wrap:anywhere}.poption{background:var(--pale);border:1px solid var(--accent);border-radius",
  ":10px;padding:10px;margin:6px 0;color:var(--deep)}.stars{font-size:clamp(22px,4vw,38px);color:#c68a2",
  "4;letter-spacing:3px}.metric{font-size:36px;font-weight:850;color:#6554d9}.bar{height:8px;background",
  ":#e8e7f4;border-radius:5px;overflow:hidden}.bar>i{height:100%;display:block;background:#6554d9;borde",
  "r-radius:5px}.result{border-top:1px solid #e9eaf1;padding:14px 0}.result p{margin:7px 0;overflow-wra",
  "p:anywhere}canvas{width:min(100%,340px);height:auto;display:block;margin:15px auto;image-rendering:p",
  "ixelated}#login{max-width:480px;margin:45px auto}[hidden]{display:none!important}@media(max-width:76",
  "0px){.shell,.grid{grid-template-columns:1fr}header{padding:20px 16px}main{padding:14px}.card{padding",
  ":16px}}@media(prefers-reduced-motion:reduce){*{transition:none!important}}\n</style></head><body><hea",
  "der><div><h1>TimeForm <span style=\"color:#d4c8ff\">Studio</span></h1><p>DESIGN · CONNECT · UNDERSTAND",
  "</p></div><button id=\"logout\" class=\"alt\" hidden>ログアウト</button></header><main>\n<section class=\"card\"",
  " id=\"login\"><h2>管理者ログイン</h2><p class=\"sub\">Apps Scriptのスクリプトプロパティに設定した管理者キーを入力してください。回答者には公開しないでください",
  "。</p><form id=\"loginForm\"><label for=\"key\">管理者キー</label><input id=\"key\" type=\"password\" autocomplete",
  "=\"current-password\" required minlength=\"32\" maxlength=\"200\"><button style=\"margin-top:14px;width:100",
  "%\">Studioを開く</button></form><p id=\"loginStatus\" class=\"status\" role=\"alert\"></p></section>\n<section ",
  "id=\"studio\" hidden><p id=\"status\" class=\"status\" role=\"status\"></p><div class=\"shell\"><aside><sectio",
  "n class=\"card\"><h2>My Forms</h2><p class=\"sub\">登録済みフォーム</p><div id=\"forms\" class=\"list\"></div><butto",
  "n class=\"alt\" id=\"refresh\" style=\"width:100%;margin-top:12px\">最新情報を取得</button></section><section cla",
  "ss=\"card\"><h2>＋ Google Form Import</h2><form id=\"register\"><label for=\"alias\">識別名（URL用）</label><inpu",
  "t id=\"alias\" pattern=\"[a-z0-9][a-z0-9-]{0,47}\" placeholder=\"english-lesson\" required maxlength=\"48\">",
  "<label for=\"url\">Googleフォーム編集用URL</label><input id=\"url\" type=\"url\" placeholder=\"https://docs.google",
  ".com/forms/d/…/edit\" required><label class=\"checkbox\"><input id=\"consent\" type=\"checkbox\" required>匿",
  "名・一般公開のアンケートであり、TimeFormから誰でも閲覧・回答できることを確認しました。</label><button style=\"width:100%;margin-top:10px\">フォ",
  "ームを登録</button></form></section></aside>\n<div><section class=\"card\" id=\"selected\"><h2 id=\"formTitle\">",
  "フォームを選択してください</h2><p class=\"sub\" id=\"formMeta\"></p><a id=\"editLink\" target=\"_blank\" rel=\"noopener\" h",
  "idden>Googleフォームで編集</a></section><div class=\"tabs\" id=\"tabs\"><button data-tab=\"design\" class=\"active",
  "\">Theme & Sound</button><button data-tab=\"share\">Share & QR</button><button data-tab=\"analytics\">Ana",
  "lytics</button></div>\n<section class=\"card\" id=\"design\"><h2>Theme Studio</h2><div class=\"grid\"><div>",
  "<label for=\"theme\">デザインテーマ</label><select id=\"theme\"><option value=\"premium\">Premium · 紫</option><op",
  "tion value=\"ocean\">Ocean · 青</option><option value=\"forest\">Forest · 緑</option><option value=\"sunset",
  "\">Sunset · ローズ</option><option value=\"midnight\">Midnight · ネイビー</option></select><label for=\"sound\">",
  "効果音</label><select id=\"sound\"><option value=\"soft\">Soft</option><option value=\"bell\">Bell</option><o",
  "ption value=\"off\">なし</option></select><label class=\"checkbox\"><input type=\"checkbox\" id=\"motion\" che",
  "cked>画面遷移・完了アニメーション</label><div class=\"row\"><button class=\"alt\" id=\"play\">効果音を試聴</button><button id=",
  "\"save\">設定を保存</button></div><p class=\"sub\">効果音は回答者自身がONにしてから再生します。端末の動きの軽減設定も尊重します。</p></div><div><la",
  "bel for=\"device\">Live Preview（デザイン確認）</label><select id=\"device\"><option value=\"360\">スマートフォン</option",
  "><option value=\"768\">タブレット</option><option value=\"1000\">PC</option></select><label for=\"question\">プレ",
  "ビューする質問</label><select id=\"question\"></select><div class=\"preview-wrap\" style=\"margin-top:10px\"><div",
  " class=\"device\" id=\"deviceBox\"><div class=\"phero\"><small>TIMEFORM · INTERACTIVE SURVEY</small><h3 id",
  "=\"previewTitle\">Sample Survey</h3></div><div class=\"pquestion\"><small>QUESTION PREVIEW</small><h3 id",
  "=\"previewQuestion\"></h3><div id=\"previewAnswers\"></div><div class=\"poption\" style=\"background:var(--",
  "accent);color:white;text-align:center\">次へ →</div></div></div></div><p class=\"sub\">デザイン確認用プレビューです。回答は",
  "送信されません。</p></div></div></section>\n<section class=\"card\" id=\"share\" hidden><h2>Share & QR</h2><p cla",
  "ss=\"sub\">参加者に配布する公開URL</p><input id=\"shareUrl\" readonly><div class=\"row\" style=\"margin-top:12px\"><bu",
  "tton id=\"copy\">URLをコピー</button><a id=\"open\" target=\"_blank\" rel=\"noopener\">回答画面を開く</a></div><canvas ",
  "id=\"qr\" aria-label=\"回答ページのQRコード\"></canvas><button id=\"qrSave\" class=\"alt\">QRコードをPNG保存</button><p cla",
  "ss=\"sub\">QRコードは端末内で生成します。公開前にカメラで読み取って確認してください。</p></section>\n<section class=\"card\" id=\"analytics\" h",
  "idden><h2>Analytics</h2><button id=\"loadStats\">集計を更新</button><p class=\"sub\">直近30日・最新最大500回答の集計。自由記述の",
  "原文は管理画面に表示しません。</p><div id=\"stats\"></div></section>\n</div></div></section></main><script>\nconst THEM",
  "ES={\"premium\":{\"label\":\"Premium\",\"a\":\"#6454d9\",\"b\":\"#393076\",\"bg\":\"#edf1f9\",\"light\":\"#efecff\"},\"ocea",
  "n\":{\"label\":\"Ocean\",\"a\":\"#126e9d\",\"b\":\"#16486c\",\"bg\":\"#e6f5fc\",\"light\":\"#e1f3fb\"},\"forest\":{\"label\":",
  "\"Forest\",\"a\":\"#24734f\",\"b\":\"#164333\",\"bg\":\"#e8f4ec\",\"light\":\"#e1f2e6\"},\"sunset\":{\"label\":\"Sunset\",\"a",
  "\":\"#a54d68\",\"b\":\"#743d61\",\"bg\":\"#fff1ed\",\"light\":\"#fae9ee\"},\"midnight\":{\"label\":\"Midnight\",\"a\":\"#536",
  "38c\",\"b\":\"#1d2948\",\"bg\":\"#e8ecf5\",\"light\":\"#e9edf8\"}};\nfunction qrMatrix(text){\n const bytes=Array.f",
  "rom(new TextEncoder().encode(text));if(bytes.length>106)throw Error(\"QR URLが長すぎます\");\n const bits=[];",
  "function put(v,n){for(let i=n-1;i>=0;i--)bits.push((v>>i)&1)}\n put(4,4);put(bytes.length,8);bytes.fo",
  "rEach(v=>put(v,8));put(0,Math.min(4,864-bits.length));while(bits.length%8)bits.push(0);const data=[]",
  ";for(let i=0;i<bits.length;i+=8)data.push(bits.slice(i,i+8).reduce((a,b)=>a*2+b,0));for(let i=0;data",
  ".length<108;i++)data.push(i%2?17:236);\n function mul(a,b){let r=0;while(b){if(b&1)r^=a;b>>=1;a<<=1;i",
  "f(a&256)a^=285}return r}\n let gen=[1],power=1;for(let k=0;k<26;k++){const next=Array(gen.length+1).f",
  "ill(0);gen.forEach((v,i)=>{next[i]^=v;next[i+1]^=mul(v,power)});gen=next;power=mul(power,2)}\n const ",
  "rem=data.concat(Array(26).fill(0));for(let i=0;i<data.length;i++){const f=rem[i];if(f)gen.forEach((v",
  ",j)=>rem[i+j]^=mul(v,f))}const code=data.concat(rem.slice(108));\n const N=37,m=Array.from({length:N}",
  ",()=>Array(N).fill(null));function set(x,y,v){if(x>=0&&y>=0&&x<N&&y<N)m[y][x]=v?1:0}\n function finde",
  "r(cx,cy){for(let y=-4;y<=4;y++)for(let x=-4;x<=4;x++){const d=Math.max(Math.abs(x),Math.abs(y));set(",
  "cx+x,cy+y,d!==2&&d!==4)}}\n finder(3,3);finder(N-4,3);finder(3,N-4);\n for(let i=8;i<N-8;i++){set(i,6,",
  "i%2===0);set(6,i,i%2===0)}\n for(let y=-2;y<=2;y++)for(let x=-2;x<=2;x++)set(30+x,30+y,Math.max(Math.",
  "abs(x),Math.abs(y))!==1);\n const f=0x77c4,bit=i=>(f>>i)&1;\n for(let i=0;i<=5;i++)set(8,i,bit(i));set",
  "(8,7,bit(6));set(8,8,bit(7));set(7,8,bit(8));for(let i=9;i<15;i++)set(14-i,8,bit(i));\n for(let i=0;i",
  "<8;i++)set(N-1-i,8,bit(i));for(let i=8;i<15;i++)set(8,N-15+i,bit(i));set(8,N-8,1);\n let k=0,up=true;",
  "for(let right=N-1;right>=1;right-=2){if(right===6)right--;for(let v=0;v<N;v++){const y=up?N-1-v:v;fo",
  "r(let j=0;j<2;j++){const x=right-j;if(m[y][x]!==null)continue;const raw=k<code.length*8?((code[k>>3]",
  ">>(7-(k&7)))&1):0;k++;set(x,y,raw^((x+y)%2===0?1:0))}}up=!up}\n if(k!==1079)throw Error(\"QR matrix er",
  "ror \"+k);return m;\n}\nfunction drawQR(text,canvas){const m=qrMatrix(text),scale=8;canvas.width=canvas",
  ".height=(m.length+8)*scale;const c=canvas.getContext(\"2d\");c.fillStyle=\"#fff\";c.fillRect(0,0,canvas.",
  "width,canvas.height);c.fillStyle=\"#111\";m.forEach((row,y)=>row.forEach((v,x)=>{if(v)c.fillRect((x+4)",
  "*scale,(y+4)*scale,scale,scale)}));}\n\nconst $=id=>document.getElementById(id);let key=\"\",current=nul",
  "l,forms=[],working=false,tab=\"design\",audio;\nfunction rpc(name,...args){return new Promise((resolve,",
  "reject)=>{const r=google.script.run.withSuccessHandler(resolve).withFailureHandler(reject);if(name==",
  "=\"adminList\")r.adminList(...args);else if(name===\"adminRegister\")r.adminRegister(...args);else if(na",
  "me===\"adminDetail\")r.adminDetail(...args);else if(name===\"adminSaveStyle\")r.adminSaveStyle(...args);",
  "else if(name===\"adminStats\")r.adminStats(...args);else reject(Error(\"Invalid action\"))})}\nfunction e",
  "l(tag,text,cls){const e=document.createElement(tag);if(text!==undefined)e.textContent=text;if(cls)e.",
  "className=cls;return e}\nfunction report(err){$(\"status\").textContent=err&&err.message?err.message:St",
  "ring(err)}\nasync function run(fn){if(working)return;working=true;$(\"status\").textContent=\"\";$(\"studi",
  "o\").setAttribute(\"aria-busy\",\"true\");try{await fn()}catch(e){report(e)}finally{working=false;$(\"stud",
  "io\").removeAttribute(\"aria-busy\")}}\nfunction style(){return {theme:$(\"theme\").value,sound:$(\"sound\")",
  ".value,motion:$(\"motion\").checked}}\nfunction list(){const box=$(\"forms\");box.replaceChildren();forms",
  ".forEach(f=>{const b=el(\"button\",f.title+\" · \"+f.questions+\"問\",\"formbtn\"+(current&&current.alias===f",
  ".alias?\" active\":\"\"));b.onclick=()=>run(()=>selectForm(f.alias));box.append(b)});}\nasync function re",
  "fresh(preferred){forms=await rpc(\"adminList\",key);list();if(forms.length){const chosen=forms.find(f=",
  ">f.alias===preferred)||forms[0];await selectForm(chosen.alias)}else{current=null;$(\"formTitle\").text",
  "Content=\"フォームを登録してください\";$(\"tabs\").hidden=true;$(\"design\").hidden=true;$(\"share\").hidden=true;$(\"anal",
  "ytics\").hidden=true}}\nasync function selectForm(alias){current=null;const d=await rpc(\"adminDetail\",",
  "key,alias);current=d;list();$(\"formTitle\").textContent=d.form.title;$(\"formMeta\").textContent=d.form",
  ".items.length+\"問 · \"+(d.alias||\"体験会・既定フォーム\");$(\"editLink\").href=d.editUrl;$(\"editLink\").hidden=false",
  ";$(\"theme\").value=d.style.theme;$(\"sound\").value=d.style.sound;$(\"motion\").checked=d.style.motion;$(",
  "\"question\").replaceChildren();d.form.items.forEach((q,i)=>{const o=el(\"option\",(i+1)+\". \"+q.title);o",
  ".value=String(i);$(\"question\").append(o)});$(\"shareUrl\").value=d.url;$(\"open\").href=d.url;drawQR(d.u",
  "rl,$(\"qr\"));$(\"stats\").replaceChildren();$(\"tabs\").hidden=false;switchTab(tab);preview()}\nfunction p",
  "review(){if(!current)return;const t=THEMES[$(\"theme\").value]||THEMES.premium,box=$(\"deviceBox\");box.",
  "style.width=$(\"device\").value+\"px\";box.style.setProperty(\"--accent\",t.a);box.style.setProperty(\"--de",
  "ep\",t.b);box.style.setProperty(\"--pale\",t.light);$(\"previewTitle\").textContent=current.form.title;co",
  "nst q=current.form.items[Number($(\"question\").value)]||current.form.items[0];$(\"previewQuestion\").te",
  "xtContent=q.title;const b=$(\"previewAnswers\");b.replaceChildren();if(q.options)q.options.slice(0,8).",
  "forEach(x=>b.append(el(\"div\",\"○  \"+x,\"poption\")));else if(q.type===\"rating\"||q.type===\"scale\")b.appe",
  "nd(el(\"div\",q.min===1&&q.max===5?\"★★★★★\":Array.from({length:q.max-q.min+1},(_,i)=>i+q.min).join(\"  \"",
  "),\"stars\"));else b.append(el(\"div\",\"ここに入力してください…\",\"poption\"))}\nfunction switchTab(name){tab=name;[\"d",
  "esign\",\"share\",\"analytics\"].forEach(x=>$(x).hidden=x!==name||!current);document.querySelectorAll(\"[d",
  "ata-tab]\").forEach(b=>b.classList.toggle(\"active\",b.dataset.tab===name))}\n$(\"loginForm\").onsubmit=as",
  "ync e=>{e.preventDefault();if(working)return;working=true;const candidate=$(\"key\").value;$(\"loginSta",
  "tus\").textContent=\"認証中…\";try{forms=await rpc(\"adminList\",candidate);key=candidate;$(\"key\").value=\"\";",
  "$(\"login\").hidden=true;$(\"studio\").hidden=false;$(\"logout\").hidden=false;list();if(forms.length){try",
  "{await selectForm(forms[0].alias)}catch(e){report(e)}}else{$(\"tabs\").hidden=true;$(\"design\").hidden=",
  "true}}catch(e){$(\"loginStatus\").textContent=\"認証できませんでした。管理者キーを確認してください。\"}finally{working=false}};\n$(",
  "\"logout\").onclick=()=>{if(working)return;key=\"\";current=null;forms=[];$(\"forms\").replaceChildren();$",
  "(\"stats\").replaceChildren();$(\"studio\").hidden=true;$(\"logout\").hidden=true;$(\"login\").hidden=false;",
  "$(\"loginStatus\").textContent=\"\"};\n$(\"refresh\").onclick=()=>run(()=>refresh(current&&current.alias));",
  "\n$(\"register\").onsubmit=e=>{e.preventDefault();run(async()=>{const r=await rpc(\"adminRegister\",key,{",
  "alias:$(\"alias\").value.trim(),url:$(\"url\").value.trim(),confirm:$(\"consent\").checked,style:{theme:\"p",
  "remium\",sound:\"soft\",motion:true}});e.target.reset();await refresh(r.alias);$(\"status\").textContent=",
  "\"登録しました。共有URLを利用できます。\";})};\n$(\"save\").onclick=()=>run(async()=>{if(!current)throw Error(\"フォームを選択してくだ",
  "さい\");await rpc(\"adminSaveStyle\",key,current.alias,style());$(\"status\").textContent=\"保存しました。次回の回答画面読み",
  "込み時に反映されます。\"});\n[\"theme\",\"device\",\"question\"].forEach(id=>$(id).onchange=preview);\ndocument.querySel",
  "ectorAll(\"[data-tab]\").forEach(b=>b.onclick=()=>switchTab(b.dataset.tab));\n$(\"play\").onclick=()=>{if",
  "($(\"sound\").value===\"off\")return;try{audio=audio||new (window.AudioContext||window.webkitAudioContex",
  "t)();audio.resume().catch(()=>{});const o=audio.createOscillator(),g=audio.createGain(),t=audio.curr",
  "entTime;o.frequency.value=$(\"sound\").value===\"bell\"?784:540;g.gain.setValueAtTime(.001,t);g.gain.exp",
  "onentialRampToValueAtTime(.08,t+.02);g.gain.exponentialRampToValueAtTime(.001,t+.2);o.connect(g).con",
  "nect(audio.destination);o.start(t);o.stop(t+.22)}catch(e){report(e)}};\n$(\"copy\").onclick=async()=>{t",
  "ry{await navigator.clipboard.writeText($(\"shareUrl\").value);$(\"status\").textContent=\"コピーしました。\"}catch",
  "(e){$(\"shareUrl\").focus();$(\"shareUrl\").select();$(\"status\").textContent=\"選択されたURLをコピーしてください。\"}};\n$(",
  "\"qrSave\").onclick=()=>{const a=el(\"a\");a.href=$(\"qr\").toDataURL(\"image/png\");a.download=\"timeform-\"+",
  "(current?.alias||\"workshop\")+\".png\";a.click()};\n$(\"loadStats\").onclick=()=>run(async()=>{if(!current",
  ")return;const d=await rpc(\"adminStats\",key,current.alias),box=$(\"stats\");box.replaceChildren(el(\"div",
  "\",String(d.total),\"metric\"),el(\"p\",\"直近\"+d.days+\"日の回答数 · 集計対象 \"+d.sample+\"件\",\"sub\"));d.questions.forE",
  "ach(q=>{const section=el(\"div\",undefined,\"result\");section.append(el(\"h3\",q.title),el(\"p\",\"回答 \"+q.n+",
  "\"件\"+(q.average===null?\"\":\" · 平均 \"+q.average.toFixed(2)),\"sub\"));q.counts.forEach(c=>{const bar=el(\"d",
  "iv\",undefined,\"bar\"),fill=el(\"i\");fill.style.width=(q.n?Math.min(100,c.count/q.n*100):0)+\"%\";bar.app",
  "end(fill);section.append(el(\"p\",c.label+\" · \"+c.count+\"件\"),bar)});box.append(section)})});\n</script>",
  "</body></html>"
].join('');
