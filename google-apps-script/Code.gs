/**
 * FormPalette Google Forms bridge. Run setupWorkshop once in Apps Script.
 * Script properties: FORM_ID, BRIDGE_SECRET. Never commit the secret.
 */
function setupWorkshop() {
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
  const sheet=SpreadsheetApp.create('TimePalette 体験会アンケート 回答');
  f.setDestination(FormApp.DestinationType.SPREADSHEET,sheet.getId());
  p.setProperties({FORM_ID:f.getId(),BRIDGE_SECRET:Utilities.getUuid()+Utilities.getUuid()});
  console.log('編集用フォーム: '+f.getEditUrl());console.log('回答一覧: '+sheet.getUrl());console.log('Script properties に BRIDGE_SECRET が作成されました。');
}
const WORKSHOP_MODES=["World Journey","World Shuffle","World Quiz Battle","World Adventure"];
const WORKSHOP_SELECTOR="体験したモードを選んでください（複数選択可）。";
function json(data){return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);}
function configuredForm(){
  const id=PropertiesService.getScriptProperties().getProperty('FORM_ID');
  if(!id)throw new Error('FORM_ID is missing');
  const f=FormApp.openById(id);
  if(f.collectsEmail()||f.hasLimitOneResponsePerUser()||f.isQuiz()||f.requiresLogin())throw new Error('Only anonymous, unrestricted non-quiz forms are supported.');
  if(!f.isAcceptingResponses())throw new Error('Form is closed.');
  return f;
}
function describe(item){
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
  const mode=WORKSHOP_MODES.find(m=>q.title.startsWith('['+m+'] '));
  if(mode){q.mode=mode;if(type==='rating'||type==='scale')q.required=true;}
  return {q:q,item:x};
}
function doPost(e){
  try{
    const body=JSON.parse(e.postData.contents),secret=PropertiesService.getScriptProperties().getProperty('BRIDGE_SECRET');
    if(!secret||body.secret!==secret)return json({ok:false,error:'Unauthorized'});
    const f=configuredForm(),items=f.getItems().map(describe);
    if(body.action==='schema')return json({ok:true,form:{title:f.getTitle(),description:f.getDescription(),items:items.map(x=>x.q)}});
    if(body.action!=='submit'||!body.answers||typeof body.answers!=='object'||Array.isArray(body.answers))return json({ok:false,error:'Invalid request'});
    const a=body.answers,ids=items.map(x=>x.q.id);
    if(Object.keys(a).some(k=>!ids.includes(k)))return json({ok:false,error:'Unknown answer'});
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
    const saved=response.submit();
    return json({ok:true,receipt:saved.getId()});
  }catch(err){console.error(String(err));return json({ok:false,error:'Form unavailable or invalid response'});}
}
