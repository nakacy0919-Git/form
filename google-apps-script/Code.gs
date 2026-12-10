/**
 * FormPalette Google Forms bridge. Run setupWorkshop once in Apps Script.
 * Script properties: FORM_ID, BRIDGE_SECRET. Never commit the secret.
 */
function setupWorkshop() {
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('FORM_ID')) throw new Error('A form is already configured. Use showSettings instead.');
  const f=FormApp.create('TimePalette 体験会アンケート');
  f.setDescription('2026年12月12日 ｜ 皆さまのご意見を今後の改善に活かします。').setCollectEmail(false).setLimitOneResponsePerUser(false).setConfirmationMessage('ご協力ありがとうございました。');
  const rating=t=>f.addScaleItem().setTitle(t).setBounds(1,5).setLabels('低い','高い').setRequired(true);
  rating('TimePalette の体験全体はいかがでしたか？');
  rating('画面の見やすさ・操作のしやすさはいかがでしたか？');
  f.addCheckboxItem().setTitle('体験した機能を教えてください。').setChoiceValues(['World Journey','World Shuffle','World Quiz Battle','その他']).setRequired(true);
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
    let response=f.createResponse();
    items.forEach(({q,item})=>{
      const v=a[q.id],empty=v===undefined||v===null||(typeof v==='string'&&!v.trim())||(Array.isArray(v)&&!v.length);
      if(empty){if(q.required)throw new Error('Required answer missing');return;}
      if(q.type==='rating'||q.type==='scale'){if(!Number.isInteger(v)||v<q.min||v>q.max)throw new Error('Invalid rating');}
      else if(q.type==='checkbox'){if(!Array.isArray(v)||new Set(v).size!==v.length||v.some(s=>!q.options.includes(s)))throw new Error('Invalid options');}
      else if(q.options){if(typeof v!=='string'||!q.options.includes(v))throw new Error('Invalid option');}
      else if(typeof v!=='string'||v.length>3000)throw new Error('Invalid text');
      response=response.withItemResponse(item.createResponse(v));
    });
    const saved=response.submit();
    return json({ok:true,receipt:saved.getId()});
  }catch(err){console.error(String(err));return json({ok:false,error:'Form unavailable or invalid response'});}
}
