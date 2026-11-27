// Crônicas da Bruma — armazenamento de recordes sem cadastro.
// Execute setup() uma vez ou deixe a primeira requisição criar a planilha.
// Implante como Aplicativo da Web: executar como você, acesso Qualquer pessoa.
// Não compartilhe a planilha: somente o serviço devolve os recordes do grupo.
const TAB = 'Recordes';
const HEADERS = ['Grupo','ID do jogador','Apelido','Sobrevivência (s)','Abates','Nível','Chefes','Atualizado em'];
const MAX_ROWS = 3000;
function getSheet_() {
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('BRUMA_SHEET_ID');
  if(!id){
    const ss=SpreadsheetApp.create('Crônicas da Bruma — Salão da Glória');
    const sh=ss.getSheets()[0];
    sh.setName(TAB);
    sh.getRange(1,1,1,HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#24382e').setFontColor('#f5e4bf');
    sh.setFrozenRows(1); sh.getRange('A:C').setNumberFormat('@');
    sh.setColumnWidths(1,HEADERS.length,150);
    props.setProperty('BRUMA_SHEET_ID',ss.getId());
    return sh;
  }
  return SpreadsheetApp.openById(id).getSheetByName(TAB);
}
function locked_(fn){const lock=LockService.getScriptLock();lock.waitLock(12000);try{return fn()}finally{lock.releaseLock()}}
function setup(){return locked_(()=>{const sh=getSheet_(); Logger.log(sh.getParent().getUrl());return sh.getParent().getUrl()})}
function json_(v){return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON)}
function group_(v){const x=String(v||'').trim().toUpperCase();if(!/^[A-Z0-9]{6,16}$/.test(x))throw Error('Código do grupo inválido');return x}
function id_(v){const x=String(v||'');if(!/^[a-f0-9-]{20,64}$/i.test(x))throw Error('Identificador inválido');return x}
function nick_(v){const x=String(v||'').trim();if(!/^[\p{L}\p{N}][\p{L}\p{N} _.-]{0,23}$/u.test(x))throw Error('Apelido inválido');return x}
function int_(v,min,max){if(typeof v!=='number'||!Number.isSafeInteger(v)||v<min||v>max)throw Error('Recorde inválido');return v}
function rows_(sh){let n=sh.getLastRow()-1;return n>0?sh.getRange(2,1,n,8).getValues():[]}
function doGet(e){
  try{
    if(e&&e.parameter&&e.parameter.action==='health')return json_({ok:true,version:1});
    const group=group_(e&&e.parameter&&e.parameter.group);
    const rows=locked_(()=>rows_(getSheet_())).filter(r=>r[0]===group);
    const key={time:3,kills:4,level:5,bosses:6}[e.parameter.sort]||3;
    rows.sort((a,b)=>Number(b[key])-Number(a[key])||Number(b[3])-Number(a[3])||Number(b[4])-Number(a[4]));
    return json_({ok:true,records:rows.slice(0,100).map(r=>({name:String(r[2]),time:Number(r[3]),kills:Number(r[4]),level:Number(r[5]),bosses:Number(r[6])}))});
  }catch(err){return json_({ok:false,error:'Não foi possível consultar. Verifique o código e tente novamente.'})}
}
function doPost(e){
  try{
    const body=e&&e.postData&&e.postData.contents;
    if(typeof body!=='string'||body.length>2500)throw Error('Pedido inválido');
    const d=JSON.parse(body),group=group_(d.group),id=id_(d.id),name=nick_(d.name);
    const t=int_(d.time,1,604800),k=int_(d.kills,0,50000000),l=int_(d.level,1,100000),b=int_(d.bosses,0,100000);
    const row=locked_(()=>{
      const sh=getSheet_(),rows=rows_(sh),i=rows.findIndex(r=>r[0]===group&&r[1]===id);
      if(i<0&&rows.length>=MAX_ROWS)throw Error('Limite de jogadores atingido');
      const old=i<0?[]:rows[i],v=[group,id,name,Math.max(t,Number(old[3])||0),Math.max(k,Number(old[4])||0),Math.max(l,Number(old[5])||0),Math.max(b,Number(old[6])||0),new Date()];
      sh.getRange(i<0?rows.length+2:i+2,1,1,8).setValues([v]);
      SpreadsheetApp.flush();
      return v;
    });
    return json_({ok:true,time:row[3],kills:row[4],level:row[5],bosses:row[6]});
  }catch(err){return json_({ok:false,error:'Recorde não aceito. Confira o perfil e tente novamente.'})}
}
