// E-commerce Finance Automation — Google Apps Script V8. No paid services.
const META = ['Categoria','Origem','Situação','Impacto caixa','ID lançamento','Precisão','Criado em'];
const PEOPLE = ['Empresa','Sócio A','Sócio B','Sócio C','Não informado'];
const CATEGORIES = ['Mercadorias','Embalagens','Publicidade','Frete','Softwares','Equipamentos','Impostos','Mentoria','Outros'];
const MARKETS = ['Shopee','TikTok Shop','Outros'];
function context_() {
  const p = PropertiesService.getScriptProperties();
  const email = Session.getActiveUser().getEmail().trim().toLowerCase();
  const allowed = (p.getProperty('ALLOWED_EMAILS') || '').split(',').map(x=>x.trim().toLowerCase()).filter(Boolean);
  if (!email || !allowed.includes(email)) throw new Error('Acesso não autorizado. Use uma conta Google autorizada.');
  const id = p.getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Configure SPREADSHEET_ID nas propriedades do script.');
  return SpreadsheetApp.openById(id);
}
function doGet() {
  try { context_(); return HtmlService.createHtmlOutputFromFile('Index').setTitle('E-commerce | Financeiro').addMetaTag('viewport','width=device-width, initial-scale=1'); }
  catch (_) { return HtmlService.createHtmlOutput('Acesso não autorizado ou configuração incompleta.'); }
}
function validate_(p) {
  if (!p || !['gasto','saque'].includes(p.type)) throw new Error('Tipo inválido.');
  if (typeof p.date !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(p.date)) throw new Error('Data inválida.');
  const ms=Date.parse(p.date+'T00:00:00Z');
  if(!Number.isFinite(ms)||new Date(ms).toISOString().slice(0,10)!==p.date||p.date<'2026-01-01'||p.date>'2100-12-31') throw new Error('Data inválida.');
  if(!Number.isSafeInteger(p.cents)||p.cents<=0||p.cents>10000000000) throw new Error('Valor inválido.');
  if(!PEOPLE.includes(p.person)) throw new Error('Responsável inválido.');
  if(typeof p.id!=='string'||!/^M-[a-zA-Z0-9-]{12,100}$/.test(p.id)) throw new Error('Identificador inválido.');
  if(p.type==='gasto') {
    if(typeof p.description!=='string'||!p.description.trim()||p.description.length>250||/^[\s]*[=+@-]/.test(p.description)) throw new Error('Descrição inválida.');
    if(!CATEGORIES.includes(p.category)||!['Sim','Não'].includes(p.cash)||!['Pago','Pendente'].includes(p.status)) throw new Error('Confira categoria, situação e impacto no caixa.');
  } else if(!MARKETS.includes(p.market)||!['Confirmado','Pendente'].includes(p.status)) throw new Error('Confira marketplace e situação.');
  return ms/86400000+25569;
}
function sheet_(ss,type) {
  const sh=ss.getSheetByName(type==='gasto'?'Gastos':'Saques');
  if(!sh) throw new Error('Aba não encontrada. Nenhuma alteração realizada.');
  const h=sh.getRange(1,1,1,5).getDisplayValues()[0];
  if(h[0]!=='Data'||h[2]!=='Valor (R$)'||h[3]!== (type==='gasto'?'Pago por':'Recebido por')||h[4]!=='Mês') throw new Error('Estrutura da planilha diferente da esperada. Confira as colunas A:E.');
  return sh;
}
function inspect_(sh, forWrite=true) {
  const n=Math.max(1,sh.getLastRow());
  const width=Math.min(20,sh.getMaxColumns());
  const vals=sh.getRange(1,1,n,width).getValues();
  const headers=META.map((_,i)=>vals[0][13+i]||'');
  const ready=headers.every((x,i)=>x===META[i]);
  const forms=forWrite||!ready?sh.getRange(1,1,n,width).getFormulas():null;
  const blank=!ready&&headers.every(x=>x==='')&&vals.every((r,j)=>r.slice(13).every(x=>x==='')&&forms[j].slice(13).every(x=>x===''));
  if(!ready&&!blank) throw new Error('Colunas N:T ocupadas por outra estrutura. Nenhuma alteração realizada.');
  return {vals,forms,ready};
}
function dateStr_(v,tz) {
  if (v instanceof Date && Number.isFinite(v.getTime())) {
    const zone = String(tz || 'GMT').trim() || 'GMT';
    // UTC-based spreadsheet dates must not shift across calendar days.
    if (['Etc/GMT','Etc/UTC','GMT','UTC'].includes(zone)) {
      return v.toISOString().slice(0,10);
    }
    return Utilities.formatDate(v, zone, 'yyyy-MM-dd');
  }
  if (typeof v === 'number' && Number.isFinite(v)) {
    return new Date((v-25569)*86400000).toISOString().slice(0,10);
  }
  return '';
}
function collect_(ss,type){
  const sh=sheet_(ss,type);const {vals}=inspect_(sh,false); const tz=ss.getSpreadsheetTimeZone();
  return vals.slice(1).flatMap((r,i)=>{
    const date=dateStr_(r[0],tz); if(!date||typeof r[2]!=='number'||!Number.isFinite(r[2])||r[2]<=0)return [];
    // Monthly aggregates live exclusively in Faturamento!D:F. All Saques rows are individual.
    const label=String(r[1]||'').trim();
    const sheetMarket=label.replace(/^Saque - /,'');
    const individualSheet=type==='saque'&&!r[14];
    return [{type,date,description:label||(type==='saque'?'Saque':'Gasto sem descrição'),cents:Math.round(r[2]*100),person:String(r[3]||'Não informado'),category:String(r[13]||(individualSheet?(MARKETS.includes(sheetMarket)?sheetMarket:'A classificar'):'A classificar')),origin:String(r[14]||(individualSheet?'Planilha':'Histórico')),status:String(r[15]||(individualSheet?'Confirmado':type==='gasto'?'Histórico a conferir':'Histórico consolidado')),cash:String(r[16]||(individualSheet?'Sim':'A conferir')),precision:String(r[18]||(individualSheet?'Individual':type==='saque'?'Mensal consolidado':'Data registrada')),id:String(r[17]||'LEG-'+type+'-'+(i+2))}];
  });
}
// Read archived monthly balances exactly once, separately from individual withdrawals.
function collectHistoricalWithdrawals_(ss){
  const sh=ss.getSheetByName('Faturamento');
  if(!sh) throw new Error('Aba Faturamento não encontrada.');
  const headers=sh.getRange(1,4,1,3).getDisplayValues()[0];
  if(headers.join('|')!=='Data histórica|Descrição histórica|Total histórico (R$)') throw new Error('Base histórica de faturamento não encontrada.');
  const tz=ss.getSpreadsheetTimeZone();
  const n=Math.max(0,sh.getLastRow()-1);
  if(!n)return [];
  return sh.getRange(2,4,n,3).getValues().flatMap((r,i)=>{
    if(r.every(v=>v===''||v===null))return [];
    const date=dateStr_(r[0],tz);
    if(!date||typeof r[2]!=='number'||!Number.isFinite(r[2])||r[2]<=0)throw new Error('Registro histórico inválido na linha '+(i+2)+' de Faturamento.');
    return [{type:'saque',date,description:String(r[1]||'Saque')+' — histórico mensal',cents:Math.round(r[2]*100),person:'Não informado',category:'A classificar',origin:'Histórico',status:'Histórico consolidado',cash:'A conferir',precision:'Mensal consolidado',id:'HIST-SAQ-'+(i+2)}];
  });
}
function getFinance(){const ss=context_();return [...collect_(ss,'gasto'),...collect_(ss,'saque'),...collectHistoricalWithdrawals_(ss)].sort((a,b)=>b.date.localeCompare(a.date));}
function saveEntry(p){
  const ss=context_(); const serial=validate_(p);const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const sh=sheet_(ss,p.type);const {vals,forms,ready}=inspect_(sh);
    const duplicate=vals.find(r=>r[17]===p.id);
    if(duplicate){
      const same=dateStr_(duplicate[0],ss.getSpreadsheetTimeZone())===p.date &&
        duplicate[1]===(p.type==='gasto'?p.description.trim():p.market) &&
        Math.round(Number(duplicate[2])*100)===p.cents && duplicate[3]===p.person &&
        duplicate[13]===(p.type==='gasto'?p.category:p.market) && duplicate[15]===p.status &&
        duplicate[16]===(p.type==='gasto'?p.cash:'Sim');
      if(!same)throw new Error('Este identificador já foi gravado com outros valores. Confira o histórico antes de realizar novo lançamento.');
      return {duplicate:true};
    }
    // Do not overwrite existing side summaries, formulas, or historical rows.
    let last=1;
    vals.forEach((r,i)=>{if(r.some((v,j)=>j!==4&&(v!==''&&v!==null||!!forms[i][j])))last=i+1;});
    const row=last+1;
    if(sh.getMaxColumns()<20)sh.insertColumnsAfter(sh.getMaxColumns(),20-sh.getMaxColumns());
    if(sh.getMaxRows()<row)sh.insertRowsAfter(sh.getMaxRows(),row-sh.getMaxRows());
    if(!ready)sh.getRange(1,14,1,7).setValues([META]);
    const data=Array(20).fill('');
    data[0]=serial;data[1]=p.type==='gasto'?p.description.trim():p.market;data[2]=p.cents/100;data[3]=p.person;
    const exemplar=forms.slice(1).map(r=>r[4]).find(f=>f&&f.includes('TEXT('));
    const sep=exemplar&&exemplar.includes(';')?';':',';
    data[4]=`=IF(A${row}=""${sep}""${sep}TEXT(A${row}${sep}"yyyy-mm"))`;
    data[13]=p.type==='gasto'?p.category:p.market;data[14]='Manual';data[15]=p.status;data[16]=p.type==='gasto'?p.cash:'Sim';data[17]=p.id;data[18]='Individual';data[19]=new Date().toISOString();
    sh.getRange(row,1).setNumberFormat('dd/mm/yyyy');sh.getRange(row,3).setNumberFormat('"R$" #,##0.00');
    sh.getRange(row,1,1,20).setValues([data]);SpreadsheetApp.flush();return {duplicate:false};
  } finally {lock.releaseLock();}
}
// Pure function used by tests; historical data is explicitly provisional.
function summarize_(rows,month){
  return rows.filter(r=>!month||r.date.slice(0,7)===month).reduce((s,r)=>{
    if(r.status==='Pendente'||r.status==='Cancelado')return s;
    if(r.type==='saque')s.income+=r.cents;
    else if(r.cash!=='Não'){s.expense+=r.cents;if(r.status!=='Pago'||r.cash!=='Sim')s.review+=r.cents;}
    s.balance=s.income-s.expense;return s;
  },{income:0,expense:0,review:0,balance:0});
}

// Only individual manual entries with stable IDs can be edited or deleted.
function manualRow_(ss,type,id,expected){
  if(!['gasto','saque'].includes(type)||typeof id!=='string'||!/^M-[a-zA-Z0-9-]{12,100}$/.test(id))throw new Error('Registro histórico não pode ser alterado por aqui.');
  const sh=sheet_(ss,type),{vals,forms,ready}=inspect_(sh);
  const matches=vals.map((r,i)=>r[17]===id?i:-1).filter(i=>i>=1);
  if(!ready||matches.length!==1)throw new Error('Registro não encontrado ou identificador duplicado. Atualize o histórico.');
  const i=matches[0],r=vals[i];
  if(r[14]!=='Manual'||r[18]!=='Individual')throw new Error('Somente lançamentos manuais individuais podem ser alterados.');
  const current={date:dateStr_(r[0],ss.getSpreadsheetTimeZone()),description:String(r[1]||''),cents:Math.round(r[2]*100),person:String(r[3]||'Não informado'),category:String(r[13]||''),status:String(r[15]||''),cash:String(r[16]||'')};
  if(!expected||Object.keys(current).some(k=>current[k]!==expected[k]))throw new Error('O lançamento mudou desde a última leitura. Atualize o histórico.');
  if(forms[i].slice(0,4).some(Boolean)||forms[i].slice(13,20).some(Boolean))throw new Error('Registro contém fórmulas inesperadas. Nenhuma alteração realizada.');
  return {sh,row:i+1,current};
}
function editEntry(p,expected){
  const ss=context_();const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const {sh,row,current}=manualRow_(ss,p.type,p.id,expected);
    // Preserve financial treatment and metadata from original entry.
    p={...p,category:p.type==='gasto'?current.category:'Outros',status:current.status,cash:current.cash};
    const serial=validate_(p);
    sh.getRange(row,1,1,4).setValues([[serial,p.type==='gasto'?p.description.trim():p.market,p.cents/100,p.person]]);
    if(p.type==='saque')sh.getRange(row,14).setValue(p.market);
    SpreadsheetApp.flush();return {ok:true};
  }finally{lock.releaseLock();}
}
function deleteEntry(type,id,expected){
  const ss=context_();const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const {sh,row}=manualRow_(ss,type,id,expected);
    // Clear only transaction cells, never adjacent summaries or entire rows.
    sh.getRangeList([`A${row}:D${row}`,`N${row}:T${row}`]).clearContent();
    SpreadsheetApp.flush();return {ok:true};
  }finally{lock.releaseLock();}
}
