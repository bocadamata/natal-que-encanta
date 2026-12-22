const fs=require('fs'),a=require('assert');
const rows=[['Data','Nome','Telefone','Voto']];
const aba={getLastRow:()=>rows.length,getRange:(l,c)=>({getValues:()=>rows.map(r=>[r[c-1]])}),appendRow:r=>rows.push([r[0],r[1],Number(r[2]),r[3]])};
let agora='2026-12-23T11:59:59-03:00';
const env={CacheService:{getScriptCache:()=>({get:()=>null,put(){}})},Date:class extends Date{constructor(...x){super(...(x.length?x:[agora]))}},ContentService:{MimeType:{JSON:1},createTextOutput:t=>({setMimeType:()=>t})},SpreadsheetApp:{getActive:()=>({getSheetByName:()=>aba}),flush(){}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})}};
const {votar,doPost,doGet}=new Function(...Object.keys(env),fs.readFileSync('Codigo.gs','utf8')+';return {votar,doPost,doGet}')(...Object.values(env));
a(votar('Ana','(82) 99999-0001','CNA').ok);
for(const t of ['82999990001','+55 82 99999-0001','082 99999 0001']) a(!votar('Outro nome',t,'Cacau Show').ok,t);
a(votar('Rui','55 99999-0001','CNA').ok);           // DDD 55 não é código do país
for(const t of ['','999990001','8233330001','82 99999']) a(!votar('Ana',t,'CNA').ok,t);
a(!votar('','82999990002','CNA').ok); a(!votar('Ana','82999990002','X').ok);
a(votar('=IMPORTXML(1)','82999990003','CNA').ok); a.equal(rows.at(-1)[1],'IMPORTXML(1)');
a.equal(JSON.parse(doPost({postData:{contents:JSON.stringify({nome:'Lia',telefone:'82999990004',voto:'CNA'})}})).ok,true);
a.equal(rows.length,5);
a.equal(doGet(),'[0,0,0,4,0,0,0,0,0,0]');
agora='2026-12-23T12:00:00-03:00';a(!votar('Eva','82999990005','CNA').ok);a.equal(rows.length,5); console.log('ok');
