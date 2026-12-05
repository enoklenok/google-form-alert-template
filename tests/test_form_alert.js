const fs=require('fs');const vm=require('vm');const path=require('path');const crypto=require('crypto');const assert=require('assert');
const dir=path.join(__dirname,'..','src');
function runScenario(opts={}){
 const cfg={RESPONSE_SHEET:'Response',TELEGRAM_CHAT_ID:'-1001',TIMEZONE:'Asia/Seoul',TELEGRAM_ENABLED:String(opts.telegram!==false).toUpperCase(),EMAIL_ENABLED:String(opts.email!==false).toUpperCase(),EMAIL_RECIPIENT_HEADER:'Email Address',EMAIL_SENDER_NAME:'Workshop Team',EMAIL_TEST_MODE:String(opts.testMode!==false).toUpperCase(),EMAIL_TEST_RECIPIENT:'qa@example.org',MESSAGE_TITLE:'Test',SHOW_COUNT:'FALSE',SHOW_SUBMITTED_TIME:'FALSE',TIMESTAMP_HEADER:'Timestamp'};
 const templates={EMAIL_SUBJECT:'Hello {{Full Name}}',EMAIL_BODY:opts.badTemplate?'Missing: {{Bad Field}}':'Hi {{Full Name}},\nThanks {{Full Name}}!',EMAIL_SIGNATURE:'Best,\nWorkshop Team',EMAIL_BRAND_TITLE:'Workshop Team',EMAIL_ACCENT_HEX:'#183A5A'};
 const mainRow=['2026-10-22 10:00:00','<script>alert(1)</script>','member@example.com'];if(opts.noEmail) mainRow[2]='';
 if (opts.modeValue !== undefined) cfg.EMAIL_TEST_MODE=opts.modeValue;
 if (opts.noTestRecipient) cfg.EMAIL_TEST_RECIPIENT='';
 const telegramLog=[];
 const properties=new Map();
 const responses=[['Timestamp','Full Name','Email Address'],mainRow];
 const logRows=[['Event Key','Response Sheet','Response Row','Recipient Masked','Status','Attempts','Template Version','Claimed At','Sent At','Last Error Code']];
 const calls={email:[],telegram:0,errors:[],logRows};const cached=new Map();
 const objects={};
 const cell=(v)=>({getDisplayValue:()=>String(v??''),getRichTextValue:()=>null,getTextStyle:()=>({isBold:()=>false}),setValue:()=>{}});
 function rangeOf(rows,r,c,h,w){const selected=Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>rows[r-1+i]?.[c-1+j]??''));return {getDisplayValues:()=>selected.map(x=>x.map(String)),getValues:()=>selected,setValues:matrix=>matrix.forEach((line,i)=>line.forEach((value,j)=>{rows[r-1+i]??=[];rows[r-1+i][c-1+j]=value})),setValue:v=>{rows[r-1]??=[];rows[r-1][c-1]=v},getRichTextValue:()=>null,getTextStyle:()=>({isBold:()=>false}),getDisplayValue:()=>String(selected[0]?.[0]??'')};}
 if(opts.missingTelegramSwitch) delete cfg.TELEGRAM_ENABLED; const layout=entries=>opts.legacy?[['Setting','Value'],...Object.entries(entries)]:[['Setting','Description','Value'],...Object.entries(entries).map(([k,v])=>[k,'Description',v])]; const setupRows=layout(cfg);const emailRows=layout(templates);const fieldRows=[['Enabled','Section','Source Header','Telegram Label','Type','Sensitive','Privacy'],['TRUE','Basic','Full Name','Name','Text','FALSE','Full']];
 function sheet(name,rows,id){return {getName:()=>name,getSheetId:()=>id,getLastRow:()=>rows.length,getMaxColumns:()=>Math.max(3,rows[0].length),getLastColumn:()=>rows[0].length,getRange:(r,c,h=1,w=1)=>rangeOf(rows,r,c,h,w),appendRow:data=>rows.push([...data]),setFrozenRows(){},setColumnWidth(){}}}
 const response=sheet('Response',responses,101);
 const errorLog=sheet('⚠️ Error Log',telegramLog,106);
 const setup=sheet('⚙️ Setup',setupRows,102);const email=sheet('✉️ Email',emailRows,103);const log=sheet('📨 Email Log',logRows,104);const field=sheet('🧩 Fields',fieldRows,105);
 const ss={getSheetByName:name=>({'Response':response,'⚙️ Setup':setup,'✉️ Email':email,'📨 Email Log':log,'🧩 Fields':field,'⚠️ Error Log':errorLog})[name]||null};
 let nextTelegramStatus=opts.telegramStatus;
 let active=errorLog;
 ss.getActiveSheet=()=>active;
 errorLog.getActiveRange=()=>({getRow:()=>2});
 log.getActiveRange=()=>({getRow:()=>2});
 telegramLog.push(['Occurred At','Stage','Sheet','Row','Error','Status']);
 const context={console:{log(){},error:(x)=>calls.errors.push(x)},Map,Set,Date,Number,Math,JSON,String,RegExp,Object,Array,Error,Utilities:{DigestAlgorithm:{SHA_256:'SHA_256'},computeDigest:(algo,input)=>[...crypto.createHash('sha256').update(String(input)).digest()].map(x=>x>127?x-256:x),base64EncodeWebSafe:input=>Buffer.from(input.map(x=>x<0?x+256:x)).toString('base64url'),formatDate:()=>'2026-10-22 10:00:00',getUuid:()=>crypto.randomUUID()},Session:{getScriptTimeZone:()=> 'Asia/Seoul'},CacheService:{getScriptCache:()=>({get:key=>cached.get(key),put:(key,value)=>cached.set(key,value)})},PropertiesService:{getScriptProperties:()=>({getProperty:key=>key==='BOT_TOKEN'?'mock-token':properties.get(key),setProperty:(key,val)=>{if(opts.failPersistedSuccess && val==='SENT')throw Error('write failure');properties.set(key,val)}})},UrlFetchApp:{fetch:()=>{calls.telegram++;if(opts.tgFail)throw Error('Telegram failed');return {getResponseCode:()=>nextTelegramStatus||200,getContentText:()=>JSON.stringify({ok:!nextTelegramStatus})}}},MailApp:{sendEmail:message=>{if(opts.failMail)throw Error('fail mail');calls.email.push(message)}},SpreadsheetApp:{flush(){},getActiveSpreadsheet:()=>ss,getUi:()=>({alert:()=>1,Button:{YES:1},ButtonSet:{YES_NO:2}})},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})}};
 vm.createContext(context);
 for (const name of fs.readdirSync(dir).filter(n=>n.endsWith('.js')).sort())vm.runInContext(fs.readFileSync(path.join(dir,name),'utf8'),context,{filename:name});
 const evt={source:ss,range:{getSheet:()=>response,getRow:()=>2}};context.formAlertOnSubmit(evt);
 return {context,calls,evt,ss,response,config:cfg,template:templates,responses,telegramLog,clearCache:()=>cached.clear(),acceptTelegram:()=>{nextTelegramStatus=0},useEmailLog:()=>{active=log},setupRows};
}
function t(name,run){try{run();console.log('PASS',name)}catch(e){console.error('FAIL',name,e.stack);process.exitCode=1}}
t('both channels and template escaped',()=>{const x=runScenario();assert.equal(x.calls.telegram,1);assert.equal(x.calls.email.length,1);assert.ok(x.calls.email[0].htmlBody.includes('&lt;script&gt;'));assert.ok(!x.calls.email[0].htmlBody.includes('<script>'));assert.equal(x.calls.logRows[1][4],'SENT');});
t('duplicate not resent (both)',()=>{const x=runScenario();x.context.formAlertOnSubmit(x.evt);assert.equal(x.calls.telegram,1);assert.equal(x.calls.email.length,1)});
t('Telegram off still sends email',()=>{const x=runScenario({telegram:false});assert.equal(x.calls.telegram,0);assert.equal(x.calls.email.length,1)});
t('Email off still sends Telegram',()=>{const x=runScenario({email:false});assert.equal(x.calls.telegram,1);assert.equal(x.calls.email.length,0)});
t('Telegram failure does not stop email',()=>{const x=runScenario({tgFail:true});assert.equal(x.calls.email.length,1);assert.equal(x.calls.telegram,1)});
t('Mail failure review status',()=>{const x=runScenario({failMail:true});assert.equal(x.calls.logRows[1][4],'FAILED_REVIEW');x.context.formAlertOnSubmit(x.evt);assert.equal(x.calls.logRows.length,2)});
t('Missing applicant email skipped live',()=>{const x=runScenario({testMode:false,noEmail:true});assert.equal(x.calls.email.length,0);assert.equal(x.calls.logRows[1][4],'SKIPPED_NO_EMAIL')});
t('Test recipient only',()=>{const x=runScenario();assert.equal(x.calls.email[0].to,'qa@example.org');assert.ok(x.calls.email[0].subject.startsWith('[TEST]'))});
t('Production recipient only when test off',()=>{const x=runScenario({testMode:false});assert.equal(x.calls.email[0].to,'member@example.com');assert.ok(!x.calls.email[0].subject.startsWith('[TEST]'))});
t('Unknown tokens cause failed config without sending',()=>{const x=runScenario({badTemplate:true});assert.equal(x.calls.email.length,0);assert.equal(x.calls.logRows[1][4],'FAILED_CONFIG');});

t('legacy B-column layout',()=>{const x=runScenario({legacy:true});assert.equal(x.calls.telegram,1);assert.equal(x.calls.email.length,1)});
t('both channels disabled',()=>{const x=runScenario({telegram:false,email:false});assert.equal(x.calls.telegram,0);assert.equal(x.calls.email.length,0)});
t('missing Telegram switch stays off',()=>{const x=runScenario({missingTelegramSwitch:true});assert.equal(x.calls.telegram,0);assert.equal(x.calls.email.length,1)});
t('successful automatic mail blocks recovery guard',()=>{const x=runScenario();assert.equal(x.context.findFormAlertPriorAutomaticSentRow_(x.ss,x.config,x.response,2),2)});
t('test and live keys differ',()=>{const x=runScenario();const sub=x.context.readSubmission_(x.response,2);assert.notEqual(x.context.createFormAlertEmailEventKey_(x.response,2,sub,x.config,true,false),x.context.createFormAlertEmailEventKey_(x.response,2,sub,x.config,false,false))});
t('token is redacted in user-facing errors',()=>{const x=runScenario();const fake='123456789:'+ 'x'.repeat(30);assert.ok(!x.context.safeErrorMessage_(new Error('network '+fake)).includes(fake))});
t('menu callbacks all resolve to functions',()=>{const x=runScenario({telegram:false,email:false});const names=[];const menu={addItem:(label,name)=>{names.push(name);return menu},addSeparator:()=>menu,addToUi:()=>menu};x.context.SpreadsheetApp.getUi=()=>({createMenu:()=>menu});x.context.onOpen();assert.ok(names.length>=10);for(const name of names)assert.equal(typeof x.context[name],'function',name)});
t('initial settings contain safe defaults and 19 keys',()=>{const x=runScenario({telegram:false,email:false});let written=[];const sheet={getRange:(r,c,h,w)=>({setValues:values=>{written.push(...values);return sheet}})};const ss={getSheetByName:()=>null,getActiveSheet:()=>({getName:()=> 'Response'}),insertSheet:()=>sheet};x.context.createSetupSheet_(ss);assert.equal(written.length,20);const values=Object.fromEntries(written.slice(1).map(r=>[r[0],r[2]]));assert.strictEqual(values.TELEGRAM_ENABLED,false);assert.strictEqual(values.EMAIL_ENABLED,false);assert.strictEqual(values.EMAIL_TEST_MODE,true);assert.equal(Object.keys(values).length,19);});

t('invalid and missing test-mode values fail closed',()=>{
  for(const modeValue of ['', 'typo']){
    const x=runScenario({modeValue,noTestRecipient:true});
    assert.equal(x.calls.email.length,0);
    assert.equal(x.calls.logRows[1][4],'FAILED_CONFIG');
  }
});
t('Telegram rejects JSON ok false even with HTTP 200',()=>{
  const x=runScenario({telegramStatus:200});
  assert.equal(x.telegramLog[1][1],'SEND_TELEGRAM');
});
t('Telegram retry checks stage, state, and response identity',()=>{
  const x=runScenario({telegramStatus:400});
  x.acceptTelegram();
  x.telegramLog[1][1]='EMAIL';
  x.context.retrySelectedFormAlertError();
  assert.equal(x.calls.telegram,1);
  x.telegramLog[1][1]='SEND_TELEGRAM';
  const first = x.responses[1];
  x.responses[1]=[first[0],'Different Applicant','other@example.com'];
  x.context.retrySelectedFormAlertError();
  assert.equal(x.calls.telegram,1);
  x.responses[1]=first;
  x.context.retrySelectedFormAlertError();
  x.context.retrySelectedFormAlertError();
  assert.equal(x.calls.telegram,2);
  assert.equal(x.telegramLog[1][5],'RESOLVED');
});
t('Telegram unknown outcomes and post-send write failure stay blocked',()=>{
  for(const opts of [{tgFail:true},{telegramStatus:503},{failPersistedSuccess:true}]){
    const x=runScenario(opts);
    assert.equal(x.telegramLog[1][5],'REVIEW');
    x.clearCache();
    x.context.formAlertOnSubmit(x.evt);
    x.context.retrySelectedFormAlertError();
    assert.equal(x.calls.telegram,1);
  }
});
t('Telegram and email keep dedup after response sort and cache loss',()=>{
  const x=runScenario();
  x.clearCache();
  x.responses.splice(1,0,['Other timestamp','Different Applicant','other@example.com']);
  x.evt.range.getRow=()=>3;
  x.context.formAlertOnSubmit(x.evt);
  assert.equal(x.calls.telegram,1);
  assert.equal(x.calls.email.length,1);
});
t('email retry rejects changes, mode switches and duplicate attempts',()=>{
  const x=runScenario({noTestRecipient:true});
  x.useEmailLog();
  const first=x.responses[1];
  x.responses[1]=[first[0],'Different Applicant','other@example.com'];
  let row=x.setupRows.find(r=>r[0]==='EMAIL_TEST_RECIPIENT');
  row[2]='qa@example.org';
  x.context.retrySelectedFormAlertEmailLog();
  assert.equal(x.calls.email.length,0);
  x.responses[1]=first;
  x.setupRows.find(r=>r[0]==='EMAIL_TEST_MODE')[2]='FALSE';
  x.context.retrySelectedFormAlertEmailLog();
  assert.equal(x.calls.email.length,0);
  x.setupRows.find(r=>r[0]==='EMAIL_TEST_MODE')[2]='TRUE';
  x.context.retrySelectedFormAlertEmailLog();
  x.context.retrySelectedFormAlertEmailLog();
  x.context.formAlertOnSubmit(x.evt);
  assert.equal(x.calls.email.length,1);
  assert.equal(x.calls.logRows[1][4],'SENT');
});
t('email uncertain result cannot be retried manually',()=>{
  const x=runScenario({failMail:true});
  x.useEmailLog();
  x.context.MailApp.sendEmail=msg=>x.calls.email.push(msg);
  x.context.retrySelectedFormAlertEmailLog();
  assert.equal(x.calls.email.length,0);
});
