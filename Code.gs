/** Akash FamLedger backend. Run setupSheets() once, then deploy as a Web App. */
const KEY=''; // Set a long secret here and enter the same in Settings (strongly advised)
const TX=['TxID','Timestamp','Date','Type','Borrower','Lender','FromAccount','ToAccount','Amount','RemainingAmount','LinkedTxID','Purpose','Status'];

function setupSheets(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const make=(name,head,seed)=>{
    let s=ss.getSheetByName(name);
    if(s)return;
    s=ss.insertSheet(name);
    s.appendRow(head);
    s.getRange(1,1,1,head.length).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
    s.setFrozenRows(1);
    if(name==='Transactions')s.getRange('B:C').setNumberFormat('@');
    seed.forEach(r=>s.appendRow(r));
  };
  make('Transactions',TX,[]);
  make('Parties',['PartyName','Relation','Active'],[['Me','Self',true],['Father','Father',true],['Sister','Sister',true],['Mom','Mother',true]]);
  make('Accounts',['AccountName','Category','OpeningBalance','Active'],[['My Demat Holding','Demat',0,true],["Mom's Bank Account",'Bank',0,true],['My Bank','Bank',0,true],['Cash in Hand','Cash',0,true],["Sister's Physical Gold",'Gold',0,true],["Mom's Digital Gold",'Gold',0,true],['Expense / Fees','Expense',0,true]]);
}

function rows_(name){
  const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!s)throw new Error('Run setupSheets() first');
  return s.getDataRange().getValues().slice(1).filter(r=>r[0]!=='');
}
function load_(){
  return {
    tx:rows_('Transactions').map(r=>TX.reduce((o,k,i)=>(o[k]=r[i],o),{})),
    parties:rows_('Parties').map(r=>({name:String(r[0]),relation:r[1],active:r[2]})),
    accounts:rows_('Accounts').map(r=>({name:String(r[0]),category:r[1],open:r[2],active:r[3]}))
  };
}
function save_(action,d){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(action==='addParty'){const x=d.parties[d.parties.length-1];ss.getSheetByName('Parties').appendRow([x.name,x.relation,true]);return}
  if(action==='addAccount'){const x=d.accounts[d.accounts.length-1];ss.getSheetByName('Accounts').appendRow([x.name,x.category,x.open,true]);return}
  const v=d.tx.map(t=>TX.map(k=>t[k]));
  ss.getSheetByName('Transactions').getRange(2,1,v.length,TX.length).setValues(v);
}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function reply_(d){return out_(Object.assign({ok:true},d,calc(d)))}

function handle_(action,p){
  const lock=LockService.getScriptLock();
  try{
    if(KEY&&p.key!==KEY)throw new Error('Wrong secret key');
    lock.waitLock(20000);
    const d=load_();
    if(action!=='getDashboard'){
      apply(d,action,p,()=>'TX'+Utilities.getUuid().slice(0,8));
      save_(action,d);
      SpreadsheetApp.flush();
    }
    return reply_(d);
  }catch(err){return out_({ok:false,error:err.message})}
  finally{lock.releaseLock()}
}
function doGet(e){
  const p=e.parameter||{};
  return p.action==='getDashboard'?handle_('getDashboard',p):out_({ok:false,error:'Unknown action'});
}
function doPost(e){
  let p;
  try{p=JSON.parse(e.postData.contents)}catch(err){return out_({ok:false,error:'Invalid request'})}
  if(['addTransaction','recordPayback','addParty','addAccount'].indexOf(p.action)<0)return out_({ok:false,error:'Unknown action'});
  return handle_(p.action,p);
}

/* ---- Ledger rules (identical in Code.gs and index.html) ---- */
const ME='Me';
const r2=n=>Math.round(Number(n)*100)/100;
function calc(d){
  const bal={},pair={};
  d.accounts.forEach(a=>bal[a.name]=Number(a.open)||0);
  d.tx.forEach(t=>{
    const amt=Number(t.Amount);
    if(t.FromAccount) bal[t.FromAccount]=r2((bal[t.FromAccount]||0)-amt);
    if(t.ToAccount) bal[t.ToAccount]=r2((bal[t.ToAccount]||0)+amt);
    if(Number(t.RemainingAmount)>0){
      const k=t.Borrower+'|'+t.Lender;
      pair[k]=r2((pair[k]||0)+Number(t.RemainingAmount));
    }
  });
  return {balances:bal,owes:Object.keys(pair).map(k=>({borrower:k.split('|')[0],lender:k.split('|')[1],amount:pair[k]}))};
}
function apply(d,action,p,uid){
  const need=(c,m)=>{if(!c)throw new Error(m)};
  const text=v=>String(v||'').trim().slice(0,100).replace(/^[=+\-@]/,"'$&");
  if(action==='addParty'){
    const n=text(p.name);
    need(n&&n.indexOf('|')<0,'Enter a valid name');
    need(!d.parties.some(x=>x.name.toLowerCase()===n.toLowerCase()),'That person already exists');
    d.parties.push({name:n,relation:text(p.relation)});return;
  }
  if(action==='addAccount'){
    const n=text(p.name),open=r2(p.open||0);
    need(n,'Enter an account name');
    need(!d.accounts.some(x=>x.name.toLowerCase()===n.toLowerCase()),'That account already exists');
    need(['Cash','Bank','Demat','Gold','Expense'].indexOf(p.category)>=0&&open>=0,'Check category and opening balance');
    d.accounts.push({name:n,category:p.category,open:open});return;
  }
  const date=/^\d{4}-\d\d-\d\d$/.test(p.date)?p.date:new Date().toISOString().slice(0,10);
  const person=n=>{need(d.parties.some(x=>x.name===n),'Choose a person');return n};
  const account=n=>{need(d.accounts.some(x=>x.name===n),'Choose an account');return n};
  const amount=v=>{const a=r2(v);need(a>0&&isFinite(a),'Amount must be more than 0');return a};
  const spend=(n,a)=>{account(n);need(calc(d).balances[n]>=a,n+' does not have enough balance')};
  const add=o=>d.tx.push(Object.assign({TxID:uid(),Timestamp:new Date().toISOString(),Date:date,Type:'',Borrower:'',Lender:'',
    FromAccount:'',ToAccount:'',Amount:0,RemainingAmount:0,LinkedTxID:'',Purpose:text(p.purpose),Status:'Unpaid'},o));
  if(action==='recordPayback'){
    const t=d.tx.find(x=>x.TxID===p.txId);
    need(t&&Number(t.RemainingAmount)>0,'This entry is already settled');
    const a=amount(p.amount);
    need(a<=Number(t.RemainingAmount),'Payback is more than the remaining balance');
    const o={Type:'PAYBACK',Borrower:t.Borrower,Lender:t.Lender,Amount:a,LinkedTxID:t.TxID,Status:'Done'};
    if(t.Borrower===ME){spend(p.account,a);o.FromAccount=p.account}
    else if(t.Lender===ME)o.ToAccount=account(p.account);
    add(o);
    t.RemainingAmount=r2(t.RemainingAmount-a);
    t.Status=t.RemainingAmount>0?'Partial':'Paid';return;
  }
  need(action==='addTransaction','Unknown action');
  if(p.type==='TRANSFER'){
    const a=amount(p.amount);
    need(p.from!==p.to,'Choose two different accounts');
    spend(p.from,a);
    add({Type:'TRANSFER',FromAccount:p.from,ToAccount:account(p.to),Amount:a,Status:'Done'});return;
  }
  const b=person(p.borrower),l=person(p.lender);
  need(b!==l,'Borrower and lender must be different');
  const debt=(a,extra)=>add(Object.assign({Type:p.type,Borrower:b,Lender:l,Amount:a,RemainingAmount:a},extra));
  if(p.type==='THIRD_PARTY'){
    need(b!==ME&&l!==ME,'3rd party is between other members. Use Borrow for your own');
    debt(amount(p.amount));
  }else if(p.type==='BORROW'){
    need(b===ME||l===ME,'One side must be Me');
    const a=amount(p.amount);
    if(b===ME)debt(a,{ToAccount:account(p.account)});
    else{spend(p.account,a);debt(a,{FromAccount:p.account})}
  }else if(p.type==='HOLD'){
    need(b===ME,'Held money is always held by Me');
    const s=(p.splits||[]).filter(x=>Number(x.amount));
    need(s.length,'Enter at least one split amount');
    s.map(x=>({ToAccount:account(x.account),a:amount(x.amount)})).forEach(x=>debt(x.a,{ToAccount:x.ToAccount}));
  }else need(false,'Unknown type');
}
