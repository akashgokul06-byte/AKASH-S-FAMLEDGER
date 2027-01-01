/** Akash FamLedger backend. Run setupSheets() once, then deploy as a Web App. */
const KEY=''; // Set a long secret here and enter the same in Settings (strongly advised)
const TX=['TxID','Timestamp','Date','Type','Borrower','Lender','FromAccount','ToAccount','Amount','RemainingAmount','LinkedTxID','Purpose','Status','Description','Image','Splits'];
const PARTY=['PartyName','Relation','Active'],ACC=['AccountName','Category','OpeningBalance','Active','Owner'];
const ACTIONS=['addTransaction','recordPayback','editTransaction','deleteTransaction','addParty','editParty','deleteParty','addAccount','editAccount','deleteAccount','getImage'];

/** Safe to run again: adds new columns without touching existing rows. */
function setupSheets(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const make=(name,head,seed)=>{
    let s=ss.getSheetByName(name);
    const isNew=!s;
    if(isNew)s=ss.insertSheet(name);
    s.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold').setBackground('#0B1F3A').setFontColor('#FFFFFF');
    s.setFrozenRows(1);
    if(name==='Transactions')s.getRange('B:C').setNumberFormat('@');
    if(isNew)seed.forEach(r=>s.appendRow(r));
  };
  make('Transactions',TX,[]);
  make('Parties',PARTY,[['Me','Self',true],['Father','Father',true],['Sister','Sister',true],['Mom','Mother',true]]);
  make('Accounts',ACC,[['Cash in Hand','Cash',0,true,'']]);
  folder_(); // asks for Drive permission (photos)
}
function folder_(){
  const name='FamLedger Photos',it=DriveApp.getFoldersByName(name);
  return it.hasNext()?it.next():DriveApp.createFolder(name);
}
function saveImage_(dataUrl){
  const m=/^data:image\/jpeg;base64,(.+)$/.exec(dataUrl);
  if(!m||m[1].length>3000000)throw new Error('Photo is too large or not supported');
  return folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]),'image/jpeg','receipt-'+Date.now()+'.jpg')).getId();
}

function rows_(name){
  const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!s)throw new Error('Run setupSheets() first');
  return s.getDataRange().getValues().slice(1).filter(r=>r[0]!=='');
}
function load_(){
  return {
    tx:rows_('Transactions').map(r=>TX.reduce((o,k,i)=>(o[k]=r[i]===undefined?'':r[i],o),{})),
    parties:rows_('Parties').map(r=>({name:String(r[0]),relation:r[1],active:r[2]})),
    accounts:rows_('Accounts').map(r=>({name:String(r[0]),category:r[1],open:r[2],active:r[3],owner:String(r[4]||'')}))
  };
}
// stops typed text from being run as a spreadsheet formula
const safe_=v=>typeof v==='string'&&/^[=+\-@]/.test(v)?"'"+v:v;
function write_(name,head,rows){
  const s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(rows.length)s.getRange(2,1,rows.length,head.length).setValues(rows.map(r=>r.map(safe_)));
  const extra=s.getLastRow()-1-rows.length;
  if(extra>0)s.getRange(rows.length+2,1,extra,head.length).clearContent();
}
function save_(d){
  write_('Parties',PARTY,d.parties.map(x=>[x.name,x.relation,x.active]));
  write_('Accounts',ACC,d.accounts.map(x=>[x.name,x.category,x.open,x.active,x.owner]));
  write_('Transactions',TX,d.tx.map(t=>TX.map(k=>t[k])));
}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function reply_(d){return out_(Object.assign({ok:true,v:5},d,calc(d)))}

function handle_(action,p){
  const lock=LockService.getScriptLock();
  let newImage='';
  try{
    if(KEY&&p.key!==KEY)throw new Error('Wrong secret key');
    lock.waitLock(20000);
    const d=load_();
    if(action==='getImage'){
      const t=d.tx.find(x=>x.TxID===p.txId);
      if(!t||!t.Image)throw new Error('No photo');
      const blob=DriveApp.getFileById(t.Image).getBlob();
      return out_({ok:true,image:'data:image/jpeg;base64,'+Utilities.base64Encode(blob.getBytes())});
    }
    if(action!=='getDashboard'){
      const images=d.tx.map(t=>t.Image).filter(String);
      if(p.image)p.image=newImage=saveImage_(p.image);
      apply(d,action,p,()=>'TX'+Utilities.getUuid().slice(0,8));
      save_(d);
      SpreadsheetApp.flush();
      newImage='';
      images.filter(id=>!d.tx.some(t=>t.Image===id)).forEach(id=>{try{DriveApp.getFileById(id).setTrashed(true)}catch(e){}});
    }
    return reply_(d);
  }catch(err){
    if(newImage)try{DriveApp.getFileById(newImage).setTrashed(true)}catch(e){}
    return out_({ok:false,error:err.message});
  }
  finally{lock.releaseLock()}
}
function doGet(e){
  const p=e.parameter||{};
  return p.action==='getDashboard'?handle_('getDashboard',p):out_({ok:false,error:'Unknown action'});
}
function doPost(e){
  let p;
  try{p=JSON.parse(e.postData.contents)}catch(err){return out_({ok:false,error:'Invalid request'})}
  if(ACTIONS.indexOf(p.action)<0)return out_({ok:false,error:'Unknown action'});
  return handle_(p.action,p);
}

/* ---- Ledger rules (identical in Code.gs and index.html) ---- */
const ME='Me';
const CATS=['Bank','Demat','Cash','Gold','Expense'];
const r2=n=>Math.round(Number(n)*100)/100;
// payment parts of one entry: a = account, m = amount, d = 'from', 'to' or '' (record only)
const parts=t=>{try{return JSON.parse(t.Splits||'[]')}catch(e){return []}};
const uses=(t,n)=>t.FromAccount===n||t.ToAccount===n||parts(t).some(x=>x.a===n);
function calc(d){
  const bal={},pair={};
  d.accounts.forEach(a=>bal[a.name]=Number(a.open)||0);
  d.tx.forEach(t=>{
    const amt=Number(t.Amount);
    if(t.FromAccount) bal[t.FromAccount]=r2((bal[t.FromAccount]||0)-amt);
    if(t.ToAccount) bal[t.ToAccount]=r2((bal[t.ToAccount]||0)+amt);
    parts(t).forEach(x=>{if(x.d)bal[x.a]=r2((bal[x.a]||0)+(x.d==='to'?1:-1)*Number(x.m))});
    if(Number(t.RemainingAmount)>0){
      const k=t.Borrower+'|'+t.Lender;
      pair[k]=r2((pair[k]||0)+Number(t.RemainingAmount));
    }
  });
  return {balances:bal,owes:Object.keys(pair).map(k=>({borrower:k.split('|')[0],lender:k.split('|')[1],amount:pair[k]}))};
}
function apply(d,action,p,uid){
  const need=(c,m)=>{if(!c)throw new Error(m)};
  const text=(v,max)=>String(v||'').trim().slice(0,max||100);
  const same=(a,b)=>String(a).toLowerCase()===String(b).toLowerCase();
  const person=n=>{need(d.parties.some(x=>x.name===n),'Choose a person');return n};
  const account=n=>{need(d.accounts.some(x=>x.name===n),'Choose an account');return n};
  const amount=v=>{const a=r2(v);need(a>0&&isFinite(a),'Amount must be more than 0');return a};
  const before=calc(d).balances;
  // no change may push an account below zero
  const checkBalances=()=>{const now=calc(d).balances;Object.keys(now).forEach(n=>need(now[n]>=0||now[n]>=before[n],n+' does not have enough balance'))};
  // turns the rows typed in a form into one total and one list of parts
  const split=dir=>{
    const list=(p.parts||[]).filter(x=>Number(x.amount)).map(x=>({a:account(x.account),m:amount(x.amount),d:dir}));
    need(list.length,'Enter at least one payment amount');
    return {total:r2(list.reduce((s,x)=>s+x.m,0)),Splits:JSON.stringify(list)};
  };
  const date=v=>/^\d{4}-\d\d-\d\d$/.test(v)?v:new Date().toISOString().slice(0,10);

  if(action==='addParty'||action==='editParty'){
    const n=text(p.name),old=action==='editParty'?d.parties.find(x=>x.name===p.old):null;
    need(n&&n.indexOf('|')<0,'Enter a valid name');
    need(action==='addParty'||old,'Person not found');
    need(!d.parties.some(x=>x!==old&&same(x.name,n)),'That person already exists');
    if(!old){d.parties.push({name:n,relation:text(p.relation),active:true});return}
    need(old.name!==ME||n===ME,'"Me" cannot be renamed');
    d.tx.forEach(t=>{if(t.Borrower===old.name)t.Borrower=n;if(t.Lender===old.name)t.Lender=n});
    d.accounts.forEach(a=>{if(a.owner===old.name)a.owner=n});
    old.name=n;old.relation=text(p.relation);return;
  }
  if(action==='deleteParty'){
    need(p.name!==ME,'"Me" cannot be deleted');
    need(!d.tx.some(t=>t.Borrower===p.name||t.Lender===p.name),p.name+' has ledger entries. Delete those first');
    need(!d.accounts.some(a=>a.owner===p.name),p.name+' has accounts. Delete or move those first');
    d.parties=d.parties.filter(x=>x.name!==p.name);return;
  }
  if(action==='addAccount'||action==='editAccount'){
    const old=action==='editAccount'?d.accounts.find(x=>x.name===p.old):null;
    need(action==='addAccount'||old,'Account not found');
    const short=text(p.name,60),owner=p.owner?person(p.owner):'',open=r2(p.open||0);
    need(short,'Enter an account name');
    need(CATS.indexOf(p.category)>=0&&open>=0,'Check category and opening balance');
    need(owner||(p.category!=='Bank'&&p.category!=='Demat'),'Choose whose account this is');
    const n=owner?short+' ('+owner+')':short;
    need(!d.accounts.some(x=>x!==old&&same(x.name,n)),'That account already exists');
    if(!old){d.accounts.push({name:n,category:p.category,open:open,active:true,owner:owner});return}
    d.tx.forEach(t=>{if(t.FromAccount===old.name)t.FromAccount=n;if(t.ToAccount===old.name)t.ToAccount=n;
      if(t.Splits)t.Splits=JSON.stringify(parts(t).map(x=>x.a===old.name?Object.assign(x,{a:n}):x))});
    const prior=before[old.name];delete before[old.name];before[n]=prior;
    Object.assign(old,{name:n,category:p.category,open:open,owner:owner});
    checkBalances();return;
  }
  if(action==='deleteAccount'){
    need(!d.tx.some(t=>uses(t,p.name)),'This account has ledger entries. Delete those first');
    d.accounts=d.accounts.filter(x=>x.name!==p.name);return;
  }
  if(action==='deleteTransaction'){
    const t=d.tx.find(x=>x.TxID===p.txId);
    need(t,'Entry not found');
    need(!d.tx.some(x=>x.LinkedTxID===t.TxID),'Delete its payback entries first');
    const parent=d.tx.find(x=>x.TxID===t.LinkedTxID);
    if(parent){
      parent.RemainingAmount=r2(Number(parent.RemainingAmount)+Number(t.Amount));
      parent.Status=parent.RemainingAmount<Number(parent.Amount)?'Partial':'Unpaid';
    }
    d.tx=d.tx.filter(x=>x!==t);checkBalances();return;
  }
  if(action==='editTransaction'){
    const t=d.tx.find(x=>x.TxID===p.txId);
    need(t,'Entry not found');
    let list=parts(t);
    if(list.length){
      need(p.parts&&p.parts.length===list.length,'Reload and try again');
      // blank or 0 removes that payment from the entry
      list.forEach((x,i)=>x.m=Number(p.parts[i].amount)?amount(p.parts[i].amount):0);
      list=list.filter(x=>x.m);
      need(list.length,'Keep at least one payment, or delete the entry');
      t.Splits=JSON.stringify(list);
    }
    const a=list.length?r2(list.reduce((s,x)=>s+x.m,0)):amount(p.amount),diff=r2(a-Number(t.Amount));
    const parent=d.tx.find(x=>x.TxID===t.LinkedTxID);
    if(parent){
      const left=r2(Number(parent.RemainingAmount)-diff);
      need(left>=0,'Payback is more than the amount owed');
      parent.RemainingAmount=left;
      parent.Status=left===0?'Paid':left<Number(parent.Amount)?'Partial':'Unpaid';
    }else if(t.Borrower){
      const paid=r2(Number(t.Amount)-Number(t.RemainingAmount));
      need(a>=paid,'Amount cannot be less than what is already paid back');
      t.RemainingAmount=r2(a-paid);
      t.Status=t.RemainingAmount===0?'Paid':paid>0?'Partial':'Unpaid';
    }
    t.Amount=a;t.Date=date(p.date);t.Purpose=text(p.purpose);t.Description=text(p.description,2000);
    if(p.image!==undefined)t.Image=p.image;
    checkBalances();return;
  }
  const add=o=>d.tx.push(Object.assign({TxID:uid(),Timestamp:new Date().toISOString(),Date:date(p.date),Type:'',Borrower:'',Lender:'',
    FromAccount:'',ToAccount:'',Amount:0,RemainingAmount:0,LinkedTxID:'',Purpose:text(p.purpose),Status:'Unpaid',
    Description:text(p.description,2000),Image:p.image||'',Splits:''},o));
  if(action==='recordPayback'){
    const t=d.tx.find(x=>x.TxID===p.txId);
    need(t&&Number(t.RemainingAmount)>0,'This entry is already settled');
    const paid=split(t.Borrower===ME?'from':t.Lender===ME?'to':''),a=paid.total;
    need(a<=Number(t.RemainingAmount),'Payback is more than the remaining balance');
    add({Type:'PAYBACK',Borrower:t.Borrower,Lender:t.Lender,Amount:a,LinkedTxID:t.TxID,Status:'Done',Splits:paid.Splits});
    t.RemainingAmount=r2(t.RemainingAmount-a);
    t.Status=t.RemainingAmount>0?'Partial':'Paid';
    checkBalances();return;
  }
  need(action==='addTransaction','Unknown action');
  if(p.type==='TRANSFER'){
    const a=amount(p.amount);
    need(p.from!==p.to,'Choose two different accounts');
    add({Type:'TRANSFER',FromAccount:account(p.from),ToAccount:account(p.to),Amount:a,Status:'Done'});
    checkBalances();return;
  }
  if(p.type==='THIRD_PARTY'){
    // one form, any number of lenders: each lender gets their own balance
    const b=person(p.borrower),groups={};
    (p.parts||[]).filter(x=>Number(x.amount)).forEach(x=>{
      const l=person(x.lender||p.lender);
      need(b!==ME&&l!==ME,'3rd party is between other members. Use Borrow for your own');
      need(b!==l,'Borrower and lender must be different');
      (groups[l]=groups[l]||[]).push({a:account(x.account),m:amount(x.amount),d:''});
    });
    need(Object.keys(groups).length,'Enter at least one payment amount');
    Object.keys(groups).forEach(l=>{
      const total=r2(groups[l].reduce((s,x)=>s+x.m,0));
      add({Type:p.type,Borrower:b,Lender:l,Amount:total,RemainingAmount:total,Splits:JSON.stringify(groups[l])});
    });
    return;
  }
  const b=person(p.borrower),l=person(p.lender);
  need(b!==l,'Borrower and lender must be different');
  const debt=(a,extra)=>add(Object.assign({Type:p.type,Borrower:b,Lender:l,Amount:a,RemainingAmount:a},extra));
  if(p.type==='BORROW'){
    need(b===ME||l===ME,'One side must be Me');
    const x=split(b===ME?'to':'from');debt(x.total,{Splits:x.Splits});
  }else if(p.type==='HOLD'){
    need(b===ME,'Held money is always held by Me');
    const s=(p.splits||[]).filter(x=>Number(x.amount));
    need(s.length,'Enter at least one split amount');
    s.map(x=>({ToAccount:account(x.account),a:amount(x.amount)})).forEach(x=>debt(x.a,{ToAccount:x.ToAccount}));
  }else need(false,'Unknown type');
  checkBalances();
}
