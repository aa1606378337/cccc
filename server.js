const express = require('express');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const multer = require('multer');
const XLSX = require('xlsx');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });
const PORT = Number(process.env.PORT || 3000);
const ADMIN_USER = process.env.ADMIN_USER || 'admin';
const ADMIN_PASS = process.env.ADMIN_PASS || '123456';
const DB_FILE = path.join(__dirname, 'db.json');

app.use(express.json({ limit: '5mb' }));
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

function nowISO(){ return new Date().toISOString(); }
function addHours(h){ return new Date(Date.now() + Number(h || 1) * 3600 * 1000).toISOString(); }
function loadDB(){
  if(!fs.existsSync(DB_FILE)){
    fs.writeFileSync(DB_FILE, JSON.stringify({accounts:[],keys:[],logs:[],pendingTickets:[],sessions:[]}, null, 2), 'utf8');
  }
  const db = JSON.parse(fs.readFileSync(DB_FILE, 'utf8'));
  db.accounts ||= []; db.keys ||= []; db.logs ||= []; db.pendingTickets ||= []; db.sessions ||= [];
  return db;
}
function saveDB(db){ fs.writeFileSync(DB_FILE, JSON.stringify(db, null, 2), 'utf8'); }
function nextId(list){ return list.reduce((m,x)=>Math.max(m, Number(x.id || 0)), 0) + 1; }
function makeToken(){ return crypto.randomBytes(24).toString('hex'); }
function auth(req,res,next){
  const token = (req.headers.authorization || '').replace(/^Bearer\s+/i,'');
  const db = loadDB();
  const s = db.sessions.find(x => x.token === token && new Date(x.expiresAt).getTime() > Date.now());
  if(!s) return res.status(401).json({success:false,message:'未登录或登录已过期'});
  next();
}
function clean(v){ return String(v ?? '').replace(/^\uFEFF/,'').replace(/[\u200B-\u200D\uFEFF]/g,'').trim(); }
function normalizeCity(v){ const s=clean(v); if(s.includes('福')) return '福州'; if(s.includes('广')) return '广州'; if(s.includes('厦')) return '厦门'; return s || '未知'; }
function normalizePeriod(v){ const s=clean(v); if(s.includes('高峰') && !s.includes('非')) return '高峰期'; return '标准'; }
function normalizeSaleRule(v){ const s=clean(v); if(s.includes('禁止')) return '禁止售卖'; if(s.includes('每天1')||s.includes('每日1')) return '每天1次'; if(s.includes('每天2')||s.includes('每日2')) return '每天2次'; if(s.includes('每天3')||s.includes('每日3')) return '每天3次'; return '不限次数'; }
function isExpired(k){ return k.expiresAt && new Date(k.expiresAt).getTime() < Date.now(); }
function isUsed(k){ return Number(k.usedCount || 0) >= Number(k.maxUses || 1); }
function countBy(list, field, values){ const o={}; values.forEach(v=>o[v]=list.filter(x=>x[field]===v).length); return o; }
function keyStatus(k){ if(k.disabled) return '失效'; if(isExpired(k)) return '到期'; if(isUsed(k)) return '已使用'; return '未使用'; }
function makeCardKey(city){
  const p = city === '广州' ? 'GZ' : city === '厦门' ? 'XM' : city === '福州' ? 'FZ' : 'CK';
  const chars='ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  return p + Array.from({length:10},()=>chars[crypto.randomInt(chars.length)]).join('');
}
function fakeQr(account, key){
  return 'https://api.qrserver.com/v1/create-qr-code/?size=260x260&data=' + encodeURIComponent(JSON.stringify({userId:account.userId,key:key.cardKey,time:Date.now()}));
}
function pickAccount(db, key){
  return db.accounts.filter(a => a.enabled !== false && a.city === key.city && a.period === key.period && normalizeSaleRule(a.saleRule) !== '禁止售卖')
    .sort((a,b)=>String(a.lastUsedAt || '').localeCompare(String(b.lastUsedAt || '')))[0] || null;
}
function accountStats(accounts){
  const enabled = accounts.filter(a => a.enabled !== false);
  return {
    city: countBy(enabled, 'city', ['福州','广州','厦门']),
    status: { 未进馆: enabled.filter(a=>Number(a.inStatus||0)!==1).length, 已进馆: enabled.filter(a=>Number(a.inStatus||0)===1).length },
    period: countBy(enabled, 'period', ['标准','高峰期'])
  };
}
function filteredKeys(db, q){
  let keys=[...db.keys];
  const city=clean(q.city||''), period=clean(q.period||''), status=clean(q.status||''), keyword=clean(q.keyword||'').toLowerCase();
  if(city && city!=='全部') keys=keys.filter(k=>k.city===city);
  if(period && period!=='全部') keys=keys.filter(k=>k.period===period);
  if(keyword) keys=keys.filter(k=>String(k.cardKey).toLowerCase().includes(keyword));
  if(status && status!=='全部') keys=keys.filter(k=>keyStatus(k)===status);
  return keys.sort((a,b)=>Number(b.id)-Number(a.id));
}
function parseRows(buffer){
  const wb=XLSX.read(buffer,{type:'buffer',raw:false});
  const sh=wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sh,{header:1,defval:''});
}
function normalizeAccountRows(rows){
  if(!rows.length) return [];
  const first=rows[0].map(clean), low=first.map(x=>x.toLowerCase());
  const find=arr=>low.findIndex(x=>arr.includes(x));
  let start=0, idx={name:0,userId:1,token:2,city:3,period:4,remark:5};
  const ni=find(['名称','name','名字','备注']), ui=find(['id','用户id','userid','user_id','uid']), ti=find(['token','令牌','authorization','auth']);
  if(ni>=0 && ui>=0 && ti>=0){ start=1; idx={name:ni,userId:ui,token:ti,city:find(['城市','city']),period:find(['时段','period']),remark:find(['备注','remark'])}; }
  const out=[];
  for(let i=start;i<rows.length;i++){
    const r=rows[i].map(clean); const name=r[idx.name], userId=r[idx.userId], token=r[idx.token];
    if(!name || !userId || !token) continue;
    out.push({name,userId,token,city:idx.city>=0?normalizeCity(r[idx.city]):'未知',period:idx.period>=0?normalizePeriod(r[idx.period]):'标准',remark:idx.remark>=0?clean(r[idx.remark]):'',enabled:true,saleRule:'不限次数',inStatus:0,createdAt:nowISO(),updatedAt:nowISO()});
  }
  return out;
}

app.get('/admin',(req,res)=>res.sendFile(path.join(__dirname,'public','admin.html')));

app.post('/api/admin/login',(req,res)=>{
  const {username,password}=req.body||{};
  if(username!==ADMIN_USER || password!==ADMIN_PASS) return res.json({success:false,message:'账号或密码错误'});
  const db=loadDB(); const token=makeToken();
  db.sessions.push({token,createdAt:nowISO(),expiresAt:addHours(168)});
  saveDB(db); res.json({success:true,token});
});

app.get('/api/admin/overview', auth, (req,res)=>{
  const db=loadDB(); const keys=filteredKeys(db, req.query);
  res.json({success:true, accounts:db.accounts.sort((a,b)=>Number(b.id)-Number(a.id)), keys, logs:db.logs.slice().sort((a,b)=>Number(b.id)-Number(a.id)).slice(0,300), pendingTickets:db.pendingTickets.filter(p=>!p.paid), stats:{accounts:accountStats(db.accounts), keys:{all:{total:db.keys.length,unused:db.keys.filter(k=>keyStatus(k)==='未使用').length,used:db.keys.filter(k=>keyStatus(k)==='已使用').length}, city:countBy(db.keys,'city',['福州','广州','厦门']), period:countBy(db.keys,'period',['标准','高峰期'])}}});
});

app.post('/api/admin/accounts', auth, (req,res)=>{
  const {name,userId,token,city='未知',period='标准',remark='',saleRule='不限次数'}=req.body||{};
  if(!name || !userId || !token) return res.status(400).json({success:false,message:'名称、用户ID、Token 必填'});
  const db=loadDB(); let old=db.accounts.find(a=>String(a.userId)===String(userId));
  const data={name,userId:String(userId),token,city:normalizeCity(city),period:normalizePeriod(period),remark,saleRule:normalizeSaleRule(saleRule),enabled:true,inStatus:0,updatedAt:nowISO()};
  if(old) Object.assign(old,data); else db.accounts.push({...data,id:nextId(db.accounts),createdAt:nowISO()});
  saveDB(db); res.json({success:true});
});

app.post('/api/admin/accounts/import', auth, upload.single('file'), (req,res)=>{
  if(!req.file) return res.status(400).json({success:false,message:'请上传文件'});
  const db=loadDB(); const records=normalizeAccountRows(parseRows(req.file.buffer)); let count=0;
  for(const r of records){ const old=db.accounts.find(a=>String(a.userId)===String(r.userId)); if(old) Object.assign(old,r,{id:old.id,createdAt:old.createdAt,updatedAt:nowISO()}); else db.accounts.push({...r,id:nextId(db.accounts)}); count++; }
  saveDB(db); res.json({success:true,count});
});

app.patch('/api/admin/accounts/:id', auth, (req,res)=>{
  const db=loadDB(); const a=db.accounts.find(x=>Number(x.id)===Number(req.params.id));
  if(!a) return res.status(404).json({success:false,message:'账号不存在'});
  ['name','userId','token','city','period','remark','saleRule','enabled','inStatus'].forEach(k=>{ if(req.body[k]!==undefined) a[k]=req.body[k]; });
  a.city=normalizeCity(a.city); a.period=normalizePeriod(a.period); a.saleRule=normalizeSaleRule(a.saleRule); a.updatedAt=nowISO();
  saveDB(db); res.json({success:true,account:a});
});

app.delete('/api/admin/accounts/:id', auth, (req,res)=>{ const db=loadDB(); db.accounts=db.accounts.filter(a=>Number(a.id)!==Number(req.params.id)); saveDB(db); res.json({success:true}); });

app.post('/api/admin/keys/generate', auth, (req,res)=>{
  const db=loadDB(); const city=normalizeCity(req.body.city||'福州'), period=normalizePeriod(req.body.period||'标准');
  const count=Math.max(1,Math.min(500,Number(req.body.count||1))), validHours=Math.max(1,Number(req.body.validHours||1)), maxUses=Math.max(1,Number(req.body.maxUses||1));
  const keys=[];
  for(let i=0;i<count;i++){ let cardKey; do{cardKey=makeCardKey(city)}while(db.keys.some(k=>k.cardKey===cardKey)); const row={id:nextId(db.keys),cardKey,city,period,validHours,maxUses,usedCount:0,disabled:false,createdAt:nowISO(),expiresAt:addHours(validHours)}; db.keys.push(row); keys.push(row); }
  saveDB(db); res.json({success:true,keys});
});

app.patch('/api/admin/keys/:id', auth, (req,res)=>{
  const db=loadDB(); const k=db.keys.find(x=>Number(x.id)===Number(req.params.id));
  if(!k) return res.status(404).json({success:false,message:'卡密不存在'});
  if(req.body.disabled!==undefined) k.disabled=Boolean(req.body.disabled);
  if(req.body.addHours!==undefined) k.expiresAt=new Date(new Date(k.expiresAt||Date.now()).getTime()+Number(req.body.addHours)*3600*1000).toISOString();
  saveDB(db); res.json({success:true,key:k});
});
app.delete('/api/admin/keys/:id', auth, (req,res)=>{ const db=loadDB(); db.keys=db.keys.filter(k=>Number(k.id)!==Number(req.params.id)); saveDB(db); res.json({success:true}); });
app.post('/api/admin/keys/bulk-delete', auth, (req,res)=>{ const ids=new Set((req.body.ids||[]).map(Number)); const db=loadDB(); db.keys=db.keys.filter(k=>!ids.has(Number(k.id))); saveDB(db); res.json({success:true}); });
app.post('/api/admin/keys/bulk-disable', auth, (req,res)=>{ const ids=new Set((req.body.ids||[]).map(Number)); const db=loadDB(); db.keys.forEach(k=>{if(ids.has(Number(k.id))) k.disabled=true}); saveDB(db); res.json({success:true}); });

app.post('/api/redeem',(req,res)=>{
  const {cardKey,city,period}=req.body||{}; const db=loadDB(); const key=db.keys.find(k=>String(k.cardKey).toLowerCase()===String(cardKey||'').trim().toLowerCase());
  const log=(success,message,account=null)=>db.logs.push({id:nextId(db.logs),cardKey:cardKey||'',keyId:key?.id||null,accountId:account?.id||null,accountName:account?.name||'',city:city||'',period:period||'',success,message,createdAt:nowISO()});
  try{
    if(!cardKey || !city || !period) throw new Error('请选择地区、时段并输入卡密');
    if(!key) throw new Error('卡密不存在'); if(key.disabled) throw new Error('卡密已失效'); if(isExpired(key)) throw new Error('卡密已到期'); if(isUsed(key)) throw new Error('卡密已使用');
    if(key.city!==normalizeCity(city) || key.period!==normalizePeriod(period)) throw new Error('卡密不适用于当前地区或时段');
    const account=pickAccount(db,key); if(!account) throw new Error('当前地区/时段暂无可用号池');
    key.usedCount=Number(key.usedCount||0)+1; key.usedAt=nowISO(); account.lastUsedAt=nowISO();
    const qr=fakeQr(account,key); log(true,'核销成功',account); saveDB(db); res.json({success:true,qr,accountName:account.name,expiresAt:key.expiresAt});
  }catch(e){ log(false,e.message); saveDB(db); res.status(400).json({success:false,message:e.message}); }
});

app.get('/api/debug/list',(req,res)=>res.json(loadDB()));

app.listen(PORT,()=>{ console.log('运行成功：http://localhost:'+PORT); console.log('后台地址：http://localhost:'+PORT+'/admin'); });
