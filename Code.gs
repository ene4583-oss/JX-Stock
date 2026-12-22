function writeLock_(operation){
  const lock=LockService.getScriptLock()
  check_(lock.tryLock(30000),'系统正在处理其他操作，本次请求未执行。请稍后刷新再试。')
  const start=Date.now()
  console.info('库存写入锁已获取',operation)
  return {releaseLock(){
    lock.releaseLock()
    console.info('库存写入锁已释放',operation,Date.now()-start)
  }}
}

function ledgerHeader_() { return ['时间','操作人','动作','商品ID','商品','变动','操作后剩余库存','订单ID','订单数量','备注','数据','最低库存','人员变更','更新照片'] }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('JX Stock')
    .addItem('初始化', 'initializeStock')
    .addItem('重置管理员密码', 'resetAdminPassword_')
    .addItem('修复空流水表', 'repairEmptyLedger_')
    .addItem('分离记录并同步价钱表','splitSheets_')
    .addToUi()
}

function initializeStock() {
  const db = SpreadsheetApp.getActiveSpreadsheet()
  check_(db, '请从 Google 表格的扩展程序打开 Apps Script')
  const ui = SpreadsheetApp.getUi()
  const props = PropertiesService.getScriptProperties()
  if (props.getProperty('db') || db.getSheetByName('流水')) {
    ui.alert('已配置数据库或已有流水表，未修改任何数据。')
    return
  }
  const name = ui.prompt('首位管理员姓名', ui.ButtonSet.OK_CANCEL)
  if (name.getSelectedButton() !== ui.Button.OK) return
  const person = name.getResponseText().trim()
  const password = ui.prompt('设置管理员密码（不能为空，输入时可见）', ui.ButtonSet.OK_CANCEL)
  if (password.getSelectedButton() !== ui.Button.OK) return
  const pw = password.getResponseText()
  if (!person || person.length > 40 || !pw.trim()) {
    ui.alert('姓名需为 1–40 字，密码不能为空。请重新初始化。')
    return
  }
  const lock=writeLock_('初始化')
  try {
    check_(!props.getProperty('db') && !db.getSheetByName('流水'), '已有配置，请勿重复初始化')
    const sh = db.insertSheet('流水')
    sh.appendRow(ledgerHeader_())
    sh.setFrozenRows(1)
    sh.hideColumns(11)
    props.setProperties({db:db.getId(),key:Utilities.getUuid()+Utilities.getUuid()})
    props.setProperty('hash',digest_(pw))
    write_(sh,person,'初始化',null,0,null,{staff:[{id:Utilities.getUuid(),name:person}]})
    if(!db.getSheetByName('价钱表')&&!db.getSheetByName('人员记录'))arrangeSheets_(db,sh,props)
  } finally {
    lock.releaseLock()
  }
  ui.alert('初始化成功！已创建流水表，可以部署 Web 应用了。')
}

function loginBrand_(){
  const row=Number(PropertiesService.getScriptProperties().getProperty('brandRow'))
  if(!row)return {}
  const ledger=database_()
  const sh=ledger&&(linkedSheet_(ledger,'settingsId')||ledger)
  if(!sh||row>sh.getLastRow())return {}
  const brand=JSON.parse(sh.getRange(row,11).getValue()||'{}').brand
  return brand?{name:brand.name,logo:brand.logo}:{}
}

function doGet(e) {
  const brand=loginBrand_()
  const t = HtmlService.createTemplateFromFile('Index')
  t.brand=encodeURIComponent(JSON.stringify(brand))
  t.loginWords=encodeURIComponent(PropertiesService.getScriptProperties().getProperty('loginWords')||'[]')
  t.target = String(e.parameter.p || '').replace(/[^a-z0-9-]/gi,'')
  return t.evaluate().setTitle((brand.name||'JX Stock')+' · 库存管理').addMetaTag('viewport','width=device-width, initial-scale=1')
}

function check_(condition, message) {
  if (!condition) throw Error(message)
}
function digest_(pw) {
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(pw, PropertiesService.getScriptProperties().getProperty('key')))
}
function admin_(pw) {
  const props = PropertiesService.getScriptProperties()
  const until = Number(props.getProperty('until'))
  check_(!(until>Date.now() && until-Date.now()<=300000 && Number(props.getProperty('fails'))>=5),'密码错误过多，稍后再试')
  if (!pw || digest_(pw)!==props.getProperty('hash')) {
    const fails = until>Date.now()?Number(props.getProperty('fails'))+1:1
    props.setProperties({fails:String(fails),until:String(Date.now()+300000)})
    throw Error('管理员密码错误')
  }
  props.setProperty('fails','0')
}
function write_(sh,name,type,p,delta,o,data) {
  if(!p)sh=linkedSheet_(sh,'settingsId')||sh
  const safe = s=>s ? "'"+s : ''
  sh.appendRow([new Date(),safe(name),type,p?.id||'',safe(p?.name),delta,p?.qty??'',o?.id||'',o?.qty??'',safe(o?.note),JSON.stringify(data),p?.min??'',safe(data.person),data.p?.photo===undefined?'':'是'])
  SpreadsheetApp.flush()
}
function read_(sh,staffOnly=false) {
  check_(sh,'找不到流水表，请检查表格版本历史')
  const settings=staffOnly?null:linkedSheet_(sh,'settingsId')
  const rev=sh.getLastRow()+(settings?settings.getLastRow()-1:0)
  check_(rev>1,'流水表没有记录。曾有库存请先恢复版本历史；全新空表请用 JX Stock → 修复空流水表。')
  const s={products:[],orders:[],staff:[],rev}
  for(const [raw] of events_(sh).concat(settings?events_(settings):[])){
    if(!raw) continue
    let d
    try { d=JSON.parse(raw) } catch(e) { throw Error('流水表 K 列数据损坏，请检查版本历史') }
    if(staffOnly&&!d.staff)continue
    applyEvent_(s,d)

  }
  check_(s.staff.length,'缺少管理员记录，请检查流水表 K 列和版本历史')
  return s
}
// A successful append uses the same state transition as historical replay.
function applyEvent_(s,d){
  if(d.brand)s.brand=d.brand
  if(d.words)s.words=d.words
  if(d.tabs)s.tabs=d.tabs
  if(d.staff)s.staff=d.staff
  if(d.p){
    let p=s.products.find(x=>x.id===d.p.id)
    if(!p){p={};s.products.push(p)}
    Object.assign(p,d.p)
  }
  if(d.o){
    s.orders=s.orders.filter(x=>x.id!==d.o.id)
    if(!d.closed)s.orders.unshift(d.o)
  }
}
function number_(n,min=1) {
  check_(Number.isSafeInteger(n)&&n>=min&&n<=999999999,'数量超出范围或库存不足')
  return n
}
function label_(v) {
  check_(typeof v==='string'&&v.trim()&&v.length<=40,'名称需为 1–40 个字符')
  return v.trim()
}
function change_(sh,s,a) {
  const actor=s.staff.find(x=>x.id===a.actor)
  check_(actor,'请选择操作人员')
  const type=a.type
  const data={actor:actor.id}
  let p=s.products.find(x=>x.id===a.pid),o,delta=0
  if(['修改订单','删除订单','编辑商品','新增商品','删除商品','恢复商品','编辑公司资料','编辑界面文字','界面设置','人员设置','删除员工','更改密码'].includes(type)){
    admin_(a.password)
    check_(s.rev===a.rev,'数据已更新，请刷新后重试')
  }
  if(type==='编辑公司资料'){
    const logo=a.logo===undefined?(s.brand?.logo||''):a.logo
    check_(typeof logo==='string' && logo.length<44000 &&
      (!logo || /^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(logo)),'照片格式或大小错误')
    data.brand={name:label_(a.name),logo}
    p=null
  }else if(type==='编辑界面文字'){
    check_(Array.isArray(a.words)&&a.words.length<=180,'文字设置格式错误')
    data.words=a.words.map(pair=>{
      check_(Array.isArray(pair)&&pair.length===2&&pair.every(v=>typeof v==='string'&&v.trim()&&v.length<=150),'每项文字最多 150 字')
      return [pair[0],pair[1].trim()]
    })
    check_(JSON.stringify(data.words).length<40000,'文字设置过长')
    p=null
  }else if(type==='界面设置'){
    check_(Array.isArray(a.tabs)&&a.tabs.length===5,'标签数量错误')
    const used=new Set(), names=new Set()
    data.tabs=a.tabs.map(({id,name,hidden})=>{
      check_([0,1,2,3,4].includes(id)&&!used.has(id),'标签编号无效')
      name=label_(name)
      check_(name.length<=20&&!names.has(name),'标签名称不能重复或超过 20 字')
      check_(typeof hidden==='boolean'&&(!hidden||(id!==0&&id!==4)),'库存总览和设置必须保留')
      used.add(id)
      names.add(name)
      return {id,name,hidden}
    })
    p=null
  }else if(type==='人员设置'||type==='删除员工'){
    const staff=s.staff.map(x=>({...x}))
    const props=PropertiesService.getScriptProperties()
    const index=staff.findIndex(x=>x.id===a.id)
    check_(!a.id || index>0,'只能管理现有员工')
    const id=a.id||Utilities.getUuid()
    const key='employee:'+id
    if(type==='删除员工'){
      check_(index>0,'不可删除管理员')
      data.person=staff.splice(index,1)[0].name
      props.deleteProperty(key)
      props.deleteProperty('version:'+key)
    }else{
      const name=label_(a.name)
      check_(!staff.some(x=>x.id!==id&&x.name===name),'姓名已存在')
      if(!a.id || a.next){
        check_(typeof a.next==='string'&&a.next.trim(),'请设置员工密码')
        props.setProperties({[key]:employeeDigest_(id,a.next), ['version:'+key]:Utilities.getUuid()})
        CacheService.getScriptCache().remove('attempt:'+key)
        data.passwordChanged=true
      }
      if(a.id)staff[index].name=name
      else staff.push({id,name})
      data.person=name
    }
    data.employeeId=id
    data.staff=staff
    p=null
  }else if(type==='更改密码'){
    check_(typeof a.next==='string'&&a.next.trim(),'新密码不能为空')
    PropertiesService.getScriptProperties().setProperties({hash:digest_(a.next),'version:hash':Utilities.getUuid()})
    p=null
  }else if(type==='删除商品'||type==='恢复商品'){
    check_(p && !!p.archived===(type==='恢复商品'),'商品状态已变化，请刷新')
    if(type==='删除商品'){
      check_(!s.orders.some(o=>o.pid===p.id&&o.kind==='进货'),'请先处理该商品的待到货订单')
    }
    data.p={archived:type==='删除商品'}
  }else if(type==='新增商品'||type==='编辑商品'){
    if(type==='新增商品') p={id:Utilities.getUuid(),qty:0}
    check_(p,'找不到商品')
    delta=number_(a.qty,0)-p.qty
    p.name=label_(a.name)
    p.min=number_(a.min,0)
    data.p={name:p.name,min:p.min}
    if(a.price!==undefined){
      check_(typeof a.price==='string' && (a.price===''||/^\d{1,9}(?:\.\d{1,2})?$/.test(a.price)),'单价需为非负金额，最多两位小数')
      data.p.price=a.price===''?null:Number(a.price)
    }
    if(a.photo!==undefined){
      check_(typeof a.photo==='string'&&a.photo.length<44000&&(!a.photo||/^data:image\/jpeg;base64,[A-Za-z0-9+/=]+$/.test(a.photo)),'照片格式或大小错误')
      data.p.photo=a.photo
    }
  }else{
    if(['加货','取货','进货'].includes(type)){
      check_(p,'找不到商品')
      o={id:Utilities.getUuid(),pid:p.id,kind:type,by:actor.name,date:new Date().toISOString(),qty:number_(a.qty)}
      delta=type==='取货'?-o.qty:type==='加货'?o.qty:0
    }else{
      check_(['修改订单','删除订单','到货'].includes(type),'无效操作')
      o=s.orders.find(x=>x.id===a.id)
      check_(o&&a.version===o.version,'订单已变更或关闭，请刷新')
      p=s.products.find(x=>x.id===o.pid)
      data.closed=type!=='修改订单'
      if(type==='到货'){
        check_(o.kind==='进货','仅进货单可确认到货')
        delta=o.qty
      }else{
        const qty=data.closed?0:number_(a.qty)
        delta=(qty-o.qty)*(o.kind==='取货'?-1:o.kind==='加货'?1:0)
        if(!data.closed)o.qty=qty
      }
    }
    if(!data.closed){
      check_(typeof a.note==='string'&&a.note.length<=200,'备注最多 200 字')
      o.note=a.note
    }
    o.version=s.rev+1
    data.o=o
  }
  if(p){
    check_(!p.archived||type==='恢复商品','商品已删除，请先恢复商品')
    p.qty=number_(p.qty+delta,0)
    data.p={...data.p,id:p.id,qty:p.qty}
  }
  write_(sh,actor.name,type,p,delta,o,data)
  applyEvent_(s,data)
  s.rev++
  if(data.brand)PropertiesService.getScriptProperties().setProperty('brandRow',String((linkedSheet_(sh,'settingsId')||sh).getLastRow()))
  if(data.words){
    const keys=['JX Stock','登录库存系统','使用管理员或员工账号','姓名','密码','登录','正在登录…','姓名或密码错误，未设置密码请联系管理员','登录失败次数过多，请五分钟后再试','请重新登录']
    const map=new Map(data.words)
    PropertiesService.getScriptProperties().setProperty('loginWords',JSON.stringify(keys.filter(k=>map.has(k)).map(k=>[k,map.get(k)])))
  }
}
function employeeDigest_(id,password){
  const key=PropertiesService.getScriptProperties().getProperty('key')
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(password,key+':employee:'+id))
}
function database_(){
  const db=PropertiesService.getScriptProperties().getProperty('db')
  check_(db,'请先在 Google 表格点击 JX Stock → 初始化')
  return SpreadsheetApp.openById(db).getSheetByName('流水')
}
function login(name,password){
  // Read the staff list before taking any lock. Never wait for a stock writer.
  const account=label_(name)
  const ledger=database_()
  const s=read_(linkedSheet_(ledger,'settingsId')||ledger,true)
  const user=s.staff.find(x=>x.name===account)
  const admin=!!user && user===s.staff[0]
  const key=admin?'hash':'employee:'+user?.id
  const props=PropertiesService.getScriptProperties()
  const cache=CacheService.getScriptCache()
  const throttle='attempt:'+key
  // Capture the credential version before checking the password. A concurrent
  // reset invalidates this version instead of authorizing an old password.
  const version=props.getProperty('version:'+key)||'legacy'
  const hash=props.getProperty(key)
  const valid=user && hash && typeof password==='string' && password.trim() &&
    (admin?digest_(password):employeeDigest_(user.id,password))===hash
  // Only serialize the short attempt-counter update. No sheet I/O here.
  const counter=LockService.getUserLock()
  check_(counter.tryLock(3000),'登录请求繁忙，请稍后重试')
  try{
    const tries=Number(cache.get(throttle))
    check_(tries<5,'登录失败次数过多，请五分钟后再试')
    if(!valid){
      cache.put(throttle,String(tries+1),300)
      throw Error('姓名或密码错误，未设置密码请联系管理员')
    }
    cache.remove(throttle)
  }finally{counter.releaseLock()}
  check_((props.getProperty('version:'+key)||'legacy')===version &&
    props.getProperty(key)===hash,'账号已更新，请重新登录')
  const token=Utilities.getUuid()+Utilities.getUuid()
  cache.put('session:'+token,JSON.stringify({id:user.id,key,version,expires:Date.now()+21600000}),21600)
  return token
}
function logout(token){
  if(typeof token==='string')CacheService.getScriptCache().remove('session:'+token)
}
function stock(a,knownRev,token){
  // Polling never queues behind writes. Writes still serialize the full
  // authorization, stock validation and append sequence.
  const lock=a?writeLock_('重置密码'):null
  try{
    const props=PropertiesService.getScriptProperties()
    const session=typeof token==='string' && JSON.parse(CacheService.getScriptCache().get('session:'+token)||'null')
    check_(session && session.expires>Date.now() && props.getProperty(session.key) &&
      (props.getProperty('version:'+session.key)||'legacy')===session.version,'请重新登录')
    const sh=database_()
    if(!a && knownRev!=null && knownRev===revision_(sh))return null
    const s=read_(sh)
    check_(a || s.rev===revision_(sh),'数据正在更新，请稍后刷新')
    const me=s.staff.find(x=>x.id===session.id)
    check_(me,'请重新登录')
    const admin=me===s.staff[0] && session.key==='hash'
    if(a){
      check_(admin || ['加货','取货','进货'].includes(a.type),'仅管理员可操作')
      change_(sh,s,{...a,actor:me.id})
      if(['新增商品','编辑商品','恢复商品','删除商品'].includes(a.type)){
        try{
          const prices=linkedSheet_(sh,'pricesId')
          if(prices){priceTable_(prices,s.products);SpreadsheetApp.flush()}
        }catch(err){
          s.warning='商品已保存，价钱表同步失败，请从表格菜单重新同步'
        }
      }
    }
    if(!a){
      check_(CacheService.getScriptCache().get('session:'+token) && props.getProperty(session.key) &&
        (props.getProperty('version:'+session.key)||'legacy')===session.version,'请重新登录')
    }
    if(admin)s.archived=s.products.filter(p=>p.archived)
    s.products=s.products.filter(p=>!p.archived)
    if(!admin){
      s.orders=[]
      s.staff=[]
      if(s.tabs)s.tabs=s.tabs.filter(x=>x.id===0)
    }else{
      s.staff=s.staff.map((x,i)=>({...x,enabled:i===0||!!props.getProperty('employee:'+x.id)}))
    }
    return {...s,me:{id:me.id,name:me.name,admin},url:ScriptApp.getService().getUrl()}
  }finally{if(lock)lock.releaseLock()}
}
// Private Sheets menu callback, unavailable to google.script.run.
function resetAdminPassword_() {
  const db = SpreadsheetApp.getActiveSpreadsheet()
  const ui = SpreadsheetApp.getUi()
  const props = PropertiesService.getScriptProperties()
  const owner = db.getOwner()?.getEmail()
  if (!owner || owner !== Session.getActiveUser().getEmail() ||
      owner !== Session.getEffectiveUser().getEmail()) {
    ui.alert('无法确认表格所有者身份，请使用所有者账号。')
    return
  }
  const sh = db.getSheetByName('流水')
  if (!sh || db.getId() !== props.getProperty('db') || !props.getProperty('key')) {
    ui.alert('未找到匹配的库存配置，请检查是否打开了原始表格。')
    return
  }
  if(revision_(sh)<2) return ui.alert('流水表为空，请先检查版本历史或修复空流水表。')
  const first = ui.prompt('重置管理员密码', '请私下输入新密码，输入时可见。', ui.ButtonSet.OK_CANCEL)
  if (first.getSelectedButton() !== ui.Button.OK) return
  const pw = first.getResponseText()
  if (!pw.trim()) return ui.alert('密码不能为空，未作修改。')
  const second = ui.prompt('再次输入新密码（输入时可见）', ui.ButtonSet.OK_CANCEL)
  if (second.getSelectedButton() !== ui.Button.OK) return
  if (pw !== second.getResponseText()) return ui.alert('两次密码不一致，未作修改。')
  const lock=writeLock_('修复空表')
  try {
    const hash = digest_(pw)
    write_(sh,owner,'重置管理员密码',null,0,null,{actor:owner})
    CacheService.getScriptCache().remove('attempt:hash')
    props.setProperties({hash,'version:hash':Utilities.getUuid(),fails:'0',until:'0'})
  } finally {
    lock.releaseLock()
  }
  ui.alert('密码已重置。请刷新库存网站，使用新密码。')
}

// Only the bound spreadsheet owner may restore a missing initial account.
function repairEmptyLedger_(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  const ui=SpreadsheetApp.getUi()
  const props=PropertiesService.getScriptProperties()
  const sh=db.getSheetByName('流水')
  function verify(){
    const owner=db.getOwner()?.getEmail()
    check_(owner && owner===Session.getActiveUser().getEmail() &&
      owner===Session.getEffectiveUser().getEmail(),'仅表格所有者可修复')
    check_(sh && props.getProperty('db')===db.getId(),'请打开已绑定的原始流水表')
    check_(!props.getProperty("settingsId"),"已分表，请勿修复空流水")
    check_(sh.getLastRow()===0 || (sh.getLastRow()===1 &&
      sh.getRange(1,1).getValue()==='时间' && sh.getRange(1,11).getValue()==='数据'),
      '表格已有内容或表头不匹配，已停止修复。请检查版本历史。')
  }
  verify()
  if(ui.alert('仅适用于全新空表','如果曾有商品或订单，请取消并恢复版本历史。确认从零库存开始？',ui.ButtonSet.YES_NO)!==ui.Button.YES)return
  const input=ui.prompt('输入管理员登录姓名',ui.ButtonSet.OK_CANCEL)
  if(input.getSelectedButton()!==ui.Button.OK)return
  const name=label_(input.getResponseText())
  const lock=writeLock_('分表同步')
  try{
    verify()
    if(!sh.getLastRow())sh.appendRow(ledgerHeader_())
    if(!props.getProperty('key')){
      props.setProperty('key',Utilities.getUuid()+Utilities.getUuid())
      props.deleteProperty('hash')
    }
    write_(sh,name,'修复空流水表',null,0,null,{staff:[{id:Utilities.getUuid(),name}],actor:db.getOwner().getEmail()})
  }finally{lock.releaseLock()}
  ui.alert(props.getProperty('hash')?'已恢复管理员账号，请用原密码登录。':'请点击 JX Stock → 重置管理员密码 后登录。')
}

function linkedSheet_(sh,key){
  const id=PropertiesService.getScriptProperties().getProperty(key)
  if(!id)return null
  const sheet=sh.getParent().getSheets().find(x=>String(x.getSheetId())===id)
  check_(sheet,'找不到已绑定的工作表，请检查版本历史')
  return sheet
}
function revision_(sh){
  const settings=linkedSheet_(sh,'settingsId')
  return sh.getLastRow()+(settings?settings.getLastRow()-1:0)
}
function events_(sh){
  const count=sh.getLastRow()-1
  return count>0?sh.getRange(2,11,count,1).getValues():[]
}
function priceTable_(sheet,products){
  const values=products.filter(p=>!p.archived).map(p=>[
    "'"+p.name,p.price??'',p.id
  ])
  const old=sheet.getLastRow()
  if(values.length+1>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),values.length+1-sheet.getMaxRows())
  if(values.length){
    sheet.getRange(2,1,values.length,3).setValues(values)
    sheet.getRange(2,2,values.length,1).setNumberFormat('"RM" #,##0.00')
  }
  if(old>values.length+1)sheet.getRange(values.length+2,1,old-values.length-1,3).clearContent()
}
function splitSheets_(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  const ui=SpreadsheetApp.getUi()
  const props=PropertiesService.getScriptProperties()
  const owner=db.getOwner()?.getEmail()
  check_(owner && owner===Session.getActiveUser().getEmail() && owner===Session.getEffectiveUser().getEmail() && db.getId()===props.getProperty('db'),'请使用原表格所有者账号')
  const lock=writeLock_()
  try{
    arrangeSheets_(db,db.getSheetByName('流水'),props)
  }finally{lock.releaseLock()}
  ui.alert('价钱表已同步，人员和设置记录已分开。请在网站编辑商品价格。')
}
function arrangeSheets_(db,sh,props){
  const state=read_(sh)
  let settings=linkedSheet_(sh,'settingsId')
  let prices=linkedSheet_(sh,'pricesId')
  check_(prices||!db.getSheetByName('价钱表'),'已有同名价钱表，请先将原表改名')
  check_(settings||!db.getSheetByName('人员记录'),'已有同名人员记录，请先将原表改名')
  const moves=[]
  events_(sh).forEach(([raw],i)=>{
    if(!raw)return
    const event=JSON.parse(raw)
    if(!event.p&&!event.o)moves.push({row:i+2,raw,brand:!!event.brand})
  })
  if(moves.length)check_(sh.getLastColumn()<=14,'流水右侧有额外数据，请先备份并移走额外列')
  if(!prices){
    prices=db.insertSheet('价钱表')
    prices.appendRow(['商品名称','单价 (RM)','商品 ID'])
    prices.setFrozenRows(1)
    prices.setColumnWidth(1,240)
    prices.setColumnWidth(2,140)
    prices.setColumnWidth(3,310)
    props.setProperty('pricesId',String(prices.getSheetId()))
  }
  priceTable_(prices,state.products)
  if(!settings){
    check_(moves.length>0,'没有可迁移的人员记录')
    settings=db.insertSheet('人员记录')
    settings.appendRow(ledgerHeader_())
    settings.setFrozenRows(1)
    settings.hideColumns(11)
    if(moves.length+1>settings.getMaxRows())settings.insertRowsAfter(settings.getMaxRows(),moves.length+1-settings.getMaxRows())
    let brandRow=''
    moves.forEach(({row,brand},i)=>{
      sh.getRange(row,1,1,14).copyTo(settings.getRange(i+2,1,1,14),SpreadsheetApp.CopyPasteType.PASTE_VALUES,false)
      if(brand)brandRow=String(i+2)
    })
    SpreadsheetApp.flush()
    const copied=settings.getRange(2,1,moves.length,14).getValues()
    check_(moves.every(({row},i)=>JSON.stringify(copied[i])===JSON.stringify(sh.getRange(row,1,1,14).getValues()[0])),
      '复制检查失败，原流水保留')
    props.setProperties({settingsId:String(settings.getSheetId()),brandRow})
  }
  // A retry after an interruption may still find already copied rows.
  const saved=new Set(events_(settings).map(([raw])=>raw))
  check_(moves.every(x=>saved.has(x.raw)),'发现未同步的旧版流水，已停止清理')
  for(const {row} of moves.reverse())sh.deleteRow(row)
  SpreadsheetApp.flush()
}
