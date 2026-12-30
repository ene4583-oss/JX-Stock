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
    .addItem('Initialize inventory', 'initializeStock')
    .addItem('Reset admin password', 'resetAdminPassword_')
    .addItem('Repair empty ledger', 'repairEmptyLedger_')
    .addItem('Separate logs and sync prices','splitSheets_')
    .addItem('Match unit price format (RM)','formatUnitPrices')
    .addItem('Sync stock and activity log','syncReports_')
    .addItem('Use current price sheet and start auto-sync','startJXSync')
    .addItem('Renumber column C only (from 001)','resetProductID')
    .addItem('Renumber by row and sync','renumberPrices_')
    .addItem('Enable two-way price sheet sync','enablePriceSync_')
    .addItem('Import price sheet changes','importPriceChanges_')
    .addToUi()
}

function initializeStock() {
  const db = SpreadsheetApp.getActiveSpreadsheet()
  check_(db, '请从 Google 表格的扩展程序打开 Apps Script')
  const ui = SpreadsheetApp.getUi()
  const props = PropertiesService.getScriptProperties()
  if (props.getProperty('db') || db.getSheetByName('流水')) {
    ui.alert('Inventory is already configured or a ledger exists. Nothing changed.')
    return
  }
  const name = ui.prompt('First admin name', ui.ButtonSet.OK_CANCEL)
  if (name.getSelectedButton() !== ui.Button.OK) return
  const person = name.getResponseText().trim()
  const password = ui.prompt('Set an admin password. Required and visible as you type.', ui.ButtonSet.OK_CANCEL)
  if (password.getSelectedButton() !== ui.Button.OK) return
  const pw = password.getResponseText()
  if (!person || person.length > 40 || !pw.trim()) {
    ui.alert('Enter a name of 1–40 characters and a password. Run setup again.')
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
  ui.alert('Inventory initialized. You can now deploy the web app.')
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
  sh.appendRow([new Date(),safe(name),type,safe(p?.code),safe(p?.name),delta,p?.qty??'',o?.id||'',o?.qty??'',safe(o?.note),JSON.stringify(data),p?.min??'',safe(data.person),data.p?.photo===undefined?'':'是'])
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
// Ledger creation order includes archived items. Keep UUIDs for QR and order links.
function listedPrice_(p){return !p.archived&&!p.priceOmitted}
function nextIndex_(products){
  return products.reduce((n,p)=>p.retired&&p.archived?n:Math.max(n,Number(p.code)||0),0)
}
function productNumber_(index){return String(index+1).padStart(3,'0')}
function applyEvent_(s,d){
  if(d.brand)s.brand=d.brand
  if(d.words)s.words=d.words
  if(d.tabs)s.tabs=d.tabs
  if(d.staff)s.staff=d.staff
  if(d.p){
    let p=s.products.find(x=>x.id===d.p.id)
    if(!p){p={code:productNumber_(s.products.length)};s.products.push(p)}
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
    check_(Array.isArray(a.tabs)&&[5,6].includes(a.tabs.length),'标签数量错误')
    const used=new Set(), names=new Set()
    data.tabs=a.tabs.map(({id,name,hidden})=>{
      check_(id<a.tabs.length&&[0,1,2,3,4,5].includes(id)&&!used.has(id),'标签编号无效')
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
    if(type==='恢复商品'&&s.products.some(x=>!x.archived&&x.code===p.code))
      p.code=productNumber_(nextIndex_(s.products))
    data.p={archived:type==='删除商品',priceOmitted:false}
  }else if(type==='新增商品'||type==='编辑商品'){
    if(type==='新增商品') p={id:Utilities.getUuid(),code:productNumber_(nextIndex_(s.products)),qty:0}
    check_(p,'找不到商品')
    delta=number_(a.qty,0)-p.qty
    check_(typeof a.name==='string'&&a.name.trim(),'商品名称不能为空')
    p.name=a.name.trim()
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
    data.p={...data.p,id:p.id,code:p.code,qty:p.qty}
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
  return data.p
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
  const lock=a?writeLock_('库存或设置写入'):null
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
    if(!a&&knownRev==='history'){
      check_(admin,'仅管理员可操作')
      return operationHistory_(sh)
    }
    if(a){
      check_(admin || ['加货','取货','进货'].includes(a.type),'仅管理员可操作')
      if(['新增商品','编辑商品','删除商品','恢复商品','取货','进货','加货','到货','删除订单','修改订单'].includes(a.type)){
        checkPriceEdits_(linkedSheet_(sh,'pricesId'),s.products)
      }
      const changed=change_(sh,s,{...a,actor:me.id})
      if(changed){
        try{
          const prices=linkedSheet_(sh,'pricesId')
          if(prices)updatePriceStock_(prices,s.products,changed,a.type)
          const report=linkedSheet_(sh,'operationsId')
          if(report){
            const row=sh.getLastRow()
            const record=sh.getRange(row,1,1,11).getValues()[0]
            const photo=s.products.find(p=>p.id===changed.id)?.photo
            const dest=report.getLastRow()+1
            writeReport_(report,dest,[reportRow_(record,photo,changed.code)],row)
            if(photo)putPhoto_(report,dest,photo)
          }
          SpreadsheetApp.flush()
        }catch(err){
          console.warn('报表同步失败',String(err))
          s.warning='Saved. Do not submit again. Run Sync stock and activity log in Google Sheets.'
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
    ui.alert('Sign in as the spreadsheet owner.')
    return
  }
  const sh = db.getSheetByName('流水')
  if (!sh || db.getId() !== props.getProperty('db') || !props.getProperty('key')) {
    ui.alert('Inventory configuration not found. Open the original spreadsheet.')
    return
  }
  if(revision_(sh)<2) return ui.alert('The ledger is empty. Check version history or repair the empty ledger.')
  const first = ui.prompt('Reset admin password', 'Enter the new password privately. It will be visible.', ui.ButtonSet.OK_CANCEL)
  if (first.getSelectedButton() !== ui.Button.OK) return
  const pw = first.getResponseText()
  if (!pw.trim()) return ui.alert('Password required. Nothing changed.')
  const second = ui.prompt('Repeat the new password. It will be visible.', ui.ButtonSet.OK_CANCEL)
  if (second.getSelectedButton() !== ui.Button.OK) return
  if (pw !== second.getResponseText()) return ui.alert('Passwords did not match. Nothing changed.')
  const lock=writeLock_('重置密码')
  try {
    const hash = digest_(pw)
    write_(sh,owner,'重置管理员密码',null,0,null,{actor:owner})
    CacheService.getScriptCache().remove('attempt:hash')
    props.setProperties({hash,'version:hash':Utilities.getUuid(),fails:'0',until:'0'})
  } finally {
    lock.releaseLock()
  }
  ui.alert('Password reset. Refresh the website and sign in with your new password.')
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
  if(ui.alert('New empty spreadsheets only','If you previously had stock or orders, cancel and restore version history. Start with zero stock?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return
  const input=ui.prompt('Admin login name',ui.ButtonSet.OK_CANCEL)
  if(input.getSelectedButton()!==ui.Button.OK)return
  const name=label_(input.getResponseText())
  const lock=writeLock_('修复空表')
  try{
    verify()
    if(!sh.getLastRow())sh.appendRow(ledgerHeader_())
    if(!props.getProperty('key')){
      props.setProperty('key',Utilities.getUuid()+Utilities.getUuid())
      props.deleteProperty('hash')
    }
    write_(sh,name,'修复空流水表',null,0,null,{staff:[{id:Utilities.getUuid(),name}],actor:db.getOwner().getEmail()})
  }finally{lock.releaseLock()}
  ui.alert(props.getProperty('hash')?'Admin restored. Sign in with the existing password.':'Choose JX Stock → Reset admin password before signing in.')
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
function unitPriceFormat_(sheet){
  const count=sheet.getLastRow()-1
  if(count<1)return null
  const index=sheet.getRange(2,2,count,1).getValues()
    .findIndex(([price])=>typeof price==='number'&&Number.isFinite(price))
  return index<0?null:sheet.getRange(index+2,2).getNumberFormat()
}
function formatUnitPrices() {
  const db=SpreadsheetApp.getActiveSpreadsheet()
  priceOwner_(db)
  const sheet=db.getSheetByName('价钱表')
  check_(sheet,'找不到价钱表')
  const format=unitPriceFormat_(sheet)
  check_(format,'请先在单价 (RM) 栏填写一笔数字价格，并设置好显示格式')
  sheet.getRange(2,2,sheet.getMaxRows()-1,1).setNumberFormat(format)
  db.toast('Column B now matches the first numeric price. Values are unchanged.','JX Stock',6)
}
function priceTable_(sheet,products){
  const format=unitPriceFormat_(sheet)||'"RM" #,##0.00'

  const values=products.filter(listedPrice_).sort((a,b)=>Number(a.code)-Number(b.code)).map(p=>[
    "'"+p.name,p.price??'',p.code,p.qty
  ])
  const heading=sheet.getRange(1,4).getValue()
  if(!heading){
    check_(sheet.getLastColumn()<4,'价钱表 D 栏已有资料，请先移走')
    sheet.getRange(1,4).setValue('当前库存')
  }else check_(heading==='当前库存','价钱表 D 栏已有资料，请先移走')
  const old=sheet.getLastRow()
  if(values.length+1>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),values.length+1-sheet.getMaxRows())
  if(values.length){
    sheet.getRange(2,3,values.length,1).setNumberFormat('@')
    sheet.getRange(2,1,values.length,4).setValues(values)
    sheet.getRange(2,2,sheet.getMaxRows()-1,1).setNumberFormat(format)
  }
  if(old>values.length+1)sheet.getRange(values.length+2,1,old-values.length-1,4).clearContent()
  const tableId=PropertiesService.getScriptProperties().getProperty('nativePriceTable')
  if(tableId && typeof Sheets!=='undefined' && old!==values.length+1){
    SpreadsheetApp.flush()
    try{
      resizePrices_(sheet,tableId,values.length+1)
    }catch(err){console.warn('请重新同步价钱表范围',String(err))}
  }
}
function splitSheets_(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  const ui=SpreadsheetApp.getUi()
  const props=PropertiesService.getScriptProperties()
  const owner=db.getOwner()?.getEmail()
  check_(owner && owner===Session.getActiveUser().getEmail() && owner===Session.getEffectiveUser().getEmail() && db.getId()===props.getProperty('db'),'请使用原表格所有者账号')
  const lock=writeLock_('分表同步')
  try{
    arrangeSheets_(db,db.getSheetByName('流水'),props)
  }finally{lock.releaseLock()}
  ui.alert('Logs separated. Run Sync stock and activity log to backfill history.')
}
function arrangeSheets_(db,sh,props){
  const state=read_(sh)
  let settings=linkedSheet_(sh,'settingsId')
  let prices=linkedSheet_(sh,'pricesId')
  const priorPrices=db.getSheetByName('价钱表')
  const priorStaff=db.getSheetByName('人员记录')
  check_(prices||!priorPrices?.getLastRow(),'已有未绑定的价钱表，请先将原表改名保留，再同步')
  const moves=[]
  events_(sh).forEach(([raw],i)=>{
    if(!raw)return
    const event=JSON.parse(raw)
    if(!event.p&&!event.o)moves.push({row:i+2,raw,brand:!!event.brand})
  })
  if(moves.length)check_(sh.getLastColumn()<=14,'流水右侧有额外数据，请先备份并移走额外列')
  // A previous copy may have stopped before the sheet ID was saved.
  let resume=0
  if(!settings&&priorStaff?.getLastRow()){
    resume=priorStaff.getLastRow()-1
    const header=priorStaff.getRange(1,1,1,14).getValues()[0]
    check_(JSON.stringify(header)===JSON.stringify(ledgerHeader_()) &&
      resume<=moves.length && events_(priorStaff).every(([raw],i)=>raw===moves[i].raw),
      '人员记录与流水不匹配，未覆盖原表。请先检查表格版本历史')
  }
  if(!prices){
    prices=priorPrices||db.insertSheet('价钱表')
    prices.appendRow(['商品名称','单价 (RM)','商品 ID','当前库存'])
    prices.setFrozenRows(1)
    prices.setColumnWidth(1,240)
    prices.setColumnWidth(2,140)
    prices.setColumnWidth(3,310)
    props.setProperty('pricesId',String(prices.getSheetId()))
    if(!prices.getFilter()){
      prices.getRange(1,1,prices.getMaxRows(),4).createFilter()
      props.setProperty('priceFilter',String(prices.getSheetId()))
    }
  }
  checkPriceEdits_(prices,state.products)
  priceTable_(prices,state.products)
  if(!settings){
    check_(moves.length>0,'没有可迁移的人员记录')
    settings=priorStaff||db.insertSheet('人员记录')
    if(!settings.getLastRow())settings.appendRow(ledgerHeader_())
    settings.setFrozenRows(1)
    settings.hideColumns(11)
    if(moves.length+1>settings.getMaxRows())settings.insertRowsAfter(settings.getMaxRows(),moves.length+1-settings.getMaxRows())
    let brandRow=''
    moves.forEach(({row,brand},i)=>{
      if(i>=resume)sh.getRange(row,1,1,14).copyTo(settings.getRange(i+2,1,1,14),SpreadsheetApp.CopyPasteType.PASTE_VALUES,false)
      if(brand)brandRow=String(i+2)
    })
    // PASTE_VALUES can leave dates formatted as serial numbers.
    settings.getRange(2,1,moves.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss')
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
  if(!props.getProperty('operationsId')&&!db.getSheetByName('操作记录'))operationSheet_(sh)
  SpreadsheetApp.flush()
}

// Only a newly created report needs a full historical backfill.
function operationSheet_(sh){
  const existing=linkedSheet_(sh,'operationsId')
  if(existing)return existing
  const db=sh.getParent()
  const prior=db.getSheetByName('操作记录')
  check_(!prior?.getLastRow(),'已有未绑定的操作记录，请先将原表改名保留，再同步')
  const report=prior||db.insertSheet('操作记录')
  report.appendRow(['时间','操作人','操作','商品名称','照片','本次数量','库存变动','操作后库存','备注','订单 ID','商品 ID'])
  report.setFrozenRows(1)
  report.getRange(1,1,1,11).setBackground('#16233b').setFontColor('#ffffff').setFontWeight('bold')
  ;[165,105,140,210,86,96,96,110,200,280,280].forEach((w,i)=>report.setColumnWidth(i+1,w))
  PropertiesService.getScriptProperties().setProperties({operationsId:String(report.getSheetId()),reportThrough:'1',reportGaps:'[]'})
  return report
}

function reportRow_(row,photo,code){
  const [time,by,type,pid,name,delta,qty,orderId,amount,note,raw]=row
  const event=JSON.parse(raw||'{}')
  const kind=event.o?.kind
  const label=k=>k==='进货'?'订货':k==='加货'?'加货（进货）':k
  const operation=kind&&['修改订单','删除订单'].includes(type)?type+' · '+label(kind):label(type)
  const text=value=>value?"'"+value:''
  return [time,text(by),operation,text(name),photo?'':'无照片',amount===''?Math.abs(delta):amount,
    delta,qty,text(note),orderId,code||pid]
}

function putPhoto_(sheet,row,photo){
  const bytes=Utilities.base64Decode(photo.split(',')[1])
  const blob=Utilities.newBlob(bytes,'image/jpeg','product.jpg')
  const image=sheet.insertImage(blob,5,row,4,4)
  const width=image.getInherentWidth()||60
  const height=image.getInherentHeight()||60
  const scale=Math.min(76/width,56/height)
  image.setWidth(Math.max(1,Math.round(width*scale)))
  image.setHeight(Math.max(1,Math.round(height*scale)))
}

// Column L ties a movable report row to the append-only ledger.
function writeReport_(report,start,rows,source){
  if(report.getLastColumn()<12){
    report.getRange(1,12).setValue('JX event')
    report.hideColumns(12)
  }
  const keyed=report.getRange(1,12).getValue()==='JX event'
  if(keyed)rows=rows.map((row,i)=>[...row.slice(0,11),row[11]??source+i])

  const last=start+rows.length-1
  if(last>report.getMaxRows())report.insertRowsAfter(report.getMaxRows(),last-report.getMaxRows())
  report.getRange(start,11,rows.length,1).setNumberFormat('@')
  report.getRange(start,1,rows.length,keyed?12:11).setValues(keyed?rows:rows.map(r=>r.slice(0,11)))
  report.getRange(start,1,rows.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss')
  SpreadsheetApp.flush()
  const props=PropertiesService.getScriptProperties()
  const through=Number(props.getProperty('reportThrough')||source-1)
  if(source>through){
    const gaps=JSON.parse(props.getProperty('reportGaps')||'[]')
    if(source>through+1)gaps.push([through+1,source-1])
    props.setProperties({reportThrough:String(source+rows.length-1),reportGaps:JSON.stringify(gaps)})
  }
  report.setRowHeights(start,rows.length,64)
}

// Run from the spreadsheet menu. Only the text snapshot holds the stock lock.
// Images use the immutable history after releasing that lock.
function syncReports_(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  const props=PropertiesService.getScriptProperties()
  const owner=db.getOwner()?.getEmail()
  check_(owner&&owner===Session.getActiveUser().getEmail()&&owner===Session.getEffectiveUser().getEmail()&&db.getId()===props.getProperty('db'),'请使用原表格所有者账号')
  const gate=LockService.getDocumentLock()
  check_(gate&&gate.tryLock(1000),'已有报表同步正在运行')
  let message
  try{
    const lock=writeLock_('同步报表')
    let report,prices
    const photos=[]
    try{
      const sh=database_()
      if(!props.getProperty('pricesId')||!props.getProperty('settingsId')){
        arrangeSheets_(db,sh,props)
      }
      prices=linkedSheet_(sh,'pricesId')
      report=operationSheet_(sh)
      const state=read_(sh)
      checkPriceEdits_(prices,state.products)
      priceTable_(prices,state.products)
      const count=sh.getLastRow()-1
      const codes=new Map(state.products.map(p=>[p.id,p.code]))
      const images=new Map()
      if(count){
        const ledger=sh.getRange(2,1,count,11).getValues()
        const visible=reportPositions_(report,ledger)
        const through=Number(props.getProperty('reportThrough')||count+1)
        const gaps=JSON.parse(props.getProperty('reportGaps')||'[]')
        const extra=[]
        const dest=report.getLastRow()+1
        ledger.forEach((row,i)=>{
          const p=JSON.parse(row[10]||'{}').p
          if(p?.photo!==undefined)images.set(p.id,p.photo)
          const photo=images.get(p?.id)
          let position=visible.get(i+2)
          if(!position&&(i+2>through||gaps.some(([from,to])=>i+2>=from&&i+2<=to))){
            position=dest+extra.length
            extra.push([...reportRow_(row,photo,codes.get(p?.id)),i+2])
          }
          if(position&&photo)photos.push({row:position,photo})
        })
        if(extra.length)writeReport_(report,dest,extra,through+1)
        props.setProperties({reportThrough:String(count+1),reportGaps:'[]'})
      }
      SpreadsheetApp.flush()
    }finally{lock.releaseLock()}
    const formatMessage=formatPrices_(prices)
    const present=new Set(report.getImages().map(img=>img.getAnchorCell().getRow()))
    const missing=photos.filter(x=>!present.has(x.row))
    const deadline=Date.now()+150000
    let done=0
    for(const {row,photo} of missing){
      if(Date.now()>deadline)break
      putPhoto_(report,row,photo)
      done++
    }
    message=done===missing.length?'Stock and activity log synced. '+formatMessage:'Remaining photos: '+(missing.length-done)+'. Run Sync stock and activity log again.'
  }finally{gate.releaseLock()}
  SpreadsheetApp.getUi().alert(message)
}

// Normal stock movements only need one cell, even if the price list is sorted.
function updatePriceStock_(sheet,products,change,type){
  if(products.some(p=>p.id===change.id&&p.priceOmitted))return
  const count=sheet.getLastRow()-1
  if(!['新增商品','编辑商品','删除商品','恢复商品'].includes(type) &&
      count>0 && sheet.getRange(1,4).getValue()==='当前库存'){
    const index=sheet.getRange(2,3,count,1).getValues().findIndex(([id])=>String(id).trim().padStart(3,'0')===change.code)
    if(index>=0){
      sheet.getRange(index+2,4).setValue(change.qty)
      return
    }
  }
  priceTable_(sheet,products)
}

function resizePrices_(sheet,tableId,end){
  const range={sheetId:sheet.getSheetId(),startRowIndex:0,endRowIndex:Math.max(2,end),startColumnIndex:0,endColumnIndex:4}
  Sheets.Spreadsheets.batchUpdate({requests:[{updateTable:{table:{tableId,range},fields:'range'}}]},sheet.getParent().getId())
}

function formatPrices_(sheet){
  const height=sheet.getMaxRows()
  const header=sheet.getRange(1,1,1,4)
  header.setBackground('#116451').setFontColor('#ffffff').setFontWeight('bold')
  sheet.setRowHeight(1,36)
  sheet.setColumnWidth(4,130)
  sheet.setFrozenRows(1)
  const body=sheet.getRange(2,1,height-1,4)
  const customFormula='=ISEVEN(ROW())'
  const rules=sheet.getConditionalFormatRules()
  const striped=rules.some(rule=>rule.getBooleanCondition()?.getCriteriaValues()[0]===customFormula)
  if(!striped){
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(customFormula)
      .setBackground('#eaf6f1').setRanges([body]).build())
    sheet.setConditionalFormatRules(rules)
  }
  const props=PropertiesService.getScriptProperties()
  const id=String(sheet.getSheetId())
  const current=sheet.getFilter()
  if(typeof Sheets!=='undefined'){
    try{
      SpreadsheetApp.flush()
      const dbId=sheet.getParent().getId()
      const info=Sheets.Spreadsheets.get(dbId,{fields:'sheets(properties(sheetId),tables(tableId,name,range))'})
      const tables=info.sheets.find(x=>x.properties.sheetId===sheet.getSheetId())?.tables||[]
      const existing=tables.find(t=>!t.range.startColumnIndex&&!t.range.startRowIndex&&t.range.endColumnIndex===4)
      if(existing){
        props.setProperty('nativePriceTable',existing.tableId)
        if(existing.range.endRowIndex!==Math.max(2,sheet.getLastRow()))resizePrices_(sheet,existing.tableId,sheet.getLastRow())
        return 'Using the existing Google Sheets table.'
      }
      if(!tables.length&&(!current||props.getProperty('priceFilter')===id)){
        if(current)current.remove()
        SpreadsheetApp.flush()
        const range={sheetId:sheet.getSheetId(),startRowIndex:0,endRowIndex:Math.max(2,sheet.getLastRow()),startColumnIndex:0,endColumnIndex:4}
        const result=Sheets.Spreadsheets.batchUpdate({requests:[{addTable:{table:{name:'JX_Prices',range}}}]},dbId)
        const added=result.replies?.[0]?.addTable?.table
        if(added)props.setProperty('nativePriceTable',added.tableId)
        props.deleteProperty('priceFilter')
        return 'Created a Google Sheets table.'
      }
    }catch(err){console.warn('无法自动创建原生表格',String(err))}
  }
  if(!sheet.getFilter()){
    sheet.getRange(1,1,height,4).createFilter()
    props.setProperty('priceFilter',id)
  }
  return 'Price formatting and filters applied.'
}


// Installed by the spreadsheet owner. No public RPC can invoke these handlers.
function priceOwner_(db,user){
  const owner=db.getOwner()?.getEmail()
  const email=user?.getEmail()||Session.getActiveUser().getEmail()
  check_(owner && owner===email && owner===Session.getEffectiveUser().getEmail() &&
    db.getId()===PropertiesService.getScriptProperties().getProperty('db'),
    '无法确认表格所有者，请由所有者在 JX Stock 菜单点击「导入价钱表变更」')
  return owner
}
function startJXSync() {
  enablePriceSync_('current')
}
function renumberPrices_(){enablePriceSync_(true)}
function enablePriceSync_(renumber=false){
  const db=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi()
  priceOwner_(db)
  if(PropertiesService.getScriptProperties().getProperty('sheetOnlyCodes'))renumber='current'
  const answer=ui.alert(renumber==='current'?'Use current price sheet and start auto-sync':renumber?'Renumber by row and sync':'Enable two-way price sheet sync',
    renumber==='current'?'Renumber from 001 in row order. Products match by name. Duplicates match by old ID order, so check QR codes. Unlisted products are archived unless awaiting delivery. Blank B clears price. Blank D keeps existing stock or sets new items to zero. Back up first. Continue?':
    renumber?'Renumber from 001 by name and row order. New names create products. Blank B clears prices. D sets stock. Unlisted products remain on the website. Two-way sync will start. Back up first. Continue?':
    'Import products, names, prices and actual stock from column D. Only trusted admins should have edit access. Continue?',ui.ButtonSet.YES_NO)
  if(answer!==ui.Button.YES)return
  const installed=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='priceEdited_'&&t.getTriggerSourceId()===db.getId())
  if(!installed)ScriptApp.newTrigger('priceEdited_').forSpreadsheet(db).onEdit().create()
  const message=importPrices_(db,null,renumber,true)
  PropertiesService.getScriptProperties().setProperty('priceSync','on')
  ui.alert('Two-way sync enabled. '+message)
}
function importPriceChanges_(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  priceOwner_(db)
  const ui=SpreadsheetApp.getUi()
  if(ui.alert('Import price sheet changes','Apply all price sheet changes, including stock counts?',ui.ButtonSet.YES_NO)===ui.Button.YES)
    ui.alert(importPrices_(db))
}
function priceEdited_(e){
  const props=PropertiesService.getScriptProperties()
  if(!e?.range||props.getProperty('priceSync')!=='on'||e.range.getColumn()>4||
     String(e.range.getSheet().getSheetId())!==props.getProperty('pricesId'))return
  try{
    priceOwner_(e.source,e.user)
    check_(e.range.getRow()>1,'请保留第一行表头')
    e.source.toast(importPrices_(e.source,e.range),'JX Stock',6)
  }catch(err){
    e.source.toast(err.message,'JX Stock · Check sync status',15)
    throw err
  }
}
function priceSnapshot_(sheet){
  const count=sheet.getLastRow()-1
  if(count<1)return []
  const range=sheet.getRange(2,1,count,4)
  const formulas=range.getFormulas()
  return range.getValues().map((cells,i)=>{
    const [name,price,code,qty]=cells
    return {row:i+2,name,price,rawCode:code,code:code===''?'':String(code).trim().padStart(3,'0'),qty,
      formula:formulas[i].some(Boolean),blank:cells.every(v=>String(v).trim()==='')}
  })
}
function checkPriceEdits_(sheet,products){
  check_(!PropertiesService.getScriptProperties().getProperty('sheetOnlyCodes'),'价钱表已单独编号，请先核对网站商品对应关系再恢复同步')
  if(!sheet||PropertiesService.getScriptProperties().getProperty('priceSync')!=='on')return
  const active=new Map(products.filter(listedPrice_).map(p=>[p.code,p]))
  const warning='价钱表有未同步的变更，请等待同步或由所有者点击「导入价钱表变更」'
  for(const row of priceSnapshot_(sheet)){
    if(row.blank)continue
    const p=active.get(row.code)
    check_(p&&!row.formula&&String(row.name).trim()===p.name&&
      (row.price===''?null:Number(row.price))===(p.price??null)&&row.qty!==''&&Number(row.qty)===p.qty,warning)
    active.delete(row.code)
  }
  check_(!active.size,warning)
}
function planPriceChanges_(rows,products,first,last,renumber=false,orders=[]){
  const current=renumber==='current'
  const active=new Map(products.filter(listedPrice_).map(p=>[p.code,p]))
  const seen=new Set(),changes=[]
  const key=name=>String(name).trim().normalize('NFKC').toLowerCase()
  const names=new Map(),used=new Set()
  let next=renumber?0:nextIndex_(products)
  if(renumber){
    check_(rows.some(r=>!r.blank),'价钱表为空，未重新编号')
    for(const p of products){
      if(p.archived)continue
      const k=key(p.name)
      if(!names.has(k))names.set(k,[])
      names.get(k).push(p)
    }
    if(current)for(const group of names.values())
      group.sort((a,b)=>Number(a.code)-Number(b.code))
  }else{
    for(const r of rows){
      if(!r.code)continue
      check_(active.has(r.code)&&!seen.has(r.code),'第 '+r.row+' 行商品编号无效或重复，请还原 C 栏')
      seen.add(r.code)
    }
    check_(seen.size===active.size,'编号缺失。若价钱表已是最新，请用 JX Stock → 按价钱表顺序重新编号并同步')
  }
  for(const r of rows){
    if(r.row<first||r.row>last||r.blank)continue
    let old=active.get(r.code)
    const prefix='第 '+r.row+' 行：'
    check_(!r.formula,prefix+'请粘贴数值，不支持公式')
    const name=String(r.name).trim()
    check_(name,prefix+'A 栏缺少商品名称，请补上名称或清空该行 A 至 D 栏')
    if(renumber){
      const matches=names.get(key(name))||[]
      if(current){
        old=matches.shift()
        if(old)used.add(old.id)
      }else{
      old=matches.length===1?matches[0]:matches.find(p=>p.code===r.code)
      check_(!matches.length||old&&!used.has(old.id),prefix+'同名商品无法区分，请核对名称及原编号')
      if(!old){
        check_(!seen.has(key(name)),prefix+'新增商品重名，请加上规格区分')
        seen.add(key(name))
      }else used.add(old.id)
      }
    }
    const price=r.price===''?null:Number(r.price)
    check_(price===null||/^\d{1,9}(?:\.\d{1,2})?$/.test(String(r.price)),prefix+'单价应为非负金额，最多两位小数')
    check_(((renumber||!old)&&r.qty==='')||/^\d{1,9}$/.test(String(r.qty)),prefix+'库存需填非负整数，清零请输入 0')
    const qty=r.qty===''?(old?.qty??0):Number(r.qty)
    const code=renumber?productNumber_(next++):(old?.code||productNumber_(next++))
    if(old&&!old.priceOmitted&&old.code===code&&r.code===code&&(!renumber||r.rawCode===code)&&r.qty!==''&&
       old.name===name&&old.qty===qty&&(old.price??null)===price)continue
    const p={id:old?.id||Utilities.getUuid(),code,name,price,qty,min:old?.min??0,priceOmitted:false}
    changes.push({p,old,row:r.row,delta:qty-(old?.qty??0),fillQty:r.qty===''})
  }
  if(renumber){
    for(const old of products){
      if(old.archived||used.has(old.id))continue
      if(current&&!orders.some(o=>o.pid===old.id&&o.kind==='进货')){
        const p={id:old.id,code:old.code,name:old.name,qty:old.qty,min:old.min,archived:true,retired:true}
        changes.push({old,p,delta:0})
        continue
      }
      const code=productNumber_(next++)
      if(old.priceOmitted&&old.code===code)continue
      const p={id:old.id,code,name:old.name,qty:old.qty,min:old.min,priceOmitted:true}
      changes.push({old,p,delta:0})
    }
  }
  return changes
}
function ensureRows_(sheet,last){
  const max=sheet.getMaxRows()
  if(last>max)sheet.insertRowsAfter(max,last-max)
}
function importPrices_(db,range,renumber=false,resume=false){
  const owner=db.getOwner().getEmail()
  const lock=writeLock_('价钱表录入')
  try{
    check_(renumber==='current'||!PropertiesService.getScriptProperties().getProperty('sheetOnlyCodes'),'自动导入已暂停，请先核对商品编号')
    const sh=db.getSheetByName('流水')
    const sheet=linkedSheet_(sh,'pricesId')
    check_(sheet&&sheet.getRange(1,4).getValue()==='当前库存','请先检查绑定的价钱表及 D 栏表头')
    const state=read_(sh)
    const rows=priceSnapshot_(sheet)
    const changes=planPriceChanges_(rows,state.products,range?.getRow()??2,range?.getLastRow()??Infinity,renumber,state.orders)
    if(!changes.length){
      if(resume)PropertiesService.getScriptProperties().deleteProperty('sheetOnlyCodes')
      return 'No changes to import.'
    }
    const start=sh.getLastRow()+1
    const time=new Date()
    const records=changes.map(({old,p,delta})=>[
      time,"'"+owner,p.archived?'删除商品':old?'编辑商品':'新增商品',"'"+p.code,"'"+p.name,delta,p.qty,'','','价钱表录入',
      JSON.stringify({actor:owner,source:'价钱表',p}),p.min,'',''
    ])
    ensureRows_(sh,start+records.length-1)
    check_(JSON.stringify(priceSnapshot_(sheet))===JSON.stringify(rows),'价钱表正在修改，请完成后点击「导入价钱表变更」')
    sh.getRange(start,1,records.length,14).setValues(records)
    SpreadsheetApp.flush()
    // Only write generated fields; do not rewrite user input or reorder the table.
    const additions=changes.filter(c=>!c.old)
    const fields=changes.filter(c=>c.row&&(renumber||!c.old))
    for(let i=0;i<fields.length;){
      let end=i+1
      while(end<fields.length&&fields[end].row===fields[end-1].row+1)end++
      const block=fields.slice(i,end)
      const codes=sheet.getRange(block[0].row,3,block.length,1)
      codes.setNumberFormat('@')
      codes.setValues(block.map(c=>[c.p.code]))
      i=end
    }
    const empty=fields.filter(c=>c.fillQty&&!c.p.qty).map(c=>'D'+c.row)
    if(empty.length)sheet.getRangeList(empty).setValue(0)

    for(const c of fields)if(c.fillQty&&c.p.qty)sheet.getRange(c.row,4).setValue(c.p.qty)
    SpreadsheetApp.flush()
    if(resume)PropertiesService.getScriptProperties().deleteProperty("sheetOnlyCodes")
    try{
      if(fields.length){
        const format=unitPriceFormat_(sheet)
        if(format)sheet.getRange(2,2,sheet.getMaxRows()-1,1).setNumberFormat(format)
      }
      const report=linkedSheet_(sh,'operationsId')
      if(report){
        const saved=sh.getRange(start,1,records.length,14).getValues()
        const dest=report.getLastRow()+1
        writeReport_(report,dest,saved.map((row,i)=>reportRow_(row,changes[i].old?.photo,changes[i].p.code)),start)
        const deadline=Date.now()+5000
        changes.forEach(({old},i)=>{
          if(!old?.photo)return
          check_(Date.now()<deadline,'稍后补齐照片')
          putPhoto_(report,dest+i,old.photo)
        })
      }
      const native=PropertiesService.getScriptProperties().getProperty('nativePriceTable')
      if(additions.length&&native&&typeof Sheets!=='undefined')resizePrices_(sheet,native,sheet.getLastRow())
      SpreadsheetApp.flush()
    }catch(err){
      console.warn(String(err))
      return 'Products saved. Run Sync stock and activity log to complete reports.'
    }
    return 'Products added: '+additions.length+'. Updated: '+(changes.length-additions.length)+'.'
  }finally{lock.releaseLock()}
}

// Sheet-only numbering. Never replay or match products against the ledger here.
function resetProductID(){
  const db=SpreadsheetApp.getActiveSpreadsheet()
  priceOwner_(db)
  const ui=SpreadsheetApp.getUi()
  if(ui.alert('Renumber column C only','Number rows from 001, including duplicates. Clear IDs on empty rows. Website IDs stay unchanged and automatic imports pause. Back up first. Continue?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return
  const lock=writeLock_('仅重排 C 栏编号')
  let count=0
  try{
    const sheet=db.getSheetByName('价钱表')
    check_(sheet,'找不到价钱表')
    const n=sheet.getLastRow()-1
    check_(n>0,'价钱表没有商品')
    const names=sheet.getRange(2,1,n,1).getValues()
    const ids=names.map(([name])=>[String(name).trim()?productNumber_(count++):''])
    check_(count>0,'A 栏没有商品名称，未修改编号')
    const range=sheet.getRange(2,3,n,1)
    PropertiesService.getScriptProperties().setProperty('sheetOnlyCodes','yes')
    range.setNumberFormat('@')
    range.setValues(ids)
    SpreadsheetApp.flush()
  }finally{lock.releaseLock()}
  ui.alert('Products numbered: '+count+'. Only column C changed. The website has not synced.')
}


// Older reports have no event column. Match their snapshots once per occurrence,
// ignoring photos and product codes that may have been renumbered.
function reportPositions_(report,ledger){
  const positions=new Map(),legacy=new Map()
  const count=report.getLastRow()-1
  if(count<1)return positions
  const keyed=report.getRange(1,12).getValue()==='JX event'
  const key=r=>JSON.stringify([Math.round(new Date(r[0]).getTime()/1000),
    ...[1,2,3,5,6,7,8,9].map(i=>String(r[i]??'').replace(/^'+/,''))])
  report.getRange(2,1,count,keyed?12:11).getValues().forEach((row,i)=>{
    if(!row[0]||!row[2])return
    if(keyed&&row[11])positions.set(Number(row[11]),i+2)
    else{
      const k=key(row)
      if(!legacy.has(k))legacy.set(k,[])
      legacy.get(k).push(i+2)
    }
  })
  if(legacy.size)ledger.forEach((row,i)=>{
    if(positions.has(i+2)||!row[10])return
    const matches=legacy.get(key(reportRow_(row)))
    if(matches?.length)positions.set(i+2,matches.shift())
  })
  return positions
}

// Return only inventory fields. Never send raw event JSON or personnel settings.
function operationHistory_(sh){
  const result=[]
  const count=sh.getLastRow()-1
  if(count<1)return []
  const report=linkedSheet_(sh,'operationsId')
  const rows=[]
  for(let offset=0;offset<count;offset+=500){
    rows.push(...sh.getRange(offset+2,1,Math.min(500,count-offset),11).getValues())
  }
  const visible=report&&reportPositions_(report,rows)
  for(const [i,row] of rows.entries()){
      if(visible&&!visible.has(i+2))continue
      const [time,by,type,code,name,delta,balance,order,amount,note,raw]=row
      if(!raw)continue
      const event=JSON.parse(raw)
      if(!event.p?.id)continue
      const text=v=>String(v??'').replace(/^'/,'')
      result.push({time:new Date(time).getTime(),by:text(by),type,code:text(code),name:text(name),
        id:event.p.id,delta,balance,amount:amount===''?Math.abs(delta):amount,
        note:text(note),kind:event.o?.kind||''})
  }
  return result.reverse().sort((a,b)=>b.time-a.time)
}
