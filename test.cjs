// Run with node test.cjs. The in-memory sheet implements the methods used by stock().
const assert=require('node:assert/strict')
const fs=require('node:fs')
const vm=require('node:vm')
const rows=[[]], props={db:'db',hash:'admin-test'}
const sh={
  getLastRow:()=>rows.length,
  getRange:()=>({getValues:()=>rows.slice(1).map(r=>[r[10]])}),
  appendRow:r=>rows.push(r)
}
const cache=new Map()
const ctx={
  CacheService:{getScriptCache:()=>({get:k=>cache.get(k)??null,put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})},
  Utilities:{getUuid:()=>crypto.randomUUID(),base64Encode:x=>x,computeHmacSha256Signature:x=>x},
  PropertiesService:{getScriptProperties:()=>({
    getProperty:k=>props[k],deleteProperty:k=>delete props[k],setProperty:(k,v)=>props[k]=v,setProperties:o=>Object.assign(props,o)
  })},
  SpreadsheetApp:{openById:()=>({getSheetByName:()=>sh}),flush(){}},
  ScriptApp:{getService:()=>({getUrl:()=>'https://example.org/exec'})},
  LockService:{getUserLock:()=>({tryLock:()=>true,releaseLock(){}}),getScriptLock:()=>({tryLock(){return true},releaseLock(){}})}
}
vm.runInNewContext(fs.readFileSync('Code.gs','utf8'),ctx)
ctx.write_(sh,'甲','初始化',null,0,null,{staff:[{id:'a',name:'甲'}]})
assert.throws(()=>ctx.stock(),/重新登录/)
let token=ctx.login('甲','admin-test')
let state=ctx.stock(null,null,token)
const run=(type,extra={})=>state=ctx.stock({type,actor:'a',password:'admin-test',rev:state.rev,note:'',...extra},null,token)
run('新增商品',{name:'茶叶',qty:5,min:2})
const pid=state.products[0].id
const qty=n=>assert.equal(state.products[0].qty,n)
run('取货',{pid,qty:3})
qty(2)
assert.throws(()=>run('取货',{pid,qty:3}),/不足/)
const order=()=>({id:state.orders[0].id,version:state.orders[0].version})
const stale=order()
for(const type of ['修改订单','删除订单'])assert.throws(()=>run(type,{...order(),password:'bad',qty:1}),/密码错误/)
run('修改订单',{...order(),qty:1})
qty(4)
assert.throws(()=>run('删除订单',stale),/变更/)
run('删除订单',order())
qty(5)
run('进货',{pid,qty:10})
qty(5)
const pending=order()
run('到货',pending)
qty(15)
assert.equal(state.orders.length,0)
assert.throws(()=>run('到货',pending),/关闭/)
run('加货',{pid,qty:1})
qty(16)
run('编辑商品',{pid,name:'新茶',qty:12,min:2})
qty(12)
run('人员设置',{name:'乙',next:'first'})
run('人员设置',{name:'丙',id:state.staff[1].id})
run('更改密码',{next:'another-test'})
token=ctx.login("甲",'another-test')
assert.throws(()=>run('删除订单',order()),/密码错误/)
assert.equal(state.staff[1].name,'丙')
assert.equal(state.products[0].id,pid)
assert.equal(rows.length,13)
assert.throws(()=>run('更改密码',{password:'another-test',next:'  '}),/不能为空/)
run('更改密码',{password:'another-test',next:'7'})
token=ctx.login("甲",'7')
run('更改密码',{password:'7',next:'x'.repeat(150)})
token=ctx.login("甲",'x'.repeat(150))
run('更改密码',{password:'x'.repeat(150),next:'8765'})
token=ctx.login("甲",'8765')
console.log('Inventory and audit checks passed')
assert.equal(ctx.stock(null,state.rev,token),null)
assert.equal(ctx.stock(null,state.rev-1,token).rev,state.rev)
assert.deepEqual(rows.filter(r=>r[3]).map(r=>r[6]),[5,2,4,5,5,15,16,12])
console.log('Refresh and sheet balances passed')

const owner={getEmail:()=>'owner@example.org'}
let inputs=[]
ctx.Session={getActiveUser:()=>({getEmail:()=>''}),getEffectiveUser:()=>owner}
ctx.SpreadsheetApp.getActiveSpreadsheet=()=>({getOwner:()=>owner,getId:()=>'db',getSheetByName:()=>sh})
ctx.SpreadsheetApp.getUi=()=>({
  ButtonSet:{},Button:{OK:'ok'},alert(){},
  prompt(){const value=inputs.shift();return {getSelectedButton:()=>value==null?'cancel':'ok',getResponseText:()=>value}}
})
props.key='test-key'
const before=rows.length
inputs=['123','123']
ctx.resetAdminPassword_()
assert.equal(inputs.length,2)
ctx.Session.getActiveUser=()=>owner
for(const pair of [[],[' '],['1','2'],['1',null]]){
  inputs=pair
  ctx.resetAdminPassword_()
}
assert.equal(rows.length,before)
assert.equal(props.hash,'8765')
props.fails='5'
props.until=String(Date.now()+300000)
inputs=['new-test-pw','new-test-pw']
ctx.resetAdminPassword_()
assert.equal(rows.length,before+1)
assert.equal(rows.at(-1)[2],'重置管理员密码')
assert(!JSON.stringify(rows).includes('new-test-pw'))
ctx.admin_('new-test-pw')
assert.throws(()=>ctx.admin_('8765'),/密码错误/)
assert.throws(()=>ctx.stock(null,null,token),/重新登录/)
token=ctx.login('甲','new-test-pw')
assert.deepEqual(ctx.stock(null,null,token).products,state.products)
assert.deepEqual(ctx.stock(null,null,token).orders,state.orders)
console.log('Owner recovery passed')
assert.throws(()=>ctx.login('丙','incorrect'),/姓名或密码/)
const employee=ctx.login('丙','first')
const employeeCall=a=>ctx.stock(a,null,employee)
const view=employeeCall(null)
assert.throws(()=>ctx.stock(null,'history',employee),/仅管理员/)
assert.equal(view.orders.length+view.staff.length,0)
assert.equal(view.me.admin,false)
assert(state.orders.length>0)
for(const type of ['删除商品','恢复商品','编辑公司资料','编辑界面文字','界面设置','修改订单','删除订单','到货','人员设置','删除员工','更改密码','编辑商品','新增商品']){
  assert.throws(()=>employeeCall({type,actor:'a',password:'new-test-pw'}),/仅管理员/)
}
employeeCall({type:'取货',actor:'a',pid,qty:1,note:''})
assert.equal(rows.at(-1)[1],"'丙")
state=ctx.stock(null,null,token)
const id=state.staff[1].id
const manage=(type,extra)=>run(type,{password:'new-test-pw',id,...extra})
manage('人员设置',{name:'丁',next:'second'})
assert.throws(()=>employeeCall(null),/重新登录/)
assert.throws(()=>ctx.login('丁','first'),/姓名或密码/)
const fresh=ctx.login('丁','second')
assert.throws(()=>manage('删除员工',{id:'a'}),/只能管理/)
manage('删除员工')
assert.throws(()=>ctx.stock(null,state.rev,fresh),/重新登录/)
assert.throws(()=>ctx.login('丁','second'),/姓名或密码/)
assert.equal(state.orders[0].by,'丙')
ctx.logout(token)
assert.throws(()=>ctx.stock(null,null,token),/重新登录/)
console.log('Role, identity and revocation checks passed')

const saved=rows.splice(0)
for(const n of [0,1]){
  rows.length=0
  if(n)rows.push(ctx.ledgerHeader_())
  assert.throws(()=>ctx.login('甲','test'),/流水表没有记录/)
  assert.equal(rows.length,n)
}
const range=sh.getRange
sh.getRange=(r,c,...args)=>r===1?{getValue:()=>rows[0][c-1]}:range(r,c,...args)
ctx.SpreadsheetApp.getUi=()=>({
  ButtonSet:{},Button:{YES:1,OK:2},alert:()=>1,
  prompt:()=>({getSelectedButton:()=>2,getResponseText:()=>'甲'})
})
ctx.repairEmptyLedger_()
assert.equal(rows.length,2)
assert(ctx.login('甲','new-test-pw'))
assert.throws(()=>ctx.repairEmptyLedger_(),/已停止修复/)
rows.splice(0,rows.length,...saved)
assert.throws(()=>ctx.repairEmptyLedger_(),/已停止修复/)
console.log('Empty ledger recovery passed')
token=ctx.login('甲','new-test-pw')
state=ctx.stock(null,null,token)
const layout=[1,0,2,3,4].map(id=>({id,name:'Tab '+id,hidden:id===2}))
const saveLayout=tabs=>run('界面设置',{tabs,password:'new-test-pw'})
assert.throws(()=>saveLayout(layout.map(x=>({...x,hidden:true}))),/必须保留/)
saveLayout(layout)
assert.equal(JSON.stringify(ctx.stock(null,null,token).tabs),JSON.stringify(layout))
assert.equal(rows.at(-1)[2],'界面设置')
console.log('Saved navigation passed')
const words=[['取货','Ambil'],['登录','Login']]
run('编辑界面文字',{words,password:'new-test-pw'})
assert.equal(JSON.stringify(ctx.stock(null,null,token).words),JSON.stringify(words))
assert.deepEqual(JSON.parse(props.loginWords),[words[1]])
assert.throws(()=>run('编辑界面文字',{words,password:'bad'}),/密码错误/)
console.log('Interface wording passed')
const company=extra=>run('编辑公司资料',{password:'new-test-pw',name:'JX & Co',...extra})
assert.throws(()=>company({password:'wrong'}),/密码错误/)
assert.throws(()=>company({logo:'https://invalid.example'}),/照片格式/)
const logo='data:image/png;base64,iVBORw0KGgo='
company({logo})
company({name:'New name'})
const previousRange=sh.getRange
sh.getRange=(r,c,...args)=>args.length?previousRange(r,c,...args):{getValue:()=>rows[r-1][c-1]}
assert.equal(ctx.loginBrand_().logo,logo)
assert.equal(ctx.loginBrand_().name,'New name')
company({logo:''})
assert.equal(ctx.loginBrand_().logo,'')
console.log('Company settings passed')
const inventoryBefore=state.products[0].qty
const archive=(type='删除商品',password='new-test-pw')=>run(type,{pid,password})
run('进货',{pid,qty:2})
assert.throws(()=>archive(),/待到货/)
run('删除订单',{...order(),password:'new-test-pw'})
assert.throws(()=>archive('删除商品','bad'),/密码错误/)
archive()
assert.equal(state.products.length,0)
assert.equal(state.archived[0].qty,inventoryBefore)
assert.throws(()=>run('取货',{pid,qty:1}),/已删除/)
assert.throws(()=>run('删除订单',{...order(),password:'new-test-pw'}),/已删除/)
archive('恢复商品')
assert.equal(state.products[0].id,pid)
assert.equal(state.products[0].qty,inventoryBefore)
console.log('Product archive checks passed')

// Simulate Google's separate sheets, including a ledger with only setup events.
const sheets=[]
function mockSheet(name,table=[]){
  const sheet={
    name,table,getImages:()=>[],getSheetId:()=>sheets.indexOf(sheet),getParent:()=>db,
    getLastRow:()=>table.length,getLastColumn:()=>Math.max(0,...table.map(r=>r.length)),getMaxRows:()=>1000,
    setRowHeight(){},getFilter:()=>null,getConditionalFormatRules:()=>[],setConditionalFormatRules(){},setRowHeights(){},setColumnWidth(){},setFrozenRows(){},hideColumns(){},
    appendRow:r=>table.push(r),deleteRow:r=>table.splice(r-1,1),
    getRange(r,c,n=1,m=1){
      return {
        setBackground(){return this},setFontColor(){return this},setFontWeight(){return this},createFilter(){sheet.filtered=true},
        getValues:()=>table.slice(r-1,r-1+n).map(row=>row.slice(c-1,c-1+m)),
        getValue:()=>table[r-1][c-1],setValue:v=>table[r-1][c-1]=v,
        setValues(values){values.forEach((row,i)=>table[r-1+i]=row)},
        clearContent(){table.splice(r-1,n)},getNumberFormat(){return "0.00"},setNumberFormat(){},
        copyTo(dest){dest.setValues(this.getValues())}
      }
    }
  }
  sheets.push(sheet)
  return sheet
}
const db={getOwner:()=>owner,getId:()=>"db",getSheets:()=>sheets,getSheetByName:name=>sheets.find(x=>x.name===name),insertSheet:mockSheet}
ctx.SpreadsheetApp.openById=()=>db
ctx.SpreadsheetApp.CopyPasteType={PASTE_VALUES:1}
const ledger=mockSheet('流水',[ctx.ledgerHeader_(),rows[1],rows.find(r=>r[2]==='人员设置')])
const split=()=>ctx.arrangeSheets_(db,ledger,ctx.PropertiesService.getScriptProperties())
split()
split()
const prices=db.getSheetByName('价钱表'),people=db.getSheetByName('人员记录')
assert(prices.filtered)
assert.equal(people.table.length,3)
assert.equal(ledger.table.length,1)
token=ctx.login('甲','new-test-pw')
state=ctx.stock(null,null,token)
const adminRun=(type,args)=>run(type,{password:'new-test-pw',...args})
adminRun('新增商品',{name:'Tea',price:'12.50',qty:7,min:1})
const tea=state.products[0].id
assert.equal(prices.table[1][1],12.5)
assert.equal(ledger.table[1][6],7)
adminRun('人员设置',{name:'Sam',next:'test-password'})
assert.equal(people.table.length,4)
const sam=ctx.login('Sam','test-password')
assert.equal(ctx.stock(null,null,sam).products[0].price,12.5)
assert.throws(()=>adminRun('编辑商品',{pid:tea,name:'Tea',qty:7,min:1,price:'-1'}),/单价/)
adminRun('编辑商品',{pid:tea,name:'Tea',qty:7,min:1,price:'0'})
assert.equal(prices.table[1][1],0)
adminRun('删除商品',{pid:tea})
assert.equal(prices.table.length,1)
adminRun('恢复商品',{pid:tea})
assert.equal(prices.table[1][1],0)
split()
assert.equal(people.table.length,4)
assert.equal(prices.table.length,2)
console.log('Sheet separation, employee login and pricing passed')

// Simulate contention without sleeping or touching a real spreadsheet.
const locks=ctx.LockService
let attempts=0
ctx.LockService={...locks,getScriptLock:()=>({tryLock(){attempts++;return false}})}
const simultaneousLogin=ctx.login('Sam','test-password')
assert.equal(ctx.stock(null,null,simultaneousLogin).me.name,'Sam')
assert.throws(()=>ctx.login('Sam','wrong'),/姓名或密码错误/)
assert.equal(ctx.stock(null,null,ctx.login('甲','new-test-pw')).me.admin,true)
assert.equal(attempts,0)
const snapshot=ctx.stock(null,null,sam)
assert.equal(ctx.stock(null,snapshot.rev,sam),null)
assert.equal(attempts,0)
const take={type:'取货',pid:tea,qty:1,note:''}
const countBefore=ledger.table.length
assert.throws(()=>ctx.stock(take,null,sam),/本次请求未执行/)
assert.equal(ledger.table.length,countBefore)
assert.equal(attempts,1)
ctx.LockService=locks
const committed=ctx.stock(take,null,sam)
assert.equal(ledger.table.length,countBefore+1)
assert.equal(committed.products[0].qty,6)
assert.deepEqual(committed,ctx.stock(null,null,sam))
console.log('Read during lock contention and single append passed')

const report=db.getSheetByName('操作记录')
assert.equal(prices.table[1][3],6)
assert.equal(report.table.at(-1)[2],'取货')
assert.equal(report.table.at(-1)[7],6)
const images=[]
report.getImages=()=>images
report.insertImage=(blob,col,row)=>{
  assert.equal(col,5)
  const img={blob,getAnchorCell:()=>({getRow:()=>row}),getInherentWidth:()=>120,getInherentHeight:()=>60,
    setWidth(w){assert.equal(w,76)},setHeight(h){assert.equal(h,38)}}
  images.push(img)
  return img
}
ctx.Utilities.base64Decode=s=>s
ctx.Utilities.newBlob=s=>s
state=ctx.stock(null,null,token)
adminRun('编辑商品',{pid:tea,name:'Tea',price:'2.50',qty:6,min:1,photo:'data:image/jpeg;base64,YWJj'})
adminRun('进货',{pid:tea,qty:4})
assert.equal(report.table.at(-1)[2],'订货')
assert.equal(report.table.at(-1)[5],4)
assert.equal(prices.table[1][3],6)
adminRun('到货',{id:state.orders[0].id,version:state.orders[0].version})
assert.equal(prices.table[1][3],10)
assert.equal(report.table.at(-1)[7],10)
assert.equal(images.length,3)
ctx.LockService.getDocumentLock=locks.getScriptLock
ctx.SpreadsheetApp.getActiveSpreadsheet=()=>db
ctx.SpreadsheetApp.getUi=()=>({alert(){}})
images.length=0
prices.table[0].pop()
prices.table[1].pop()
// Existing report rows remain during a photo backfill.
ctx.SpreadsheetApp.newConditionalFormatRule=()=>({whenFormulaSatisfied(){return this},setBackground(){return this},setRanges(){return this},build(){return {}}})
ctx.syncReports_()
assert(prices.filtered)
db.getId=()=>'db'
let request
ctx.Sheets={Spreadsheets:{get:()=>({sheets:[{properties:{sheetId:prices.getSheetId()}}]}),batchUpdate:r=>request=r}}
ctx.syncReports_()
assert.equal(request.requests[0].addTable.table.range.endColumnIndex,4)
assert.equal(report.table.length,ledger.table.length)
assert.equal(images.length,3)
assert.equal(images[0].blob,'YWJj')
assert.equal(prices.table[0][3],'当前库存')
assert.equal(prices.table[1][3],10)
assert.equal(report.table[1][4],'无照片')
console.log('Operations report, photo backfill and price stock sync passed')
props.nativePriceTable='price-test'
adminRun('新增商品',{name:'Coffee',price:'10',qty:20,min:1})
assert.equal(request.requests[0].updateTable.table.range.endRowIndex,3)
const coffee=state.products[1].id
;[prices.table[1],prices.table[2]]=[prices.table[2],prices.table[1]]
adminRun('取货',{pid:tea,qty:3})
assert.equal(prices.table[1][3],20)
assert.equal(prices.table[2][3],7)
adminRun('删除商品',{pid:coffee})
assert.equal(request.requests[0].updateTable.table.range.endRowIndex,2)
console.log('Sorted price list and native table range changes passed')
assert.equal(prices.table[1][2],'001')
assert.equal(report.table.at(-1)[10],'002')
adminRun('新增商品',{name:'More',qty:1,min:0})
assert.equal(state.products.at(-1).code,'003')
assert.equal(ctx.productNumber_(999),'1000')
const legacy={products:[],orders:[]}
ctx.applyEvent_(legacy,{p:{id:'legacy-uuid',name:'Old'}})
ctx.applyEvent_(legacy,{p:{id:'legacy-uuid',qty:5}})
assert.equal(legacy.products[0].code,'001')
assert.equal(legacy.products[0].id,'legacy-uuid')
console.log('Display codes and legacy IDs passed')

// Sync directly after setup or an interrupted staff-sheet copy.
for(const mode of ['new','partial','conflict']){
  delete ctx.Sheets
  for(const key of ['pricesId','settingsId','operationsId','nativePriceTable'])delete props[key]
  sheets.length=0
  const original=mockSheet('流水',[ctx.ledgerHeader_(),people.table[1],people.table[2],ledger.table[1]])
  if(mode==='partial')mockSheet('人员记录',[ctx.ledgerHeader_(),people.table[1]])
  if(mode==='conflict'){
    mockSheet('人员记录',[['unrelated']])
    assert.throws(()=>ctx.syncReports_(),/不匹配/)
    assert.equal(original.table.length,4)
    continue
  }
  ctx.syncReports_()
  ctx.syncReports_()
  assert.equal(original.table.length,2)
  assert.equal(db.getSheetByName('人员记录').table.length,3)
  assert.equal(db.getSheetByName('操作记录').table.length,2)
  assert.equal(db.getSheetByName('价钱表').table[1][2],'001')
  assert(ctx.login('甲','new-test-pw'))
}
console.log('One-click setup, interrupted copy recovery and conflict protection passed')

// Owner-enabled two-way sync, with an existing unsynced row and a batch paste.
sheets.length=0
for(const key of ['pricesId','settingsId','operationsId','nativePriceTable'])delete props[key]
const inboundLedger=mockSheet('流水',[ctx.ledgerHeader_(),people.table[1]])
ctx.arrangeSheets_(db,inboundLedger,ctx.PropertiesService.getScriptProperties())
const list=db.getSheetByName('价钱表')
const basicRange=list.getRange
list.getRange=(r,c,n=1,m=1)=>({
  ...basicRange(r,c,n,m),getSheet:()=>list,getRow:()=>r,getColumn:()=>c,getLastRow:()=>r+n-1,
  getFormulas:()=>Array.from({length:n},()=>Array(m).fill('')),
  setValues(values){values.forEach((row,i)=>row.forEach((v,j)=>list.table[r-1+i][c-1+j]=v))}
})
list.getRangeList=names=>({setValue:v=>names.forEach(a=>list.table[Number(a.slice(1))-1][3]=v)})
const triggers=[]
ctx.ScriptApp.getProjectTriggers=()=>triggers
ctx.ScriptApp.newTrigger=fn=>({forSpreadsheet(){return this},onEdit(){return this},create(){
  triggers.push({getHandlerFunction:()=>fn,getTriggerSourceId:()=>db.getId()})
}})
ctx.SpreadsheetApp.getUi=()=>({alert:()=>1,ButtonSet:{},Button:{YES:1}})
db.toast=()=>{}
const editSheet=(row,n=1,user=owner)=>ctx.priceEdited_({source:db,user,range:list.getRange(row,1,n,4)})
list.table.push(['Pen',1.2,'',20])
ctx.enablePriceSync_()
ctx.enablePriceSync_()
assert.equal(triggers.length,1)
assert.equal(list.table[1][2],'001')
assert.equal(inboundLedger.table.length,2)
list.table.push(['Tea',2.55,'',12],['Coffee',0,'',''])
assert.throws(()=>editSheet(3,2,{getEmail:()=>'not-owner@example.org'}),/所有者/)
editSheet(3,2)
editSheet(3,2)
assert.equal(list.table[2][2],'002')
assert.equal(list.table[3][2],'003')
assert.equal(list.table[3][3],0)
assert.equal(inboundLedger.table.length,4)
const userToken=ctx.login('甲','new-test-pw')
const originalProduct=ctx.stock(null,null,userToken).products[1]
list.table[2][3]=9
const outbound={type:'取货',pid:originalProduct.id,qty:2,note:''}
assert.throws(()=>ctx.stock(outbound,null,userToken),/未同步/)
editSheet(3)
assert.equal(inboundLedger.table.at(-1)[5],-3)
assert.equal(inboundLedger.table.at(-1)[6],9)
assert.equal(db.getSheetByName('操作记录').table.at(-1)[7],9)
assert.equal(ctx.stock(outbound,null,userToken).products[1].qty,7)
assert.equal(list.table[2][3],7)
list.table[2][0]='Green Tea'
list.table[2][1]=5
list.table[3][3]=-1
assert.throws(()=>editSheet(3,2),/非负整数/)
assert.equal(ctx.stock(null,null,userToken).products[1].name,'Tea')
list.table[3][3]=0
editSheet(3,2)
const updated=ctx.stock(null,null,userToken).products[1]
assert.equal(updated.name,'Green Tea')
assert.equal(updated.id,originalProduct.id)
assert.equal(updated.price,5)
list.table[3][2]='002'
assert.throws(()=>editSheet(4),/编号无效或重复/)
console.log('Owner trigger, batch paste, conflicts and bidirectional updates passed')
list.table.splice(1,3,['Green Tea',6,'',''],['','','',''],['Milk',4,'002',3],['Coffee',1,'002',8])
ctx.renumberPrices_()
assert.deepEqual(list.table.slice(1).map(row=>row[2]),['001','','002','003'])
assert.equal(list.table[1][3],7)
const numbered=ctx.stock(null,null,userToken).products
assert.equal(numbered.find(p=>p.code==='001').id,originalProduct.id)
assert.equal(numbered.find(p=>p.name==='Pen').qty,20)
assert.equal(numbered.find(p=>p.name==='Pen').priceOmitted,true)
const beforeRepeat=inboundLedger.table.length
ctx.renumberPrices_()
assert.equal(inboundLedger.table.length,beforeRepeat)
ctx.stock(outbound,null,userToken)
assert.equal(list.table[1][3],5)
list.table[3][3]=17
editSheet(4)
assert.equal(ctx.stock(null,null,userToken).products.find(p=>p.name==='Milk').qty,17)
list.table.push(['Milk',0,'',5])
assert.throws(()=>ctx.renumberPrices_(),/同名商品/)
list.table.pop()
ctx.priceTable_(list,ctx.stock(null,null,userToken).products)
assert.deepEqual(list.table.slice(1,4).map(r=>r[2]),['001','002','003'])
console.log('Sheet order, missing codes, QR identity, omitted stock and repeat imports passed')
list.table.splice(1,list.table.length-1,['A',10,'999',4],['A',5,'999',8],['  ','','008',''],['B',6,'',2])
const ledgerSize=inboundLedger.table.length
ctx.resetProductID()
assert.deepEqual(list.table.slice(1),[['A',10,'001',4],['A',5,'002',8],['  ','','',''],['B',6,'003',2]])
assert.equal(inboundLedger.table.length,ledgerSize)
assert.throws(()=>editSheet(2),/暂停/)
console.log('Sheet-only duplicate names and blank rows passed')
ctx.startJXSync()
assert.equal(props.sheetOnlyCodes,undefined)
assert.equal(triggers.length,1)
const liveProducts=()=>ctx.stock(null,null,userToken).products
const firstIDs=liveProducts().map(p=>p.id)
assert.equal(firstIDs.length,3)
ctx.startJXSync()
assert.deepEqual(liveProducts().map(p=>p.id),firstIDs)
list.table[2][3]=19
editSheet(3)
assert.equal(liveProducts().find(p=>p.code==='002').qty,19)
assert.equal(liveProducts().find(p=>p.code==='001').qty,4)
list.table.push(['A',8,'',15])
editSheet(6)
assert.equal(list.table[5][2],'004')
ctx.stock({type:'取货',pid:firstIDs[1],qty:2,note:''},null,userToken)
assert.equal(list.table[2][3],17)
console.log('Current sheet activation and continued two-way sync passed')
ctx.stock({type:'新增商品',name:'Web',password:'new-test-pw',rev:ctx.stock(null,null,userToken).rev,price:'3',min:1,qty:6},null,userToken)
assert.equal(list.table[5][2],'005')
assert.equal(list.table[5][3],6)
const menuItems=[]
const menu={addItem(label,fn){menuItems.push([label,fn]);return this},addToUi(){}}
ctx.SpreadsheetApp.getUi=()=>({createMenu:()=>menu})
ctx.onOpen()
assert.ok(menuItems.some(([label,fn])=>label==='Use current price sheet and start auto-sync'&&fn==='startJXSync'))
console.log('Direct sync entry and menu binding passed')
const longName='商品规格 '.repeat(100).trim()
const row60={row:60,name:longName,code:'',price:5,qty:7}
assert.equal(ctx.planPriceChanges_([row60],[],2,Infinity,'current')[0].p.name,longName)
assert.throws(()=>ctx.planPriceChanges_([{...row60,name:' '}],[],2,Infinity,'current'),/第 60 行：A 栏/)
assert.throws(()=>ctx.label_(longName),/40/)
// Sheets consumes the leading text escape on setValues.
list.table.slice(1).forEach(row=>row[0]=row[0].replace(/^'/,""))
const webItem=liveProducts().find(p=>p.code==='005')
ctx.stock({type:'编辑商品',pid:webItem.id,name:longName,password:'new-test-pw',rev:ctx.stock(null,null,userToken).rev,qty:6,min:1},null,userToken)
assert.equal(liveProducts().find(p=>p.id===webItem.id).name,longName)
console.log('Long product names and row 60 diagnostics passed')
const priceRange=list.getRange
const writes=[]
list.getRange=(r,c,n=1,m=1)=>({
  ...priceRange(r,c,n,m),
  getNumberFormat:()=>r===3&&c===2?'0.000':'General',
  setNumberFormat:format=>writes.push([r,c,n,m,format])
})
list.table[1][1]=''
list.table[2][1]=0
const priorValues=JSON.stringify(list.table)
ctx.formatUnitPrices()
assert.deepEqual(writes,[[2,2,999,1,'0.000']])
assert.equal(JSON.stringify(list.table),priorValues)
ctx.priceTable_(list,liveProducts())
assert.deepEqual(writes.at(-1),[2,2,999,1,'0.000'])
console.log('Unit price format copied without changing values and retained on rebuild')
const audit=ctx.stock(null,'history',userToken)
assert.ok(audit.length>2&&audit.every(r=>r.id&&!r.staff&&!r.raw))
assert.equal(audit[0].name,longName)
assert.ok(audit.some(r=>r.type==='取货'&&r.delta===-2&&r.balance===17))
console.log('Admin-only activity and inventory balance passed')
ctx.SpreadsheetApp.getUi=()=>({alert(){}})
const activity=db.getSheetByName('操作记录')
const history=()=>ctx.stock(null,'history',userToken)
const stockBeforeDeletion=JSON.stringify(liveProducts())
const originalLogSize=activity.table.length
const removed=activity.table.findIndex(row=>row[2]==='取货'&&row[7]===17)
assert.ok(removed>0)
activity.deleteRow(removed+1)
assert.equal(history().length,audit.length-1)
assert.ok(!history().some(r=>r.type==='取货'&&r.balance===17))
assert.equal(JSON.stringify(liveProducts()),stockBeforeDeletion)
list.table.slice(1).forEach(row=>row[0]=row[0].replace(/^'/,''))
ctx.syncReports_()
assert.equal(activity.table.length,originalLogSize-1)
list.table.slice(1).forEach(row=>row[0]=row[0].replace(/^'/,''))
ctx.stock({type:'取货',pid:webItem.id,qty:1,note:'after deletion'},null,userToken)
assert.equal(activity.table.length,originalLogSize)
assert.equal(history()[0].note,'after deletion')
for(const row of activity.table)row.length=11
assert.equal(history().length,audit.length)
activity.table.length=1
ctx.syncReports_()
assert.equal(history().length,0)
assert.equal(activity.table.length,1)
console.log('Deleted activity stays removed after sync and new writes, including legacy reports')
