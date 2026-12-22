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
const ctx={
  Utilities:{getUuid:()=>crypto.randomUUID(),base64Encode:x=>x,computeHmacSha256Signature:x=>x},
  PropertiesService:{getScriptProperties:()=>({
    getProperty:k=>props[k],setProperty:(k,v)=>props[k]=v,setProperties:o=>Object.assign(props,o)
  })},
  SpreadsheetApp:{openById:()=>({getSheetByName:()=>sh}),flush(){}},
  ScriptApp:{getService:()=>({getUrl:()=>'https://example.org/exec'})},
  LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})}
}
vm.runInNewContext(fs.readFileSync('Code.gs','utf8'),ctx)
ctx.write_(sh,'甲','初始化',null,0,null,{staff:[{id:'a',name:'甲'}]})
let state=ctx.stock()
const run=(type,extra={})=>state=ctx.stock({type,actor:'a',password:'admin-test',rev:state.rev,note:'',...extra})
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
run('人员设置',{name:'乙'})
run('人员设置',{name:'丙',id:state.staff[1].id})
run('更改密码',{next:'another-test'})
assert.throws(()=>run('删除订单',order()),/密码错误/)
assert.equal(state.staff[1].name,'丙')
assert.equal(state.products[0].id,pid)
assert.equal(rows.length,13)
assert.throws(()=>run('更改密码',{password:'another-test',next:'  '}),/不能为空/)
run('更改密码',{password:'another-test',next:'7'})
run('更改密码',{password:'7',next:'x'.repeat(150)})
run('更改密码',{password:'x'.repeat(150),next:'8765'})
console.log('Inventory and audit checks passed')
assert.equal(ctx.stock(null,state.rev),null)
assert.equal(ctx.stock(null,state.rev-1).rev,state.rev)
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
assert.deepEqual(ctx.stock().products,state.products)
assert.deepEqual(ctx.stock().orders,state.orders)
console.log('Owner recovery passed')
