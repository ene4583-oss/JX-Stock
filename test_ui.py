from playwright.sync_api import sync_playwright
html=open('Index.html').read().replace('<?= brand ?>','%7B%7D').replace("<?!= HtmlService.createHtmlOutputFromFile('QR').getContent() ?>",open('QR.html').read()).replace('<?= target ?>','abc').replace('<?= loginWords ?>','%5B%5D')
html=html.replace('<body>', '''<body><script>
const google={script:{run:{
 withSuccessHandler(fn){this.ok=fn;return this},withFailureHandler(fn){return this},
 login(name){this.ok(name)},logout(){},
 stock(a,rev,t){
 if(rev==='history')return this.ok(Array.from({length:23},(_,i)=>({time:Date.now()-i*86400000,id:i===22?'other':'abc',name:'茶叶',code:'001',by:i?'Bob':'Alice',type:i?'取货':'进货',delta:i?-1:0,amount:1,balance:9})))
 window.last=a;if(a?.type==='编辑公司资料')window.companyData={name:a.name,logo:a.logo};this.ok({brand:window.companyData,me:{name:t,admin:t==='Alice'},staff:[{id:'a',name:'Alice'},{id:'b',name:'Bob'}],products:[{id:'abc',code:'001',name:'茶叶',photo:'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==',price:12.5,qty:2,min:2}],words:a?.words,tabs:a?.tabs,orders:t==='Alice'?[{id:'purchase',pid:'abc',date:'2026-01-01',kind:'进货',by:'Bob',qty:12,note:'PO-123'},{id:'second',pid:'abc',date:'2026-01-02',kind:'进货',by:'Alice',qty:3,note:'PO-456'}]:[],url:'https://example.org/exec'})}
}}}
window.print=()=>window.printed=true
</script>''')
with sync_playwright() as w:
 b=w.chromium.launch(executable_path='/usr/bin/chromium',args=['--no-sandbox'])
 p=b.new_page(viewport={'width':375,'height':812})
 errors=[]
 p.on('pageerror',lambda e:errors.append(str(e)))
 p.set_default_timeout(2500)
 p.clock.install()
 p.set_content(html)
 def login(name):
  p.fill('[name=username]',name)
  p.fill('#login [name=password]','test')
  p.click('#enter')
 login('Bob')
 assert p.locator('#nav button').count()==1 and '待到货' not in p.inner_text('#content')
 assert p.locator('dialog').is_visible()
 assert 'RM 12.50' in p.inner_text('dialog')
 p.click('#modal .photoOpen')
 assert p.inner_text('#photoTitle')=='茶叶'
 assert p.locator('#photoView img').bounding_box()['width']>300
 p.click('#photoView button')
 p.wait_for_selector('#photoView',state='detached')
 assert p.evaluate('modal.open')
 p.clock.fast_forward(30000)
 assert p.evaluate('modal.open && !document.querySelector("select[name=actor]")')

 p.get_by_text('+',exact=True).click()
 p.click('#save')
 p.wait_for_selector('dialog',state='hidden')
 assert p.evaluate('last.qty===2 && last.pid==="abc" && last.type==="取货"')
 assert p.locator('.low').count()==1
 p.set_viewport_size({'width':1280,'height':800})
 p.click('#content .photoOpen')
 p.keyboard.press('Escape')
 p.wait_for_selector('#photoView',state='detached')
 p.set_viewport_size({'width':375,'height':812})
 assert p.evaluate('document.body.scrollWidth')<=375
 p.evaluate("window.calls=0;window.old=rpc;rpc=async()=>{calls++;const d=await old(null);d.products[0].qty=9;return d};void 0")
 p.clock.fast_forward(30000)
 assert p.evaluate("calls===1 && s.me.name==='Bob' && s.products[0].qty===9")
 p.uncheck('#auto')
 p.clock.fast_forward(30000)
 assert p.evaluate('calls===1')
 p.evaluate('rpc=old;void 0')
 p.click('text=退出')
 assert p.locator('#login').is_visible()
 login('Alice')
 p.click('dialog button[aria-label=关闭]')
 p.get_by_text('历史记录',exact=True).click()
 p.wait_for_selector('#logList')
 assert p.locator('.logEntry').count()==20
 assert p.evaluate('document.body.scrollWidth<=375')
 p.get_by_text('下一页',exact=True).click()
 assert p.locator('.logEntry').count()==2
 p.select_option('#logSize','50')
 assert p.locator('.logEntry').count()==22
 p.select_option('#logDate','今天')
 assert p.locator('.logEntry').count()==1
 p.select_option('#logBy','Bob')
 assert p.locator('.logEntry').count()==0
 p.select_option('#logDate','昨天')
 assert p.locator('.logEntry').count()==1
 p.click('#logList .photoOpen')
 p.click('#photoView button')
 p.click('#nav >> text=库存总览')
 p.evaluate("s.products.push({id:'old-id-coffee',name:'Black Coffee',code:'002',qty:5,min:1});draw()")
 p.click('#filterToggle')
 p.click('[data-sort="-qty"]')
 assert 'Black Coffee' in p.locator('#list .product').first.inner_text()
 p.click('[data-status=low]')
 assert p.locator('#list .product').count()==1 and '茶叶' in p.inner_text('#list')
 p.click('[data-status=healthy]')
 assert 'Black Coffee' in p.inner_text('#list')
 p.click('[data-status=zero]')
 assert p.locator('#list .product').count()==0
 p.click('#clearTools')
 assert p.locator('#list .product').count()==2
 p.click('#filterToggle')
 p.click('[data-sort="-price"]')
 assert '茶叶' in p.locator('#list .product').first.inner_text()
 assert p.evaluate('document.body.scrollWidth<=375')
 for label in ['库存总览','编辑商品','打印 QR','订单记录']:
  p.get_by_role('navigation').get_by_text(label,exact=True).click()
  search=p.locator('#productSearch')
  for keyword in ['不存在','002','001','01','1','茶 叶','００１','BLACKcoffee','old-id','']:
   search.fill(keyword)
   result=p.inner_text('#list')
   assert ('茶叶' in result)==(keyword in ('001','01','1','茶 叶','００１','')), (label,keyword,result)
   assert ('Black Coffee' in result)==(label!='订单记录' and keyword in ('002','BLACKcoffee','old-id',''))
 p.click('#filterToggle')
 p.click('[data-sort="qty"]')
 assert 'PO-456' in p.locator('#list .item').first.inner_text()
 p.click('[data-status="取货"]')
 assert p.locator('#list .item').count()==0
 p.click('#clearTools')
 search.fill('po-456')
 assert p.locator('#list .product').count()==1
 p.click('#nav >> text=库存总览')
 p.evaluate("s.products.pop();draw()")
 assert p.locator('.withOrders summary').count()==1
 assert '15 · 2 笔' in p.inner_text('.withOrders summary')
 p.click('.withOrders summary')
 assert 'PO-123' in p.inner_text('details.purchase')
 p.click('details.purchase .primary')
 assert '确认后增加库存' in p.inner_text('dialog')
 p.click('dialog button[aria-label=关闭]')
 p.click('#nav >> text=设置')
 for width in [375,1100]:
  p.set_viewport_size({'width':width,'height':812})
  assert p.evaluate('''()=>{const [a,b]=[...document.querySelectorAll('.settingsButtons button')].map(e=>e.getBoundingClientRect());return a.top===b.top && b.left-a.right===8 && Math.abs(b.right-document.querySelector('.settingsButtons').parentElement.getBoundingClientRect().right-(-21))<2}''')
 p.set_viewport_size({'width':375,'height':812})
 p.click('text=编辑公司资料')
 p.fill('dialog [name=name]','JX & Co')
 import io
 from PIL import Image
 buf=io.BytesIO()
 Image.new('RGBA',(400,240),(0,150,100,180)).save(buf,'PNG')
 p.set_input_files('#logoFile',{'name':'company.png','mimeType':'image/png','buffer':buf.getvalue()})
 p.wait_for_selector('#logoPreview img')
 p.fill('dialog [name=password]','test')
 p.click('#save')
 p.wait_for_selector('#company img')
 assert p.inner_text('#company')=='JX & Co'
 p.click('text=编辑公司资料')
 p.click('text=移除 Logo')
 p.fill('dialog [name=password]','test')
 p.click('#save')
 p.wait_for_selector('#company img',state='detached')
 p.click('text=编辑界面文字')
 p.fill('dialog input[type=search]','取货')
 p.fill('[data-key=取货]','Ambil <2>')
 p.fill('dialog [name=password]','test')
 p.click('#save')
 p.click('#nav >> text=库存总览')
 p.click('text=Ambil <2>')
 assert p.inner_text('#title')=='Ambil <2>'
 assert p.evaluate("action.type==='取货'")
 p.click('dialog button[aria-label=关闭]')
 p.click('#nav >> text=设置')
 p.click('text=编辑标签页')
 p.fill('[data-tab="0"] input:first-child','Dashboard')
 p.click('[data-tab="1"] [aria-label=上移]')
 p.uncheck('[data-tab="1"] input[type=checkbox]')
 p.fill('dialog [name=password]','test')
 p.click('#save')
 p.wait_for_selector('dialog',state='hidden')
 assert p.evaluate("last.tabs[0].id===1 && last.tabs[0].hidden")
 assert 'Dashboard' in p.inner_text('#nav') and '订单记录' not in p.inner_text('#nav')
 p.click('text=改名 / 改密码')
 assert p.locator('[name=next]').is_visible()
 p.click('dialog button[aria-label=关闭]')
 p.click('text=打印 QR')
 p.click('text=全选当前列表')
 p.click('text=打印选中项')
 assert p.locator('figure svg').count()==1 and p.evaluate('printed')
 p.emulate_media(media="print")
 p.locator("figure svg").screenshot(path="/tmp/jx-stock-label.png")
 import zxingcpp
 from PIL import Image
 assert zxingcpp.read_barcode(Image.open("/tmp/jx-stock-label.png")).text=="https://example.org/exec?p=abc"
 p.emulate_media(media="screen")
 p.click('text=编辑商品')
 p.click('.actions button')
 assert p.locator('dialog [name=password]').is_visible()
 p.click('dialog button[aria-label=关闭]')
 p.get_by_text('删除商品',exact=True).click()
 assert p.locator('dialog [name=password]').is_visible()
 assert '停用二维码' in p.inner_text('dialog')
 p.click('dialog button[aria-label=关闭]')
 p.evaluate('s.archived=s.products.map(p=>({...p,archived:true}));s.products=[];draw()')
 p.click('text=已删除商品')
 p.click('text=恢复商品')
 assert '原二维码' in p.inner_text('dialog')
 p.click('dialog button[aria-label=关闭]')
 p.fill('#productSearch','999')
 assert p.locator('#list .product').count()==0
 p.fill('#productSearch','001')
 assert p.locator('#list .product').count()==1
 assert not errors,errors
 print('Mobile UI passed')
