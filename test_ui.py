from playwright.sync_api import sync_playwright
html=open('Index.html').read().replace("<?!= HtmlService.createHtmlOutputFromFile('QR').getContent() ?>",open('QR.html').read()).replace('<?= target ?>','abc')
html=html.replace('refresh(true)\n</script>',"""rpc=async a=>{window.last=a;return {staff:[{id:'a',name:'Alice'}],products:[{id:'abc',name:'茶叶',qty:2,min:2}],orders:[],url:'https://example.org/exec'}}
window.print=()=>window.printed=true
refresh(true)
</script>""")
with sync_playwright() as w:
 b=w.chromium.launch(executable_path='/usr/bin/chromium',args=['--no-sandbox'])
 p=b.new_page(viewport={'width':375,'height':812})
 p.on('pageerror',lambda e:print(e))
 p.set_default_timeout(2500)
 p.clock.install()
 p.set_content(html)
 assert p.locator('dialog').is_visible()
 p.clock.fast_forward(30000)
 assert p.evaluate('modal.open && actor.value===""')
 p.select_option('dialog select','a')
 p.get_by_text('+',exact=True).click()
 p.click('#save')
 p.wait_for_selector('dialog',state='hidden')
 assert p.evaluate('last.qty===2 && last.pid==="abc" && last.type==="取货"')
 assert p.locator('.low').count()==1
 assert p.evaluate('document.body.scrollWidth')<=375
 p.evaluate("window.calls=0;const old=rpc;rpc=async()=>{calls++;const d=await old(null);d.products[0].qty=9;return d};void 0")
 p.clock.fast_forward(30000)
 assert p.evaluate("calls===1 && actor.value==='a' && s.products[0].qty===9")
 p.uncheck('#auto')
 p.clock.fast_forward(30000)
 assert p.evaluate('calls===1')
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
 assert p.locator('[name=password]').is_visible()
 print('Mobile UI passed')
