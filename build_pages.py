"""สร้างแอป GitHub Pages (PWA) จากไฟล์ Apps Script ชุดเดียวกัน — ตรรกะโปรแกรมไม่เปลี่ยน
แทน google.script.run ด้วย fetch → Apps Script doPost (Api.gs)"""
import re, shutil, os
SRC = 'gas/'
OUT = './'
VER = '2026-12-01-1'
FK = open(SRC + 'FormKit.html', encoding='utf-8').read()

HEAD = '''<script src="config.js?v=''' + VER + '''"></script>
<script>window.FP_Q=new URLSearchParams(location.search);window.FP_BASE=location.href.replace(/[?#].*$/,'').replace(/[^/]*$/,'');</script>
<script>(function(){var U=window.FP_API||'';function mk(ok,no){return new Proxy({},{get:function(_,k){if(k==='withSuccessHandler')return function(f){return mk(f,no)};if(k==='withFailureHandler')return function(f){return mk(ok,f)};return function(){var a=[].slice.call(arguments);if(!/^(https:\\/\\/script\\.google\\.com\\/|http:\\/\\/localhost)/.test(U)){no&&setTimeout(function(){no(new Error('ยังไม่ได้ตั้งค่า FP_API ในไฟล์ config.js'))});return}fetch(U,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({fn:k,a:a})}).then(function(r){if(!r.ok)throw new Error('HTTP '+r.status);return r.json()}).then(function(r){if(r&&r.e!==undefined){no&&no(new Error(r.e))}else{ok&&ok(r?r.v:undefined)}}).catch(function(e){no&&no(new Error(/HTTP|JSON|Unexpected/.test(String(e&&e.message))?'เซิร์ฟเวอร์ตอบกลับผิดปกติ กรุณาลองใหม่':'เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ กรุณาตรวจอินเทอร์เน็ต'))})}}})}window.google={script:{run:mk()}}})();</script>
<link rel="manifest" href="manifest.webmanifest">
<link rel="icon" type="image/png" sizes="32x32" href="icons/favicon-32.png">
<link rel="apple-touch-icon" href="icons/apple-touch-icon.png">
<meta name="mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent"><meta name="apple-mobile-web-app-title" content="FP RSON">
<script>if('serviceWorker' in navigator)addEventListener('load',function(){navigator.serviceWorker.register('sw.js').catch(function(){})});</script>
'''

INSTALL = '''<style>#pwaBtn{position:fixed;left:16px;bottom:calc(16px + env(safe-area-inset-bottom));z-index:70;display:none;align-items:center;gap:8px;font-family:inherit;font-size:14px;border:0;border-radius:14px;padding:11px 16px;color:#fff;background:linear-gradient(135deg,#6366f1,#7c3aed);box-shadow:0 12px 26px #4f46e555;cursor:pointer}#pwaBtn.on{display:inline-flex}
#pwaTip{position:fixed;left:12px;right:12px;bottom:calc(12px + env(safe-area-inset-bottom));z-index:71;display:none;background:#1e1b4b;color:#fff;border-radius:16px;padding:14px 44px 14px 16px;font-size:14px;line-height:1.6;box-shadow:0 14px 30px #0005}#pwaTip.on{display:block}#pwaTip button{position:absolute;right:8px;top:8px;border:0;background:none;color:#fff;font-size:20px;cursor:pointer}</style>
<button id="pwaBtn" type="button"><i class="ti ti-download"></i>ติดตั้งแอป</button>
<div id="pwaTip"><button type="button" aria-label="ปิด" onclick="this.parentNode.classList.remove('on');try{localStorage.setItem('fpIosTip','1')}catch(e){}">×</button><b>ติดตั้งแอปบน iPhone / iPad</b><br>แตะปุ่ม <i class="ti ti-share-2"></i> แชร์ ด้านล่าง แล้วเลือก <b>"เพิ่มไปยังหน้าจอโฮม"</b></div>
<script>(function(){var ev=null,b=document.getElementById('pwaBtn'),sa=matchMedia('(display-mode: standalone)').matches||navigator.standalone;
addEventListener('beforeinstallprompt',function(e){e.preventDefault();ev=e;if(!sa)b.classList.add('on')});
b.onclick=function(){if(!ev)return;ev.prompt();ev.userChoice.finally(function(){ev=null;b.classList.remove('on')})};
addEventListener('appinstalled',function(){b.classList.remove('on')});
var ios=/iphone|ipad|ipod/i.test(navigator.userAgent)&&!/crios|fxios/i.test(navigator.userAgent),seen=false;try{seen=localStorage.getItem('fpIosTip')==='1'}catch(e){}
if(ios&&!sa&&!seen)setTimeout(function(){document.getElementById('pwaTip').classList.add('on')},2500)})();</script>
'''

def common(h):
    h = h.replace("<?!= include('FormKit'); ?>", FK)
    h = h.replace('<meta name="viewport" content="width=device-width, initial-scale=1">', '<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">')
    return h

def landing():
    h = common(open(SRC + 'Landing.html', encoding='utf-8').read())
    h = h.replace('<?= APP_URL ?>?p=', 'dashboard.html?p=')
    h = h.replace("const APP = '<?= APP_URL ?>', OPEN = '<?= OPEN_FORM ?>';",
                  "const APP = FP_BASE, OPEN = /^(391|412|413)$/.test(FP_Q.get('f') || '') ? FP_Q.get('f') : '';")
    redirect = "<script>if(/^(exec|admin|me)$/.test(new URLSearchParams(location.search).get('p')||''))location.replace('dashboard.html'+location.search);</script>\n"
    h = h.replace('<head>\n<meta charset="utf-8">', '<head>\n<meta charset="utf-8">\n' + redirect + HEAD, 1)
    h = h.replace('</body>', INSTALL + '</body>', 1)
    return h

def dashboard():
    h = common(open(SRC + 'index.html', encoding='utf-8').read())
    h = h.replace("const PORTAL_ = '<?= PORTAL ?>', APP_URL = '<?= APP_URL ?>',", "const PORTAL_ = FP_Q.get('p') || '', APP_URL = FP_BASE,")
    h = h.replace('<head>\n<meta charset="utf-8">', '<head>\n<meta charset="utf-8">\n<meta name="theme-color" content="#0014a1">\n' + HEAD, 1)
    return h

os.makedirs(OUT + 'gas', exist_ok=True)
for name, fn in [('index.html', landing), ('dashboard.html', dashboard)]:
    h = fn()
    left = re.findall(r'<\?[=!][^?]*\?>', h)
    assert not left, (name, left)
    assert h.count('window.google={script') == 1, name
    open(OUT + name, 'w', encoding='utf-8').write(h)
for f in ([] if os.path.abspath(SRC) == os.path.abspath(OUT + 'gas') else ['Code.gs', 'Api.gs', 'Forms.gs', 'DocxFill.gs', 'Templates.gs', 'TemplatesBlank.gs', 'index.html', 'Landing.html', 'FormKit.html']):
    shutil.copy(SRC + f, OUT + 'gas/' + f)
sw = open('tools/sw.template.js', encoding='utf-8').read().replace('__VER__', VER)
open(OUT + 'sw.js', 'w', encoding='utf-8').write(sw)
print('built', VER)
