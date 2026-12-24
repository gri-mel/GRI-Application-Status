import re
head=open('../page3_head.html').read()
head=re.sub(r'<meta name="dash-[^>]*>\n?','',head)
body=open('../page3_body.html').read()
script=open('../page3_script.html').read()
body=body.replace('<p class="c6-note">Read live from the Dashboard data tab of the Cohort Master workbook on SharePoint. Rows marked “(dummy)” are test entries.</p>',
 '<p class="c6-note">Last update: <span id="asof">—</span></p>')
assert 'id="asof"' in body
tokens='''<style>
:root{--color-bg:#f4f8fd;--color-panel:#ffffff;--color-fg:#14243a;--color-fg-muted:#4b5f78;--color-border-line:#d3e0f0;--color-ok:#2e9e6b;--color-warn:#e0a526;--color-bad:#d1495b;
--cds-gap-sm:8px;--cds-gap-md:12px;--cds-gap-lg:20px;--cds-pad-lg:16px;--cds-radius:8px;--cds-font-size-caption:.8rem;--cds-font-size-heading:1.1rem;--cds-font-size-title:1.9rem;--cds-font-weight-medium:600;
--cds-text-secondary:#4b5f78;--cds-chart-grid:#dbe6f3;--cds-border:#d3e0f0;--cds-surface-popover:#ffffff;--cds-shadow-popover:0 6px 20px rgba(15,40,80,.18);
--font-anthropic-sans:'Inter',system-ui,sans-serif;--font-anthropic-serif:'Space Grotesk',system-ui,sans-serif}
@media (prefers-color-scheme:dark){:root{--color-bg:#0d1829;--color-panel:#13233a;--color-fg:#e6eefa;--color-fg-muted:#9fb3cf;--color-border-line:#26405f;--cds-text-secondary:#9fb3cf;--cds-chart-grid:#26405f;--cds-border:#26405f;--cds-surface-popover:#13233a;color-scheme:dark}}
html,body{margin:0}body{background:var(--color-bg);color:var(--color-fg);font-family:var(--font-anthropic-sans);padding:20px max(16px,env(safe-area-inset-left,0px))}
.dash-select{font:inherit;padding:5px 10px;border-radius:var(--cds-radius);border:1px solid var(--color-border-line);background:var(--color-panel);color:var(--color-fg)}
[hidden]{display:none!important}
.gate{max-width:420px;margin:12vh auto 0;background:var(--color-panel);border:1px solid var(--color-border-line);border-radius:14px;padding:24px;display:flex;flex-direction:column;gap:14px}
.gate h1{font-family:var(--font-anthropic-serif);font-size:1.5rem;margin:0;color:#3b82d0}
.gate p{margin:0;color:var(--color-fg-muted);line-height:1.5}
.gate input{font:inherit;padding:11px 12px;border-radius:8px;border:1.5px solid #7fb1e6;background:var(--color-bg);color:var(--color-fg)}
.gate button{font:inherit;font-weight:600;border:0;border-radius:8px;padding:11px;background:#1f4e8c;color:#fff;cursor:pointer}
.gate .err{color:var(--color-bad);min-height:1.2em}
</style>'''
shim='''<script>
window.dash=(function(){var draws={},cbs=[],rows=null,vis=[];
function run(n){var el=document.querySelector('[data-draw="'+n+'"]');if(el&&draws[n])draws[n](el)}
return{loader:function(){},draw:function(n,fn){if(fn){draws[n]=fn;if(rows)run(n)}else run(n)},
data:function(){return rows?{status:'ok',data:rows}:{status:'loading'}},
onData:function(cb){cbs.push(cb)},visits:function(){return vis},setLink:function(k){try{history.replaceState(null,'','#'+k)}catch(e){}},
start:function(r,v){rows=r;vis=v||[];Object.keys(draws).forEach(run);cbs.forEach(function(c){c()})}}})();
</script>'''
gate='''<div class="gate" id="gate">
  <img class="gate-logo" src="data:image/png;base64,__GRI_LOGO__" alt="Grassroots Resilience Institute (GRI)">
  <h1>GRI Internal Admin</h1>
  <p>For GRI team members only. Enter the passphrase you were given.</p>
  <form id="gf" autocomplete="off"><div style="display:flex;flex-direction:column;gap:10px">
    <label for="pw" style="font-weight:600">Passphrase</label>
    <input id="pw" type="password" autocomplete="off" spellcheck="false">
    <button type="submit" id="gb">Open dashboard</button>
    <div class="err" id="gerr" role="alert"></div></div></form>
</div>'''
LOGO=open('gri_logo.b64').read()
body=body.replace('__GRI_LOGO__',LOGO); gate=gate.replace('__GRI_LOGO__',LOGO)
unlock='''<script>
(function(){
var b64=function(s){var x=atob(s),a=new Uint8Array(x.length);for(var i=0;i<x.length;i++)a[i]=x.charCodeAt(i);return a};
document.getElementById('gf').addEventListener('submit',async function(e){
  e.preventDefault();var err=document.getElementById('gerr'),btn=document.getElementById('gb');err.textContent='';btn.disabled=true;btn.textContent='Checking…';
  try{
    var d=await (await fetch('data.enc.json?'+Date.now(),{cache:'no-store'})).json();
    var km=await crypto.subtle.importKey('raw',new TextEncoder().encode(document.getElementById('pw').value),'PBKDF2',false,['deriveKey']);
    var k=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d.salt),iterations:d.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);
    var pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d.iv)},k,b64(d.ct));
    var j=JSON.parse(new TextDecoder().decode(pt));
    document.getElementById('gate').hidden=true;document.getElementById('app').hidden=false;
    document.getElementById('asof').textContent=j.updated;
    var hk=document.getElementById('tab-'+location.hash.slice(1));if(hk)hk.click();
    dash.start(j.rows,j.visits||[]);
    try{var r2=await fetch('directory.enc.json?'+Date.now(),{cache:'no-store'});if(r2.ok){var d2=await r2.json();var k2=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d2.salt),iterations:d2.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p2=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d2.iv)},k2,b64(d2.ct));var J2=JSON.parse(new TextDecoder().decode(p2));if(window.__griDirInit)window.__griDirInit(J2.cso)}}catch(x2){}
    try{var r3=await fetch('tracker.enc.json?'+Date.now(),{cache:'no-store'});if(r3.ok){var d3=await r3.json();var k3=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d3.salt),iterations:d3.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p3=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d3.iv)},k3,b64(d3.ct));if(window.__griTrkInit)window.__griTrkInit(JSON.parse(new TextDecoder().decode(p3)))}}catch(x3){console.error("TRK",x3.message)}
    try{var r4=await fetch('engagement.enc.json?'+Date.now(),{cache:'no-store'});if(r4.ok){var d4=await r4.json();var k4=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d4.salt),iterations:d4.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p4=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d4.iv)},k4,b64(d4.ct));if(window.__griEngInit)window.__griEngInit(JSON.parse(new TextDecoder().decode(p4)))}}catch(x4){console.error("ENG",x4.message)}
    try{var r5=await fetch('learning.enc.json?'+Date.now(),{cache:'no-store'});if(r5.ok){var d5=await r5.json();var k5=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d5.salt),iterations:d5.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p5=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d5.iv)},k5,b64(d5.ct));if(window.__griLrnInit)window.__griLrnInit(JSON.parse(new TextDecoder().decode(p5)))}}catch(x5){console.error("LRN",x5.message)}
    try{var r6=await fetch('lms.enc.json?'+Date.now(),{cache:'no-store'});if(r6.ok){var d6=await r6.json();var k6=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d6.salt),iterations:d6.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p6=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d6.iv)},k6,b64(d6.ct));if(window.__griLmsInit)window.__griLmsInit(JSON.parse(new TextDecoder().decode(p6)))}}catch(x6){console.error("LMS",x6.message)}
    try{var r7=await fetch('partner.enc.json?'+Date.now(),{cache:'no-store'});if(r7.ok){var d7=await r7.json();var k7=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d7.salt),iterations:d7.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p7=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d7.iv)},k7,b64(d7.ct));if(window.__griPrtInit)window.__griPrtInit(JSON.parse(new TextDecoder().decode(p7)))}}catch(x7){console.error("PRT",x7.message)}
    try{var r8=await fetch('na.enc.json?'+Date.now(),{cache:'no-store'});if(r8.ok){var d8=await r8.json();var k8=await crypto.subtle.deriveKey({name:'PBKDF2',salt:b64(d8.salt),iterations:d8.iter,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['decrypt']);var p8=await crypto.subtle.decrypt({name:'AES-GCM',iv:b64(d8.iv)},k8,b64(d8.ct));if(window.__griNaInit)window.__griNaInit(JSON.parse(new TextDecoder().decode(p8)))}}catch(x8){console.error("NA",x8.message)}
  }catch(x){err.textContent='That passphrase did not work, or the data could not be loaded.';btn.disabled=false;btn.textContent='Open dashboard'}
});
})();
</script>'''
export_js='''<script>
(function(){
var clean=function(t){t=(t||'').replace(/\\s+/g,' ').trim();return /^[=+@]|^-[A-Za-z]/.test(t)?"'"+t:t};
var q=function(t){return '"'+t.replace(/"/g,'""')+'"'};
document.querySelectorAll('#app table').forEach(function(tb){
  var wrap=tb.closest('.c6-scroll')||tb;
  var card=tb.closest('.c6-card')||tb.closest('section');
  var h=card&&card.querySelector('h2');
  var title=(h?h.textContent:'table').trim();
  var bar=document.createElement('div');bar.style.cssText='display:flex;justify-content:flex-end;margin:0 0 6px';
  var bt=document.createElement('button');bt.type='button';bt.className='c6-chip';bt.setAttribute('aria-pressed','false');bt.textContent='Download table (CSV, opens in Excel)';
  bt.addEventListener('click',function(){
    var rows=[];
    tb.querySelectorAll('tr').forEach(function(tr){
      if(tr.hidden||tr.offsetParent===null)return;
      var cells=Array.prototype.map.call(tr.children,function(c){return q(clean(c.textContent))});
      if(cells.length)rows.push(cells.join(','));
    });
    var blob=new Blob(['\\ufeff'+rows.join('\\r\\n')],{type:'text/csv;charset=utf-8'});
    var a=document.createElement('a');a.href=URL.createObjectURL(blob);
    var d=new Date().toISOString().slice(0,10);
    a.download='GRI_'+title.toLowerCase().replace(/[^a-z0-9]+/g,'_').replace(/^_|_$/g,'')+'_'+d+'.csv';
    document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500);
  });
  bar.appendChild(bt);wrap.parentNode.insertBefore(bar,wrap);
});
})();
</script>'''
out=('<!doctype html>\n<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
 '<meta name="robots" content="noindex,nofollow"><title>GRI Internal Admin</title>'
 '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600&family=Space+Grotesk:wght@500;600&display=swap">\n'
 +tokens+'\n'+head+'\n</head><body>\n'+gate+'\n<div id="app" hidden>\n'+body+'\n</div>\n'
 '<script src="https://cdnjs.cloudflare.com/ajax/libs/d3/7.8.5/d3.min.js"></script>\n'+shim+'\n<script>'+open('profile_docx.js').read()+'</script>\n'+'<script>window.__griMap='+open('../../mapdl/india_map.json').read()+';</script>\n'+script+'\n'+unlock+'\n'+export_js+'\n<script>'+open('chart_export.js').read()+'</script>\n</body></html>\n')
open('index.html','w').write(out);print(len(out))
