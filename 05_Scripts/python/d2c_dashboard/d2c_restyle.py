"""Restyle the D2C dashboard to the Cartway portal design and add the client-type (customer segmentation) split.
Usage: python restyle.py <shell html with placeholder> <data json> <out html> [<out html 2> ...]"""
import json, sys

shell, data_path, outs = sys.argv[1], sys.argv[2], sys.argv[3:]
s = open(shell, encoding="utf-8").read()

def rep(old, new, count=1):
    global s
    n = s.count(old)
    assert n == count, (n, old[:70])
    s = s.replace(old, new)

# ---------- styles: portal tokens ----------
rep(""":root{
  --bg:#f3f5f9; --card:#ffffff; --border:#e4e7ee; --grid:#edf0f4;
  --ink:#16202f; --ink2:#5d6778; --ink3:#8a93a3; --navy:#002060; --navy2:#0b2f7a;
  --s1:#257de0; --s2:#f47230; --pos:#1b64be; --neg:#ec4647;
  --r100:#cce3fd; --r250:#84b9f3; --r450:#257de0; --r650:#0f4a96; --spk:#dbe9fb; --spk-on:#6aabf1; --bar:#84b9f3; --bar-on:#338ced;
  --shadow:0 1px 2px rgba(16,24,40,.04),0 2px 8px rgba(16,24,40,.05);
}""", """:root{
  /* Cartway portal tokens (src/styles.css) */
  --bg:#efe6d8; --card:#fffdf8; --surface:#f6f1e7; --border:#e3d7c6; --grid:#ece3d4;
  --ink:#1c1915; --ink2:#6f675e; --ink3:#958b7f; --navy:#1c1915; --navy2:#1c1915;
  --copper:#b4532a; --copper-soft:#f6e4d6; --pine:#1e6b48; --pine-soft:#e4f0e7; --brick:#8e3b31; --brick-soft:#f8e6e1; --clay:#8a6240; --ink-soft:#ece4d6;
  --c0:#b4532a; --c1:#1e6b48; /* Delhivery, Xpressbees: same colours as Main Output */
  --r250:#e2b597; --spk:#efdccd; --spk-on:#b4532a; --bar:#dca889; --bar-on:#b4532a;
  --shadow:none;
}""")
rep('body{margin:0;font-family:"Aptos Narrow","Aptos","Segoe UI",system-ui,sans-serif;background:var(--bg);color:var(--ink);font-size:14px}',
    'body{margin:0;font-family:"IBM Plex Sans",ui-sans-serif,system-ui,sans-serif;background:var(--bg);color:var(--ink);font-size:14px}\n.mono{font-family:"IBM Plex Mono",ui-monospace,monospace}')
rep("""header{background:linear-gradient(120deg,var(--navy),var(--navy2));color:#fff;padding:18px 28px 16px}""",
    """header{background:var(--card);border:1px solid var(--border);border-radius:14px;color:var(--ink);padding:16px 18px 14px;margin-bottom:14px}
header .kick{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:12px;letter-spacing:.06em;color:var(--copper);margin-bottom:2px}""")
rep("header h1{font-size:21px;margin:0;font-weight:700;letter-spacing:.2px}", "header h1{font-size:22px;margin:0;font-weight:600;letter-spacing:-.2px}")
rep("header .src{font-size:12.5px;opacity:.8;margin-top:3px}", "header .src{font-size:13px;color:var(--ink2);margin-top:4px}")
rep(".chip{font-size:12px;padding:4px 10px;border-radius:14px;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.22)}",
    ".chip{font-size:12px;padding:4px 10px;border-radius:999px;background:var(--ink-soft);color:var(--ink)}\n.dh .chip{background:rgba(255,248,243,.14);color:#fff8f3}")
rep(""".hbtn{font:inherit;font-size:13px;padding:7px 12px;border-radius:7px;border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.1);color:#fff;cursor:pointer}
.hbtn:hover{background:rgba(255,255,255,.2)}""", """.hbtn{font:inherit;font-size:13px;padding:8px 12px;border-radius:7px;border:1px solid var(--border);background:var(--surface);color:var(--ink);cursor:pointer}
.hbtn:hover{background:var(--ink-soft)}""")
rep(".wrap{padding:16px 28px 48px;max-width:1560px;margin:0 auto}", ".wrap{padding:0 0 32px;max-width:1560px;margin:0 auto}")
rep(".filters{display:flex;flex-wrap:wrap;gap:14px;align-items:flex-end;background:var(--card);border:1px solid var(--border);border-radius:10px;padding:12px 16px;position:sticky;top:8px;z-index:6;box-shadow:var(--shadow)}",
    ".filters{display:flex;flex-wrap:wrap;gap:14px;align-items:flex-end;background:var(--card);border:1px solid var(--border);border-radius:14px;padding:12px 16px;position:sticky;top:0;z-index:6}")
rep(".f label{font-size:10.5px;color:var(--ink3);font-weight:700;text-transform:uppercase;letter-spacing:.06em}",
    '.f label{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:11px;color:var(--copper);font-weight:500;text-transform:uppercase;letter-spacing:.06em}')
rep("select,input[type=text]{font:inherit;padding:6px 9px;border:1px solid #cfd4dd;border-radius:7px;background:#fff;min-width:118px;color:var(--ink)}",
    "select,input[type=text]{font:inherit;padding:7px 10px;border:1px solid var(--border);border-radius:7px;background:var(--surface);min-width:118px;color:var(--ink)}")
rep(".seg{display:inline-flex;background:#eef1f6;border-radius:8px;padding:3px}", ".seg{display:inline-flex;background:var(--ink-soft);border-radius:8px;padding:3px}")
rep(".seg button.on{background:#fff;color:var(--navy);font-weight:700;box-shadow:0 1px 3px rgba(0,0,0,.12)}", ".seg button.on{background:var(--ink);color:#fff8f3;font-weight:500}")
rep(".btn{font:inherit;padding:6px 12px;border:1px solid #cfd4dd;border-radius:7px;background:#fff;cursor:pointer;color:var(--ink)}", ".btn{font:inherit;padding:7px 12px;border:1px solid var(--border);border-radius:7px;background:var(--surface);cursor:pointer;color:var(--ink)}")
rep(".btn:hover{background:#f2f5fa}", ".btn:hover{background:var(--ink-soft)}")
rep(".kpi{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:12px 14px 10px;box-shadow:var(--shadow);position:relative;overflow:hidden}",
    ".kpi{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:12px 14px 10px;position:relative;overflow:hidden}")
rep(".kpi:hover{border-color:#9dc8f7;box-shadow:0 4px 14px rgba(37,125,224,.14)}.kpi:before{content:\"\";position:absolute;left:0;top:0;bottom:0;width:3px;background:var(--bar)}",
    ".kpi:hover{border-color:var(--copper)}.kpi:before{content:\"\";position:absolute;left:0;top:0;bottom:0;width:3px;background:var(--copper)}")
rep(".kpi .l{font-size:12px;color:var(--ink2);font-weight:600}", ".kpi .l{font-size:12px;color:var(--ink2);font-weight:500}")
rep(".kpi .v{font-size:27px;font-weight:700;margin-top:3px;letter-spacing:-.3px}", ".kpi .v{font-size:26px;font-weight:600;margin-top:3px;letter-spacing:-.3px}")
rep(".card{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px 18px 16px;box-shadow:var(--shadow);min-width:0}",
    ".card{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:14px 18px 16px;min-width:0}\n.stackcol{display:flex;flex-direction:column;gap:12px;min-width:0}")
rep(".card h2{font-size:15.5px;margin:0}", ".card h2{font-size:15.5px;margin:0;font-weight:600}")
for a, b in [(".hbar:hover{background:#f2f6fc}", ".hbar:hover{background:var(--surface)}"), (".hbar.sel{background:#e6effb}", ".hbar.sel{background:var(--copper-soft)}"),
             (".hbar.sel .nm{font-weight:700;color:var(--navy)}", ".hbar.sel .nm{font-weight:600;color:var(--copper)}"),
             ("th{background:var(--navy);color:#fff;font-weight:600;padding:8px;", "th{background:var(--surface);color:var(--ink2);font-weight:500;font-size:12px;padding:9px 8px;border-bottom:1px solid var(--border);"),
             ("tbody tr:hover td{background:#f2f6fc}", "tbody tr:hover td{background:var(--surface)}"),
             (".up{color:#0a7a1f;font-weight:600} .dn{color:#c62828;font-weight:600}", ".up{color:var(--pine);font-weight:600} .dn{color:var(--brick);font-weight:600}"),
             (".tag{font-size:11px;padding:2px 7px;border-radius:10px;background:#eef2f8;color:#34405a;white-space:nowrap}", ".tag{font-size:11px;padding:2px 8px;border-radius:999px;background:var(--ink-soft);color:var(--ink);white-space:nowrap}"),
             (".rk{display:inline-block;width:22px;height:22px;line-height:22px;border-radius:50%;background:#eef2f8;font-size:12px;font-weight:700;color:var(--navy)}", ".rk{display:inline-block;width:22px;height:22px;line-height:22px;border-radius:50%;background:var(--ink-soft);font-size:12px;font-weight:600;color:var(--ink)}"),
             (".rk.t3{background:#338ced;color:#fff}", ".rk.t3{background:var(--copper);color:#fff8f3}"),
             ("#tip{position:fixed;pointer-events:none;background:#16202f;", "#tip{position:fixed;pointer-events:none;background:#1c1915;"),
             (".mv:hover{background:#f2f6fc}", ".mv:hover{background:var(--surface)}"),
             (".heat td.c{min-width:78px;border-bottom:2px solid #fff;border-right:2px solid #fff}", ".heat td.c{min-width:78px;border-bottom:2px solid var(--card);border-right:2px solid var(--card)}"),
             ("#drawer{position:fixed;top:0;right:0;height:100%;width:min(560px,96vw);background:#fff;", "#drawer{position:fixed;top:0;right:0;height:100%;width:min(560px,96vw);background:var(--card);"),
             (".dk div{background:#f5f7fb;border-radius:8px;padding:9px 11px}", ".dk div{background:var(--surface);border-radius:8px;padding:9px 11px}"),
             (".dk .v{font-size:19px;font-weight:700;margin-top:2px}", ".dk .v{font-size:19px;font-weight:600;margin-top:2px}"),
             ("#kmodal{background:#fff;border-radius:12px;", "#kmodal{background:var(--card);border-radius:14px;"),
             (".kstats div{background:#f5f8fd;border-radius:8px;padding:10px 12px}", ".kstats div{background:var(--surface);border-radius:8px;padding:10px 12px}"),
             (".shr:hover{background:#f2f6fc}", ".shr:hover{background:var(--surface)}"),
             (".shr .t{height:10px;background:#f1f4f9;border-radius:0 4px 4px 0}", ".shr .t{height:10px;background:var(--surface);border-radius:0 4px 4px 0}"),
             (".lc label{font-size:11px;color:var(--ink3);font-weight:700;text-transform:uppercase;letter-spacing:.05em}", '.lc label{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:11px;color:var(--ink3);font-weight:500;text-transform:uppercase;letter-spacing:.05em}'),
             (".mv h3,.movers h3{font-size:12.5px;margin:0 0 6px;color:var(--ink2);text-transform:uppercase;letter-spacing:.05em}", '.mv h3,.movers h3{font-family:"IBM Plex Mono",ui-monospace,monospace;font-weight:500;font-size:12px;margin:0 0 6px;color:var(--copper);text-transform:uppercase;letter-spacing:.05em}')]:
    rep(a, b)
rep("</style>", """.dh{background:var(--ink)!important;color:#fff8f3}
.segdot{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:6px;vertical-align:0}
@media(max-width:700px){.movers{grid-template-columns:1fr}.mv{grid-template-columns:minmax(90px,130px) 1fr 70px}.kpis{grid-template-columns:repeat(2,1fr)}.hbar{grid-template-columns:minmax(90px,130px) 1fr 96px}}
</style>
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500&family=IBM+Plex+Sans:wght@400;500;600&display=swap" rel="stylesheet" media="print" onload="this.media='all'">""")

# ---------- header + layout ----------
rep("""<header>
  <div class="hrow">
    <div><h1>D2C and E-commerce Shipment Dashboard</h1><div class="src" id="srcLabel"></div></div>""", """<div class="wrap">
<header>
  <div class="hrow">
    <div><div class="kick">D2C ANALYSIS · CLIENT LEVEL</div><h1>D2C and E-commerce Shipments</h1><div class="src" id="srcLabel"></div></div>""")
rep("""  <div class="chips" id="chips"></div>
</header>
<div class="wrap">""", """  <div class="chips" id="chips"></div>
</header>""")
rep("""    <div class="f"><label>Carrier</label><select id="carrier"></select></div>""",
    """    <div class="f"><label>Carrier</label><select id="carrier"></select></div>
    <div class="f"><label>Client type</label><select id="segsel"></select></div>""")
rep('<div class="legend"><span><span class="sw" style="background:#6aabf1"></span>Delhivery</span><span><span class="sw" style="background:#f9a273"></span>Xpressbees</span></div>',
    '<div class="legend"><span><span class="sw" style="background:var(--c0)"></span>Delhivery</span><span><span class="sw" style="background:var(--c1)"></span>Xpressbees</span></div>', 2)
rep("""    <div class="card"><h2>Business model mix</h2><div class="sub" id="modelSub"></div><div id="modelMix"></div></div>""",
    """    <div class="stackcol">
      <div class="card"><h2>Business model mix</h2><div class="sub" id="modelSub"></div><div id="modelMix"></div></div>
      <div class="card"><h2>Customer segmentation</h2><div class="sub" id="segSub"></div><div id="segMix"></div></div>
    </div>""")

# ---------- JS ----------
rep("const DEF={ptype:'Q',period:null,cat:'Fashion',model:D2C,carrier:'ALL',", "const DEF={ptype:'Q',period:null,cat:'Fashion',model:D2C,carrier:'ALL',seg:'ALL',")
rep("const RAMP=['#cce3fd','#9dc8f7','#6aabf1','#338ced','#2370cd','#1757ac','#0e3d7e'];", "const RAMP=['#f6e4d6','#efcfb7','#e5b08f','#d58c65','#c06c43','#a14f2a','#7c3a1d'];\nconst CC=['#b4532a','#1e6b48'], SEGC=['#b4532a','#1e6b48','#8a6240','#c4a484','#6f675e'];")
rep("R=DATA.rows.map(r=>{const p=P[r[0]];return{p:r[0],m:DATA.months[r[1]],c:r[2],s:r[3],rto:r[4]==null?null:r[4],g:(p.model===D2C&&p.asp)?r[3]*p.asp:0};});",
    "SEGS=DATA.segments||['B2C e-commerce'];\n  R=DATA.rows.map(r=>{const p=P[r[0]];return{p:r[0],m:DATA.months[r[1]],c:r[2],s:r[3],rto:r[4]==null?null:r[4],t:r[5]||0,g:(p.model===D2C&&p.asp)?r[3]*p.asp:0};});")
rep("let P,R;", "let P,R,SEGS;")
rep("""  $('carrier').innerHTML='<option value="ALL">All carriers</option>'+DATA.carriers.map((c,i)=>`<option value="${i}">${esc(c)}</option>`).join('');""",
    """  $('carrier').innerHTML='<option value="ALL">All carriers</option>'+DATA.carriers.map((c,i)=>`<option value="${i}">${esc(c)}</option>`).join('');
  $('segsel').innerHTML='<option value="ALL">All client types</option>'+SEGS.map((c,i)=>`<option value="${i}">${esc(c)}</option>`).join('');""")
rep("function syncControls(){ $('cat').value=S.cat;$('model').value=S.model;$('carrier').value=S.carrier;", "function syncControls(){ $('cat').value=S.cat;$('model').value=S.model;$('carrier').value=S.carrier;$('segsel').value=S.seg;")
rep("  if(!o.ignoreCarrier&&S.carrier!=='ALL'&&r.c!==+S.carrier)return false;", "  if(!o.ignoreCarrier&&S.carrier!=='ALL'&&r.c!==+S.carrier)return false;\n  if(!o.ignoreSeg&&S.seg!=='ALL'&&r.t!==+S.seg)return false;")
rep("const scopeTxt=()=>[catTxt(),modTxt(),carTxt(),plab()].join(' | ');", "const segTxt=()=>S.seg==='ALL'?'All client types':SEGS[+S.seg];\nconst scopeTxt=()=>[catTxt(),modTxt(),carTxt(),segTxt(),plab()].join(' | ');")
rep("[['Period',plab()],['Category',catTxt()],['Model',modTxt()],['Carrier',carTxt()]]", "[['Period',plab()],['Category',catTxt()],['Model',modTxt()],['Carrier',carTxt()],['Client type',segTxt()]]")
# carrier colours in charts
rep('fill="#6aabf1"', 'fill="${CC[0]}"', 4)
rep('fill="#f9a273"', 'fill="${CC[1]}"', 2)
rep('background:#6aabf1"></div>`', 'background:${CC[0]}"></div>`')
rep('background:#f9a273"></div>`', 'background:${CC[1]}"></div>`')
rep('<span class="sw" style="background:#6aabf1"></span>${DATA.carriers[0]}</span><span><span class="sw" style="background:#f9a273"></span>${DATA.carriers[1]}',
    '<span class="sw" style="background:${CC[0]}"></span>${DATA.carriers[0]}</span><span><span class="sw" style="background:${CC[1]}"></span>${DATA.carriers[1]}')
rep("fill=\"${g>=0?'#0a7a1f':'#c62828'}\"", "fill=\"${g>=0?'#1e6b48':'#8e3b31'}\"")
rep("fill=\"${up?'#0a7a1f':'#c62828'}\"", "fill=\"${up?'#1e6b48':'#8e3b31'}\"")
rep("${up.map(a=>line(a,'#6aabf1')).join('')", "${up.map(a=>line(a,'#7fae95')).join('')")
rep("${dn.map(a=>line(a,'#f39a9a')).join('')", "${dn.map(a=>line(a,'#d9a197')).join('')")
rep("rampC(t*.999*0.58):'#f5f6f8'", "rampC(t*.999*0.58):'var(--surface)'")
# customer segmentation card
rep("""  const cm=new Map(),cs=new Map();let ct=0;""", """  const sm=new Map();let st=0;
  for(const r of R){if(!match(r,{ignoreSeg:true}))continue;const k=SEGS[r.t];sm.set(k,(sm.get(k)||0)+r.s);st+=r.s;}
  $('segSub').textContent='Client type of the shipping accounts | Forward shipments | '+[catTxt(),modTxt(),carTxt(),plab()].join(' | ')+' | Click to filter';
  hbars($('segMix'),[...sm].sort((a,b)=>b[1]-a[1]),S.seg==='ALL'?null:SEGS[+S.seg],fmtM,st,k=>{const i=String(SEGS.indexOf(k));S.seg=S.seg===i?'ALL':i;render();},
    k=>`<br>${({'B2C e-commerce':'Marketplace and brand accounts shipping to consumers','B2B':'Business supply: wholesale, kirana, industrial, accounts tagged B2B','Franchise / C2C':'Courier franchises and person-to-person','Logistics / 3PL':'Shipping aggregators and other 3PLs booking on behalf of sellers','BFSI':'Banks, cards, insurance, fintech dispatch'})[k]||''}`);
  $('segMix').querySelectorAll('.hbar').forEach(d=>{const i=SEGS.indexOf(d.dataset.k);d.querySelector('.b').style.background=SEGC[i]||'var(--bar-on)';d.querySelector('.nm').insertAdjacentHTML('afterbegin',`<span class="segdot" style="background:${SEGC[i]}"></span>`);});
  const cm=new Map(),cs=new Map();let ct=0;""")
# player table: B2B share
rep("const get=i=>{let a=agg.get(i);if(!a){a={i,s:0,g:0,c:[0,0],ps:0,pg:0,ys:0,yg:0,", "const get=i=>{let a=agg.get(i);if(!a){a={i,s:0,g:0,c:[0,0],st:0,sb:0,ps:0,pg:0,ys:0,yg:0,")
rep("    if(match(r)){const a=get(r.p);a.s+=r.s;a.g+=r.g;a.c[r.c]+=r.s;}", "    if(match(r)){const a=get(r.p);a.s+=r.s;a.g+=r.g;a.c[r.c]+=r.s;}\n    if(match(r,{ignoreSeg:true})){const a=get(r.p);a.st+=r.s;if(r.t===1)a.sb+=r.s;}")
rep("dlsh:a.s?a.c[0]/a.s:0,", "dlsh:a.s?a.c[0]/a.s:0,b2b:a.st?a.sb/a.st:0,")
rep("['share','Share of '+(mt==='gmv'?'GMV':'shipments')],", "['share','Share of '+(mt==='gmv'?'GMV':'shipments')],['b2b','B2B %'],")
rep("+`<td><div class=\"share\">${pct(a.share)}<i style=\"width:${56*a.share/TBL.maxSh}px\"></i></div></td>${S.ptype==='Y'?'':`<td>${gTxt(a.gr)}</td>`}",
    "+`<td><div class=\"share\">${pct(a.share)}<i style=\"width:${56*a.share/TBL.maxSh}px\"></i></div></td><td>${a.b2b?pct(a.b2b):'-'}</td>${S.ptype==='Y'?'':`<td>${gTxt(a.gr)}</td>`}")
rep("out=[['Rank','Player','Category','Business Model','Present On','Forward Shipments','ASP (INR)','GMV (INR Cr)','Share','Growth vs Prior Period','YoY']];",
    "out=[['Rank','Player','Category','Business Model','Present On','Forward Shipments','ASP (INR)','GMV (INR Cr)','Share','B2B %','Growth vs Prior Period','YoY']];")
rep("(a.share*100).toFixed(2)+'%',a.gr==null", "(a.share*100).toFixed(2)+'%',(a.b2b*100).toFixed(1)+'%',a.gr==null")
# drawer: client-type split of the player
rep("  const tot=mc.map(x=>x[0]+x[1]),all=tot.reduce((a,b)=>a+b,0),", "  const sp=SEGS.map(()=>0);for(const r of R)if(r.p===i)sp[r.t]+=r.s;\n  const tot=mc.map(x=>x[0]+x[1]),all=tot.reduce((a,b)=>a+b,0),")
rep("  <h3>Monthly forward shipments by carrier</h3>", "  <h3>Customer segmentation (all months)</h3><div class=\"conc\">${sp.map((v,k)=>v&&all?`<div style=\"width:${100*v/all}%;background:${SEGC[k]};color:#fff8f3\" data-tip=\"${esc(`<b>${SEGS[k]}</b><br>${fmtN(v)} | ${pct(v/all)}`)}\">${v/all>.12?pct(v/all):''}</div>`:'').join('')}</div><div class=\"concl\">${sp.map((v,k)=>v?`<span><span class=\"segdot\" style=\"background:${SEGC[k]}\"></span>${SEGS[k]} ${pct(v/all)}</span>`:'').join('')}</div>\n  <h3>Monthly forward shipments by carrier</h3>")
# CSV data download / upload with client type
rep("$('btnData').onclick=()=>{const out=[['Player','Month','Carrier','Category','Business Model','Forward Shipments','ASP']];\n  for(const r of DATA.rows){const p=DATA.players[r[0]];out.push([p[0],DATA.months[r[1]],DATA.carriers[r[2]],p[1],p[2],r[3],p[3]]);}",
    "$('btnData').onclick=()=>{const out=[['Player','Month','Carrier','Category','Business Model','Forward Shipments','ASP','Client Type']];\n  for(const r of DATA.rows){const p=DATA.players[r[0]];out.push([p[0],DATA.months[r[1]],DATA.carriers[r[2]],p[1],p[2],r[3],p[3],SEGS[r[5]||0]]);}")
rep("iR=ix(['rto']);", "iR=ix(['rto']),iT=ix(['client type']);const segs=['B2C e-commerce'];")
rep("const rt=iR>=0?num(r[iR]):null;out.push([n,m,c,s,isFinite(rt)?rt:null]);}", "const rt=iR>=0?num(r[iR]):null;const tn=iT>=0&&r[iT].trim()?r[iT].trim():'B2C e-commerce';if(!segs.includes(tn))segs.push(tn);out.push([n,m,c,s,isFinite(rt)?rt:null,segs.indexOf(tn)]);}")
rep("players:names.map(n=>pl.get(n)),rows:out.filter(r=>car.indexOf(r[2])<2).map(r=>[idx.get(r[0]),months.indexOf(r[1]),car.indexOf(r[2]),r[3],r[4]])};",
    "players:names.map(n=>pl.get(n)),segments:segs,rows:out.filter(r=>car.indexOf(r[2])<2).map(r=>[idx.get(r[0]),months.indexOf(r[1]),car.indexOf(r[2]),r[3],r[4],r[5]])};")
rep("Forward Shipments, ASP. \"Download data (CSV)\"", "Forward Shipments, ASP, optional Client Type. \"Download data (CSV)\"")
rep("$('carrier').onchange=e=>{S.carrier=e.target.value;render();};", "$('carrier').onchange=e=>{S.carrier=e.target.value;render();};\n$('segsel').onchange=e=>{S.seg=e.target.value;render();};")
# portal-uploaded months carry the client type too
rep("for(const [n,f,r] of X[m].rows){let i=idx.get(n);if(i==null){DATA.players.push([n,'Others','Unclassified',null,'']);i=DATA.players.length-1;idx.set(n,i);}DATA.rows.push([i,mi,0,f,r]);}}",
    "for(const [n,f,r,t] of X[m].rows){let i=idx.get(n);if(i==null){DATA.players.push([n,'Others','Unclassified',null,'']);i=DATA.players.length-1;idx.set(n,i);}DATA.rows.push([i,mi,0,f,r,t||0]);}}")
# notes
rep("    Players with under 500 forward shipments", """    <b>Customer segmentation</b> (client type) is read from each shipping account's name, with the same rules as the Supply × Demand page: B2B (wholesale, kirana, industrial supply, accounts tagged B2B), Franchise / C2C, Logistics / 3PL (shipping aggregators booking for sellers), BFSI; everything else is B2C e-commerce. A player's shipments are split by the client type of its accounts, so totals do not change. "B2B %" in the table is the B2B part of each player's shipments in the selection.
    <br>Players with under 500 forward shipments""")


# ---------- business model with no clients in the selected category -> switch Category to All (user decision 2026-12-22) ----------
rep("""    <button class="btn" id="reset">Reset</button>
  </div>""", """    <button class="btn" id="reset">Reset</button>
  </div>
  <div id="fnote" class="fnote hide"></div>""")
rep(".hide{display:none!important}", ".hide{display:none!important}\n.fnote{margin-top:10px;padding:8px 12px;border-radius:8px;background:var(--copper-soft);color:var(--ink);font-size:13px}")
rep("$('model').onchange=e=>{S.model=e.target.value;render();};", """function fnote(t){$('fnote').textContent=t;$('fnote').classList.toggle('hide',!t);}
function modelPicked(){if(S.model!=='ALL'&&S.cat!=='ALL'&&!R.some(r=>P[r.p].model===S.model&&P[r.p].cat===S.cat)){const c=S.cat;S.cat='ALL';fnote(`No ${S.model} clients in ${c}, so Category is set to All categories.`);}else fnote('');}
$('model').onchange=e=>{S.model=e.target.value;modelPicked();render();};""")
rep("k=>{S.model=S.model===k?'ALL':k;render();}", "k=>{S.model=S.model===k?'ALL':k;modelPicked();render();}")
rep("$('cat').onchange=e=>{S.cat=e.target.value;render();};", "$('cat').onchange=e=>{S.cat=e.target.value;fnote('');render();};")
rep("$('reset').onclick=()=>{Object.assign(S,JSON.parse(JSON.stringify(DEF)));", "$('reset').onclick=()=>{Object.assign(S,JSON.parse(JSON.stringify(DEF)));fnote('');")


# ---------- client type: the client's business model wins where it names a type (user decision 2026-12-22) ----------
rep("  R=DATA.rows.map(r=>{const p=P[r[0]];return{p:r[0],m:DATA.months[r[1]],c:r[2],s:r[3],rto:r[4]==null?null:r[4],t:r[5]||0,",
    "  R=DATA.rows.map(r=>{const p=P[r[0]];return{p:r[0],m:DATA.months[r[1]],c:r[2],s:r[3],rto:r[4]==null?null:r[4],t:segOf(p.model,r[5]),")
rep("let P,R,SEGS;", """let P,R,SEGS;
/* Business models that already name a client type decide it for the whole client; account names decide for everyone else. */
const MODEL_SEG={'B2B':'B2B','Courier Franchise / C2C':'Franchise / C2C','Shipping Aggregator':'Logistics / 3PL','B2C BFSI':'BFSI'};
const segOf=(model,t)=>{const i=SEGS.indexOf(MODEL_SEG[model]);return i>=0?i:(t||0);};""")
rep("out.push([p[0],DATA.months[r[1]],DATA.carriers[r[2]],p[1],p[2],r[3],p[3],SEGS[r[5]||0]]);", "out.push([p[0],DATA.months[r[1]],DATA.carriers[r[2]],p[1],p[2],r[3],p[3],SEGS[segOf(p[2],r[5])]]);")
rep("everything else is B2C e-commerce. A player's shipments are split by the client type of its accounts, so totals do not change.",
    "everything else is B2C e-commerce. Clients whose business model already names a type count fully as that type (B2B, Courier Franchise / C2C, Shipping Aggregator = Logistics / 3PL, B2C BFSI = BFSI); for all other clients the shipments are split by the client type of their accounts (for example the Limeroad B2B account inside Limeroad). Totals do not change.")

DATA = json.load(open(data_path))
DATA["label"] = "Delhivery (Dec'25-Nov'26) + Xpressbees (May-Nov'26) forward shipments, raw Expert data"
html = s.replace("let DATA = {/*data*/};", "let DATA = " + json.dumps(DATA, separators=(",", ":"), ensure_ascii=False) + ";")
assert html != s
for o in outs:
    open(o, "w", encoding="utf-8").write(html); print("wrote", o, len(html))
