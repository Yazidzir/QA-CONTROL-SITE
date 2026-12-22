"""Page « Champ PV » : dessin du champ photovoltaïque (ouvrage 212).

On sélectionne des sous-champs / quarts / lignes / tables, l'objet du RFI est écrit
au format du registre, puis le générateur s'ouvre prérempli.
Le dessin est schématique : 36 sous-champs × 4 quarts (A-D) × 18 lignes × 4 tables
(= 10 368 tables, comme le plan de masse). Réglable dans modeles/champ_pv.json.
"""
import json
import os
import re

from flask import jsonify, render_template_string

import modeles

CODE = "212"
CFG_PATH = os.path.join(modeles.DIR, "champ_pv.json")
DEFAULT_CFG = {"sous_champs": 36, "colonnes": 6, "quarts": ["A", "B", "C", "D"], "lignes": 18, "tables": 4}

# type de travail -> mots qui le reconnaissent dans le nom du RFI au registre
TRAVAUX = {
    "beton": r"b[ée]tonnage.*micro",
    "fouille": r"fond\s+de\s+fouille",
    "gm": r"inspection\s+m[ée]canique",
}
HEAD_RE = re.compile(r"(?i)(?:champs?|\bet)\s+(\d{1,2})\s*([A-D])(?![A-Za-z])")
# parenthèse fermante facultative en fin de texte : nom de fichier coupé par la limite de longueur de Windows
ROW_RE = re.compile(r"(\d{1,2})\s*\(\s*(\d{1,2}(?:\s*-\s*\d{1,2})*)\s*(?:\)|$)")
PAIR_RE = re.compile(r"\(\s*(\d{1,2})\s*-\s*(\d{1,2})\s*\)")


def load_cfg():
    cfg = dict(DEFAULT_CFG)
    try:
        with open(CFG_PATH, encoding="utf-8") as f:
            cfg.update(json.load(f))
    except FileNotFoundError:
        os.makedirs(modeles.DIR, exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except (OSError, ValueError):
        pass
    return cfg


def parse_name(text, nb_tables=4):
    """« … sous champ 13 A 16(01-02-03-04), 17(01-02), et 13 B 01(01-02-03-04) »
    -> {("13","A"): {16: {1,2,3,4}, 17: {1,2}}, ("13","B"): {1: {...}}}.
    Gère aussi l'ancien format « 02 B (01-04) et (01-03) » (ligne-table).
    Un quart cité sans ligne -> {} (quart entier, ex. inspection mécanique)."""
    heads = list(HEAD_RE.finditer(text))
    out = {}
    for i, h in enumerate(heads):
        seg = text[h.end(): heads[i + 1].start() if i + 1 < len(heads) else len(text)]
        rows = out.setdefault((str(int(h.group(1))), h.group(2).upper()), {})
        for m in ROW_RE.finditer(seg):
            tabs = [int(t) for t in re.split(r"\s*-\s*", m.group(2))]
            rows.setdefault(int(m.group(1)), set()).update(t for t in tabs if 1 <= t <= nb_tables)
        if not rows:
            for m in PAIR_RE.finditer(seg):
                rows.setdefault(int(m.group(1)), set()).add(int(m.group(2)))
    return out


def register(app, load_config, register_entries, file_re):

    @app.route("/champ-pv")
    def champ_pv_page():
        return render_template_string(PAGE)

    @app.route("/api/champ_pv")
    def api_champ_pv():
        cfg = load_cfg()
        rows, quarts = {}, {}
        for e in register_entries(load_config()):
            if e["code"] != CODE:
                continue
            objet = file_re.sub("", e["name"]).lstrip(" _-")
            kind = next((k for k, rx in TRAVAUX.items() if re.search(rx, objet, re.I)), None)
            if not kind:
                continue
            ref = {"t": kind, "n": e["num"], "r": e["rouge"], "d": e["date"]}
            for (sc, q), lines in parse_name(objet, cfg["tables"]).items():
                key = sc + q
                if not lines:
                    quarts.setdefault(key, []).append(ref)
                for li, tabs in lines.items():
                    for t in tabs:
                        rows.setdefault(key, {}).setdefault(str(li), {}).setdefault(str(t), []).append(ref)
        return jsonify({"cfg": cfg, "rows": rows, "quarts": quarts})


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Champ PV — RFI</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318;
 --free:#d7dde6;--done:#2e9d62;--red:#e8892b;--sel:#1f5fbf}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1400px;margin:0 auto;padding:20px;display:grid;grid-template-columns:minmax(0,1.25fr) minmax(0,1fr);gap:20px}
@media(max-width:1000px){main{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 18px;margin-bottom:20px}
.card h2{font-size:15px;margin:0 0 12px;font-weight:600}
label.l{display:block;font-size:12px;color:var(--mut);margin:0 0 4px;font-weight:600;text-transform:uppercase;letter-spacing:.03em}
select,textarea{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:9px 16px;font:inherit;font-weight:600;cursor:pointer}
.btn.sec{background:#e8edf5;color:var(--ink);padding:6px 11px;font-size:12.5px}.btn:disabled{opacity:.45;cursor:default}
.small{font-size:12px;color:var(--mut)}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--mut);margin-bottom:10px}
.legend i{display:inline-block;width:12px;height:12px;border-radius:2px;vertical-align:-2px;margin-right:4px}
svg{width:100%;height:auto;user-select:none;display:block}
.q{cursor:pointer}.q:hover rect.qb{stroke:#1d2330;stroke-width:2}
.tb{cursor:pointer}.tb:hover{stroke:#1d2330;stroke-width:1.5}
.rl{cursor:pointer;font-size:11px;fill:#1d2330;font-weight:600}.rl:hover{fill:var(--acc)}
.name{font-family:Consolas,monospace;font-size:12.5px;background:#f6f8fb;border:1px dashed var(--line);padding:8px 10px;border-radius:6px;word-break:break-word;min-height:38px}
#tip{position:fixed;pointer-events:none;background:#1d2330;color:#fff;font-size:12px;padding:5px 8px;border-radius:5px;display:none;z-index:9;max-width:320px}
.bar{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0}
</style></head><body>
<header><h1>Champ photovoltaïque</h1><span class="small" style="color:#aab3c5">ouvrage 212 · cliquez un quart, puis les lignes ou les tables</span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/non-faits'">RFI non faits</button>
<button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
<div>
 <div class="card">
  <h2>Vue d'ensemble <span class="small" id="sum"></span></h2>
  <div class="legend"><span><i style="background:var(--free)"></i>pas de RFI</span><span><i style="background:var(--done)"></i>RFI fait</span>
   <span><i style="background:var(--red)"></i>au registre, non fait (rouge)</span><span><i style="background:var(--sel)"></i>sélection</span></div>
  <svg id="map"></svg>
  <p class="small" style="margin:8px 0 0">Dessin schématique (quarts A B en haut, C D en bas). L'avancement affiché est celui du type de travail choisi à droite.</p>
 </div>
</div>
<div>
 <div class="card">
  <h2>1. Type de travail</h2>
  <select id="kind">
   <option value="beton">GC — Réception travaux de bétonnage micropieux (par ligne)</option>
   <option value="fouille">GC — Réception fond de fouille des micropieux (par ligne)</option>
   <option value="gm">GM — Inspection mécanique du montage des structures porteuses (quart entier)</option>
  </select>
 </div>
 <div class="card" id="detailCard">
  <h2>2. <span id="qTitle">Choisissez un quart sur le plan</span></h2>
  <div class="bar" id="qBar" hidden>
   <button class="btn sec" onclick="selQuart(true)">Tout le quart</button>
   <button class="btn sec" onclick="selFree()">Lignes sans RFI</button>
   <button class="btn sec" onclick="selQuart(false)">Vider ce quart</button>
  </div>
  <svg id="det"></svg>
  <p class="small" id="detHelp" style="margin:6px 0 0">Clic sur une ligne = la ligne entière (sélection / désélection). Maj+clic = toutes les lignes depuis la dernière cliquée.</p>
 </div>
 <div class="card">
  <h2>3. RFI</h2>
  <div style="display:flex;gap:10px;align-items:end;margin-bottom:12px"><div><label class="l">Date du RFI</label>
   <input id="date" type="date" style="padding:7px 10px;border:1px solid var(--line);border-radius:6px;font:inherit"></div>
   <button class="btn sec" onclick="$('date').value=today()">Aujourd'hui</button></div>
  <label class="l">Objet (repris tel quel dans le générateur)</label>
  <div class="name" id="preview"></div>
  <div class="small" id="selInfo" style="margin-top:6px"></div>
  <div id="warn" class="small" style="color:var(--warn);margin-top:6px"></div>
  <div class="bar" style="justify-content:flex-end;margin-bottom:0">
   <button class="btn sec" onclick="clearAll()">Tout désélectionner</button>
   <button class="btn" id="go" onclick="go()" disabled>Créer le RFI →</button></div>
 </div>
</div>
</main>
<div id="tip"></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const p2=n=>String(n).padStart(2,'0');
const api=async u=>{const r=await fetch(u);if(r.status===401){location.href='/login?next=/champ-pv';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
let D=null,C=null,CUR=null,LAST=null;
const SEL=new Map();            // "13A" -> Map(ligne -> Set(tables))
const SELQ=new Set();           // quarts entiers (inspection mécanique)
const KIND=()=>$('kind').value;
const isGM=()=>KIND()==='gm';
const OBJ={beton:'Réception travaux de bétonnage micropieux sous champ',fouille:'Réception fond de fouille des micropieux sous champ',gm:'Inspection Mécanique du montage des structures porteuse sous champ'};
const DISC={beton:'GC',fouille:'GC',gm:'GM'};

function refs(key,li,t){return (((D.rows[key]||{})[li]||{})[t]||[]).filter(r=>r.t===KIND())}
function qrefs(key){return (D.quarts[key]||[]).filter(r=>r.t===KIND())}
function state(rs){if(!rs.length)return 'free';return rs.some(r=>!r.r)?'done':'red'}
const COL={free:'var(--free)',done:'var(--done)',red:'var(--red)'};
function quartStats(key){
  if(isGM()){const s=state(qrefs(key));return {done:s==='done'?1:0,red:s==='red'?1:0,tot:1,s}}
  let done=0,red=0;const tot=C.lignes*C.tables;
  for(let li=1;li<=C.lignes;li++)for(let t=1;t<=C.tables;t++){const s=state(refs(key,li,t));if(s==='done')done++;else if(s==='red')red++}
  return {done,red,tot};
}
function selCount(key){const m=SEL.get(key);if(!m)return 0;let n=0;m.forEach(s=>n+=s.size);return n}

function drawMap(){
  const cols=C.colonnes,rowsN=Math.ceil(C.sous_champs/cols),W=120,H=96,G=14;
  let h='',all=0,dn=0;
  for(let i=0;i<C.sous_champs;i++){
    const sc=i+1,x=(i%cols)*(W+G)+G,y=Math.floor(i/cols)*(H+G+14)+G+14;
    h+=`<text x="${x+W/2}" y="${y-4}" text-anchor="middle" font-size="12" font-weight="600" fill="#1d2330">Sous-champ ${sc}</text>`;
    C.quarts.forEach((q,j)=>{
      const key=sc+q,qx=x+(j%2)*W/2,qy=y+Math.floor(j/2)*H/2,st=quartStats(key);
      const sel=isGM()?SELQ.has(key):selCount(key)>0;
      const pd=st.done/st.tot,pr=st.red/st.tot;all+=st.tot;dn+=st.done;
      const w=W/2-3,hh=H/2-3;
      h+=`<g class="q" data-k="${key}" onclick="pickQuart('${key}')" onmousemove="tip(event,'${key}')" onmouseleave="tip()">
        <rect class="qb" x="${qx+1}" y="${qy+1}" width="${w}" height="${hh}" rx="3" fill="var(--free)" stroke="${CUR===key?'#1d2330':'#fff'}" stroke-width="${CUR===key?2.5:1}"/>
        <rect x="${qx+1}" y="${qy+1+hh*(1-pd)}" width="${w}" height="${hh*pd}" fill="var(--done)" pointer-events="none"/>
        <rect x="${qx+1}" y="${qy+1+hh*(1-pd-pr)}" width="${w}" height="${hh*pr}" fill="var(--red)" pointer-events="none"/>
        ${sel?`<rect x="${qx+3}" y="${qy+3}" width="${w-4}" height="${hh-4}" rx="2" fill="none" stroke="var(--sel)" stroke-width="3" pointer-events="none"/>`:''}
        <text x="${qx+1+w/2}" y="${qy+1+hh/2+5}" text-anchor="middle" font-size="14" font-weight="700" fill="#1d2330" pointer-events="none">${q}</text></g>`;
    });
  }
  const svg=$('map');svg.setAttribute('viewBox',`0 0 ${cols*(W+G)+G} ${rowsN*(H+G+14)+G}`);svg.innerHTML=h;
  $('sum').textContent=isGM()?`— ${dn} quarts inspectés sur ${all}`:`— ${dn} tables sur ${all} (${(100*dn/all).toFixed(1)} %)`;
}
function tip(ev,key){
  const T=$('tip');if(!ev){T.style.display='none';return}
  const st=quartStats(key);let s=`<b>${key.replace(/(\d+)/,'$1 ')}</b> — `;
  if(isGM()){const r=qrefs(key);s+=r.length?r.map(x=>`RFI ${x.n} du ${x.d}${x.r?' (non fait)':''}`).join('<br>'):'pas de RFI'}
  else s+=`${st.done}/${st.tot} tables faites${st.red?`, ${st.red} au registre non faites`:''}${selCount(key)?`<br>${selCount(key)} sélectionnée(s)`:''}`;
  T.innerHTML=s;T.style.display='block';T.style.left=(ev.clientX+14)+'px';T.style.top=(ev.clientY+12)+'px';
}

function pickQuart(key){
  if(isGM()){SELQ.has(key)?SELQ.delete(key):SELQ.add(key);CUR=key;LAST=null;render();return}
  CUR=key;LAST=null;render();
}
function drawDetail(){
  const svg=$('det');
  if(!CUR||isGM()){svg.innerHTML='';svg.removeAttribute('viewBox');$('qBar').hidden=true;
    $('qTitle').textContent=isGM()?'Cliquez les quarts à inspecter sur le plan (un clic = sélection / désélection)':'Choisissez un quart sur le plan';$('detHelp').hidden=isGM();return}
  $('qBar').hidden=false;$('detHelp').hidden=false;
  $('qTitle').textContent=`Sous-champ ${CUR.replace(/(\d+)/,'$1 — quart ')}`;
  const LW=40,TW=78,TH=17,G=5,m=SEL.get(CUR)||new Map();let h='';
  for(let li=1;li<=C.lignes;li++){
    const y=(li-1)*(TH+G)+4;
    h+=`<text class="rl" x="${LW-8}" y="${y+TH-4}" text-anchor="end" onclick="rowClick(event,${li})">${p2(li)}</text>`;
    for(let t=1;t<=C.tables;t++){
      const x=LW+(t-1)*(TW+G),rs=refs(CUR,li,t),st=state(rs),sel=m.has(li)&&m.get(li).has(t);
      const ti=rs.length?rs.map(r=>`RFI ${r.n} du ${r.d}${r.r?' (non fait)':''}`).join(', '):'pas de RFI';
      h+=`<rect class="tb" x="${x}" y="${y}" width="${TW}" height="${TH}" rx="2" fill="${sel?'var(--sel)':COL[st]}" stroke="${sel?'#0d3a80':'#fff'}" onclick="rowClick(event,${li})"><title>Ligne ${p2(li)} · table ${p2(t)} — ${esc(ti)}</title></rect>
        <text x="${x+TW/2}" y="${y+TH-5}" text-anchor="middle" font-size="10" fill="${sel||st!=='free'?'#fff':'#5b6576'}" pointer-events="none">${p2(li)}-${p2(t)}</text>`;
    }
  }
  svg.setAttribute('viewBox',`0 0 ${LW+C.tables*(TW+G)} ${C.lignes*(TH+G)+8}`);svg.innerHTML=h;
}
function getM(key){if(!SEL.has(key))SEL.set(key,new Map());return SEL.get(key)}
function setRow(m,li,on){if(on)m.set(li,new Set(Array.from({length:C.tables},(_,i)=>i+1)));else m.delete(li)}
function rowClick(ev,li){
  const m=getM(CUR),full=m.has(li)&&m.get(li).size===C.tables;
  if(ev.shiftKey&&LAST){const [a,b]=[Math.min(LAST,li),Math.max(LAST,li)];for(let i=a;i<=b;i++)setRow(m,i,true)}
  else setRow(m,li,!full);
  LAST=li;render();
}
function selQuart(on){if(!CUR)return;const m=getM(CUR);for(let li=1;li<=C.lignes;li++)setRow(m,li,on);render()}
function selFree(){if(!CUR)return;const m=getM(CUR);for(let li=1;li<=C.lignes;li++){let free=false;for(let t=1;t<=C.tables;t++)if(state(refs(CUR,li,t))==='free')free=true;if(free)setRow(m,li,true)}render()}
function clearAll(){SEL.clear();SELQ.clear();render()}

const order=k=>{const m=k.match(/^(\d+)([A-Z])$/);return +m[1]*10+C.quarts.indexOf(m[2])};
const fmtQ=k=>k.replace(/^(\d+)([A-Z])$/,'$1 $2');
function buildText(){
  if(isGM()){const ks=[...SELQ].sort((a,b)=>order(a)-order(b));return ks.length?OBJ.gm+' '+ks.map(fmtQ).join(' et '):''}
  const ks=[...SEL.keys()].filter(k=>selCount(k)).sort((a,b)=>order(a)-order(b));
  if(!ks.length)return '';
  return OBJ[KIND()]+' '+ks.map(k=>{
    const m=SEL.get(k);
    const rows=[...m.keys()].sort((a,b)=>a-b).map(li=>`${p2(li)}(${[...m.get(li)].sort((a,b)=>a-b).map(p2).join('-')})`);
    return fmtQ(k)+' '+rows.join(', ');
  }).join(', et ');
}
function render(){
  drawMap();drawDetail();
  const txt=buildText();$('preview').textContent=txt||'— rien de sélectionné —';$('go').disabled=!txt;
  // avertit si la sélection contient des tables qui ont déjà un RFI de ce type
  let n=0,dup=[];
  if(isGM()){n=SELQ.size;SELQ.forEach(k=>{const r=qrefs(k);if(r.length)dup.push(`${fmtQ(k)} (RFI ${r.map(x=>x.n).join(', ')})`)})}
  else SEL.forEach((m,k)=>m.forEach((s,li)=>{n++;const nums=new Set();s.forEach(t=>refs(k,li,t).forEach(r=>nums.add(r.n)));if(nums.size)dup.push(`${fmtQ(k)} ligne ${p2(li)} (RFI ${[...nums].join(', ')})`)}));
  $('selInfo').textContent=n?(isGM()?`${n} quart(s) sélectionné(s)`:`${n} ligne(s) sélectionnée(s)`):'';
  $('warn').textContent=dup.length?`⚠ Déjà au registre pour ce travail : ${dup.slice(0,6).join(' · ')}${dup.length>6?` … (+${dup.length-6})`:''}`:'';
}
function go(){
  const q=new URLSearchParams({sys:'212',disc:DISC[KIND()],short:buildText(),date:$('date').value,from:'champ'});
  location.href='/?'+q;
}
const today=()=>{const d=new Date();return new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10)};
$('date').value=today();
$('kind').onchange=()=>{LAST=null;render()};
api('/api/champ_pv').then(d=>{D=d;C=d.cfg;render()}).catch(e=>$('preview').textContent=e.message);
</script></body></html>"""
