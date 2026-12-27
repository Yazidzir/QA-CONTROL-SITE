"""Menu latéral commun à toutes les pages du bureau.

Ajouté automatiquement (after_request) en bas de chaque page listée dans PAGES : pas besoin de modifier les pages.
Le menu est construit dans le navigateur d'après les droits du compte (/api/me) ; il peut être ouvert,
réduit aux icônes ou caché (choix gardé dans le navigateur). Les boutons de navigation des en-têtes,
devenus doublons, sont masqués.
"""
from flask import Response, session, request

import auth

PAGES = {"/", "/registre", "/non-faits", "/champ-pv", "/plans", "/essais-beton", "/essais-compactage", "/guerites", "/implantation", "/ptw", "/permis-rfi", "/permis",
         "/declarations", "/referentiel-chantier", "/panneaux", "/suivis", "/admin/utilisateurs", "/reglages"}

TAG = b'<script src="/menu.js"></script>'

MENU_JS = r"""(function(){
if(window.__sideMenu)return;window.__sideMenu=1;
const GROUPES=[
 ['RFI',[
  ['/','📝','Générateur RFI','generateur'],
  ['/registre','📒','Registre','generateur'],
  ['/non-faits','⚠️','RFI non faits','generateur','nf'],
  ['/#controle','✅','Contrôle de cohérence','generateur']]],
 ['Ouvrages',[
  ['/champ-pv','☀️','Champ PV','generateur'],
  ['/plans','📐','Plans','generateur'],
  ['/essais-beton','🧪','Essais béton','generateur'],
  ['/essais-compactage','🚜','Essais compactage','generateur'],
  ['/guerites','🛖','Guérites','generateur'],
  ['/implantation','📍','Implantation','generateur']]],
 ['Permis de travail',[
  ['/ptw','🦺','Permis de travail','generateur'],
  ['/permis-rfi','🔗',"Permis d'un RFI",'generateur'],
  ['/permis','🗂️','Registre des permis','generateur']]],
 ['Chantier',[
  ['/declarations','📨','Déclarations chantier','traiter_declarations','dc'],
  ['/referentiel-chantier','🏗️','Ouvrages et types','traiter_declarations'],
  ['/panneaux','🔢','Panneaux scannés','suivi_panneaux','pan'],
  ['/suivis','📦','Suivi des réceptions','generateur']]],
 ['Administration',[
  ['/reglages','⚙️','Réglages','admin'],
  ['/admin/utilisateurs','👤','Utilisateurs','admin']]]];
const css=`
:root{--sm-w:236px;--sm-mini:58px}
#sm{position:fixed;top:0;left:0;bottom:0;width:var(--sm-w);background:#151a24;color:#cfd6e4;z-index:900;display:flex;flex-direction:column;
 font:14px system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;box-shadow:2px 0 10px rgba(0,0,0,.18);transition:width .2s,transform .2s}
#sm *{box-sizing:border-box}
#sm .sm-top{display:flex;align-items:center;gap:8px;padding:12px 12px 10px;border-bottom:1px solid #263043}
#sm .sm-logo{font-weight:700;color:#fff;font-size:15px;white-space:nowrap;flex:1;overflow:hidden}
#sm .sm-logo small{display:block;font-weight:400;color:#8792a8;font-size:11px}
#sm button.sm-ic{background:none;border:0;color:#8f9ab0;cursor:pointer;font-size:16px;padding:4px 6px;border-radius:6px;line-height:1}
#sm button.sm-ic:hover{background:#232b3b;color:#fff}
#sm .sm-search{margin:10px 12px 4px;width:calc(100% - 24px);background:#0f131b;border:1px solid #2b3548;color:#e5e9f0;border-radius:7px;padding:7px 9px;font:inherit;font-size:13px}
#sm .sm-search:focus{outline:none;border-color:#4a7bd0}
#sm nav{flex:1;overflow-y:auto;overflow-x:hidden;padding:4px 0 10px}
#sm .sm-g{font-size:10.5px;text-transform:uppercase;letter-spacing:.07em;color:#6b7690;padding:12px 18px 4px;white-space:nowrap}
#sm a.sm-i{display:flex;align-items:center;gap:11px;margin:1px 8px;padding:8px 10px;border-radius:7px;color:#cfd6e4;text-decoration:none;white-space:nowrap;position:relative}
#sm a.sm-i:hover{background:#222a39;color:#fff}
#sm a.sm-i.on{background:#2b5cb8;color:#fff}
#sm a.sm-i .e{width:22px;text-align:center;font-size:16px;flex:none}
#sm a.sm-i .t{flex:1;overflow:hidden;text-overflow:ellipsis}
#sm .b{background:#c0392b;color:#fff;border-radius:10px;font-size:11px;font-weight:700;padding:1px 7px;flex:none}
#sm .b.y{background:#d68910}
#sm .sm-foot{border-top:1px solid #263043;padding:10px 12px;display:flex;align-items:center;gap:8px;white-space:nowrap}
#sm .sm-me{flex:1;overflow:hidden;text-overflow:ellipsis;font-size:13px}
#sm .sm-me b{color:#fff}
#sm .sm-out{color:#ffb4ab;text-decoration:none;font-size:13px;padding:5px 8px;border-radius:6px}
#sm .sm-out:hover{background:#3a2326}
html.sm-mini #sm{width:var(--sm-mini)}
html.sm-mini #sm .sm-logo,html.sm-mini #sm .sm-search,html.sm-mini #sm .t,html.sm-mini #sm .sm-g,html.sm-mini #sm .sm-me,html.sm-mini #sm .sm-out .t,html.sm-mini #sm .sm-hide{display:none}
html.sm-mini #sm .sm-top{justify-content:center;padding:12px 4px}
html.sm-mini #sm a.sm-i{justify-content:center;padding:9px 0}
html.sm-mini #sm .b{position:absolute;top:1px;right:2px;font-size:9.5px;padding:0 5px}
html.sm-mini #sm .sm-g{display:block;height:1px;margin:8px 12px;padding:0;font-size:0;background:#263043}
html.sm-mini #sm .sm-foot{justify-content:center;flex-direction:column}
html.sm-hidden #sm{transform:translateX(-105%)}
body{transition:margin-left .2s}
html.sm-open body{margin-left:var(--sm-w)!important}
html.sm-mini body{margin-left:var(--sm-mini)!important}
#smTab{display:none;background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:4px 10px;cursor:pointer;font-size:16px;line-height:1.2}
#smTab.fixed{position:fixed;top:10px;left:10px;z-index:900;background:#1d2330}
html.sm-hidden #smTab{display:inline-block}
#smTip{position:fixed;z-index:950;background:#0b0e14;color:#fff;font:12.5px system-ui,sans-serif;padding:5px 9px;border-radius:6px;pointer-events:none;display:none;white-space:nowrap}
@media (max-width:900px){html.sm-open body,html.sm-mini body{margin-left:0!important}
 html.sm-open #sm{box-shadow:0 0 0 100vmax rgba(0,0,0,.35)}}
[data-sm-dbl]{display:none!important}
@media print{#sm,#smTab{display:none!important}html body{margin-left:0!important}}`;
const st=document.createElement('style');st.textContent=css;document.head.appendChild(st);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const H=document.documentElement;
function etat(s,save){H.classList.remove('sm-open','sm-mini','sm-hidden');H.classList.add('sm-'+s);if(save!==false)localStorage.setItem('sm_etat',s)}
const etroit=()=>innerWidth<=900;
etat(etroit()?'hidden':(localStorage.getItem('sm_etat')||'open'),false);
const here=location.pathname.replace(/\/$/,'')||'/';
const sm=document.createElement('aside');sm.id='sm';
sm.innerHTML=`<div class="sm-top"><div class="sm-logo">LGH · Hassi Delaa<small>Générateur RFI</small></div>
 <button class="sm-ic sm-hide" title="Cacher le menu (Ctrl+B)" data-a="hidden">✕</button>
 <button class="sm-ic" id="smMini" title="Réduire aux icônes" data-a="mini">«</button></div>
 <input class="sm-search" id="smQ" placeholder="Chercher une page…" autocomplete="off">
 <nav id="smNav"></nav>
 <div class="sm-foot"><span class="sm-me" id="smMe"></span><a class="sm-out" href="/logout" title="Déconnexion"><span class="e">⏻</span> <span class="t">Déconnexion</span></a></div>`;
document.body.appendChild(sm);
const tip=document.createElement('div');tip.id='smTip';document.body.appendChild(tip);
const tab=document.createElement('button');tab.id='smTab';tab.title='Afficher le menu (Ctrl+B)';tab.textContent='☰';
tab.onclick=()=>etat(etroit()?'open':(localStorage.getItem('sm_avant')||'open'));
const hd=document.querySelector('body > header, header');
if(hd)hd.insertBefore(tab,hd.firstChild);else{tab.classList.add('fixed');document.body.appendChild(tab)}
sm.addEventListener('click',e=>{const b=e.target.closest('[data-a]');if(!b)return;
 if(b.dataset.a==='mini'){etat(H.classList.contains('sm-mini')?'open':'mini')}
 else{localStorage.setItem('sm_avant',H.classList.contains('sm-mini')?'mini':'open');etat('hidden')}
 majBtn()});
function majBtn(){const m=document.getElementById('smMini'),mini=H.classList.contains('sm-mini');m.textContent=mini?'»':'«';m.title=mini?'Ouvrir le menu':'Réduire aux icônes'}
majBtn();
document.addEventListener('keydown',e=>{if(e.ctrlKey&&(e.key==='b'||e.key==='B')){e.preventDefault();
 if(H.classList.contains('sm-hidden'))tab.onclick();else{localStorage.setItem('sm_avant',H.classList.contains('sm-mini')?'mini':'open');etat('hidden')}}
 if(e.key==='Escape'&&etroit()&&!H.classList.contains('sm-hidden'))etat('hidden',false)});
// sur petit écran : un clic hors du menu le referme
document.addEventListener('click',e=>{if(etroit()&&!H.classList.contains('sm-hidden')&&!sm.contains(e.target)&&e.target!==tab)etat('hidden',false)});
sm.addEventListener('mouseover',e=>{const a=e.target.closest('a.sm-i');if(!a||!H.classList.contains('sm-mini')){tip.style.display='none';return}
 const r=a.getBoundingClientRect();tip.textContent=a.dataset.t+(a.querySelector('.b')?.textContent?' ('+a.querySelector('.b').textContent+')':'');
 tip.style.left=(r.right+8)+'px';tip.style.top=(r.top+r.height/2-13)+'px';tip.style.display='block'});
sm.addEventListener('mouseleave',()=>tip.style.display='none');
// les boutons de navigation des en-têtes font doublon avec le menu : on les masque
function nettoie(){if(!hd)return;
 hd.querySelectorAll('button[onclick*="location.href=\'/"],a[href^="/"]').forEach(b=>{if(b!==tab)b.setAttribute('data-sm-dbl','')})}
nettoie();
function dessine(droits){const q=document.getElementById('smQ').value.trim().toLowerCase();let h='';
 for(const[g,items]of GROUPES){const vis=items.filter(i=>droits.includes(i[3])&&(!q||i[2].toLowerCase().includes(q)||g.toLowerCase().includes(q)));
  if(!vis.length)continue;h+=`<div class="sm-g">${esc(g)}</div>`;
  for(const[u,e,t,,k]of vis){const on=(u===here)||(u!=='/'&&!u.includes('#')&&here.startsWith(u));
   h+=`<a class="sm-i${on?' on':''}" href="${u}" data-t="${esc(t)}"><span class="e">${e}</span><span class="t">${esc(t)}</span>${k?`<span class="b${k==='nf'?'':' y'}" data-k="${k}" hidden></span>`:''}</a>`}}
 document.getElementById('smNav').innerHTML=h||'<div class="sm-g">Aucune page</div>';badges()}
const N={};
function badges(){document.querySelectorAll('#sm .b[data-k]').forEach(b=>{const n=N[b.dataset.k];b.hidden=!n;b.textContent=n||''})}
const get=u=>fetch(u,{headers:{'Accept':'application/json'}}).then(r=>r.ok?r.json():Promise.reject(r.status));
function compte(d){
 if(d.includes('generateur'))get('/api/non_faits').then(l=>{N.nf=l.length;badges()}).catch(()=>{});
 if(d.includes('traiter_declarations'))get('/api/declarations/nombre').then(j=>{N.dc=j.nouvelles;badges()}).catch(()=>{});
 if(d.includes('suivi_panneaux'))get('/api/panneaux/rapports').then(j=>{N.pan=j.nouveaux;badges()}).catch(()=>{})}
get('/api/me').then(me=>{const d=me.droits||[];document.getElementById('smMe').innerHTML='<b>'+esc(me.nom)+'</b>';
 dessine(d);document.getElementById('smQ').oninput=()=>dessine(d);
 document.getElementById('smQ').onkeydown=e=>{if(e.key==='Enter'){const a=document.querySelector('#smNav a.sm-i');if(a)location.href=a.getAttribute('href')}};
 compte(d);setInterval(()=>{if(!document.hidden)compte(d)},180000)}).catch(()=>{});
// lien « Contrôle de cohérence » : sur le générateur, lance directement le contrôle
sm.addEventListener('click',e=>{const a=e.target.closest('a[href="/#controle"]');if(a&&here==='/'&&typeof window.runCheck==='function'){e.preventDefault();window.runCheck()}});
})();"""


def register(app):
    auth.COMMON_ENDPOINTS.add("menu_js")

    @app.route("/menu.js")
    def menu_js():
        r = Response(MENU_JS, mimetype="application/javascript")
        r.headers["Cache-Control"] = "no-cache"
        return r

    @app.after_request
    def ajoute_menu(resp):
        try:
            if (request.method == "GET" and request.path in PAGES and resp.status_code == 200
                    and resp.mimetype == "text/html" and not resp.direct_passthrough and session.get("user")):
                body = resp.get_data()
                if TAG not in body:
                    i = body.rfind(b"</body>")
                    body = body[:i] + TAG + body[i:] if i >= 0 else body + TAG
                    resp.set_data(body)
        except Exception:
            pass
        return resp
