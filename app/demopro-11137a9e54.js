/* 31 dic 2026 · marco de la demo para profesionales (public/entrenadores.html). Va ANTES que el código de la app y en lugar de Supabase:
   · un profesional inventado (Marta Vidal, «Norte Salud») con clientes inventados; todo en memoria, al recargar vuelve al principio;
   · sin red (fetch de aquí abajo y la CSP de la página), sin tocar lo que la app de verdad tenga guardado en ese móvil, sin avisos;
   · los enlaces que escriben o llaman a alguien no se abren. */
(function(){
  'use strict';
  const W=window,cp=x=>x===undefined?null:JSON.parse(JSON.stringify(x)),AV='En la demo no se envía ni se abre nada de fuera';
  const def=(o,k,v)=>{try{Object.defineProperty(o,k,{configurable:true,writable:true,value:v})}catch(_){}return o[k]===v};
  const mem=()=>{const M=new Map();return {getItem:k=>M.has(String(k))?M.get(String(k)):null,setItem:(k,v)=>{M.set(String(k),String(v))},removeItem:k=>{M.delete(String(k))},clear:()=>M.clear(),key:i=>[...M.keys()][i]||null,get length(){return M.size}}};
  if(!def(W,'localStorage',mem())||!def(W,'sessionStorage',mem())||!def(W,'indexedDB',undefined)||!def(W,'caches',undefined)){document.documentElement.textContent='La demo no se puede abrir en este navegador.';throw new Error('demo')}
  localStorage.setItem('tb-pro','1');localStorage.setItem('tbTheme','dark');/* siempre oscura: con el iPhone en claro, la franja de la hora salía blanca al abrir */localStorage.setItem('tbPushX','nunca');localStorage.setItem('tbInstX','9e15');

  /* mientras abre (clase dpc): fondo oscuro y cabecera escondida, hasta que el logo sea el suyo. Solo entonces: en «Ver como cliente» la cabecera lleva «Volver al panel» */
  {const H=document.documentElement,t0=Date.now();H.classList.add('dpc');
    (function mira(){const l=document.querySelector('.top .brand img'),b=document.body;
      if(b&&b.classList.contains('zgf')&&l&&/^data:image\/svg/.test(l.src)&&l.complete||Date.now()-t0>8000)H.classList.remove('dpc');else requestAnimationFrame(mira)})()}

  const F=W.fetch.bind(W),N=W.__TBPR={net:[],salir:'https://tacticalbiscuit.com/entrenadores.html'};
  def(W,'fetch',(u,o)=>{let x;try{x=new URL(String(u&&u.url||u),location.href)}catch(_){return Promise.reject(new TypeError('Failed to fetch'))}
    if(/^(data|blob):$/.test(x.protocol)||x.origin===location.origin&&!/\/api\/|\/version\.json$/.test(x.pathname))return F(u,o);/* version.json: la demo nunca avisa de «versión nueva» */
    N.net.push(x.href.slice(0,120));return Promise.resolve(new Response(JSON.stringify({error:'demo'}),{status:503,headers:{'content-type':'application/json'}}))});
  def(navigator,'sendBeacon',()=>true);
  def(navigator,'serviceWorker',{controller:null,ready:new Promise(()=>{}),addEventListener(){},removeEventListener(){},register:()=>Promise.reject(new Error('demo')),getRegistration:()=>Promise.resolve(undefined),getRegistrations:()=>Promise.resolve([])});
  if('Notification' in W)def(W,'Notification',{permission:'denied',requestPermission:()=>Promise.resolve('denied')});
  const aviso=()=>{const t=document.getElementById('toast');if(!t)return;t.textContent=AV;t.classList.add('show');clearTimeout(aviso.t);aviso.t=setTimeout(()=>t.classList.remove('show'),2600)};
  const fuera=h=>{try{const x=new URL(h,location.href);return !/^(blob|data|about|javascript):$/.test(x.protocol)&&x.href!==N.salir&&(x.origin!==location.origin||/entrena\.html$/.test(x.pathname))}catch(_){return false}};
  document.addEventListener('click',e=>{const a=e.target.closest&&e.target.closest('a[href]');if(a&&fuera(a.getAttribute('href'))){e.preventDefault();e.stopPropagation();aviso()}},true);
  const O=W.open;W.open=function(u){if(u&&fuera(u)){aviso();return null}return O.apply(W,arguments)};

  /* Supabase en memoria */
  const U={id:'demo-pro',email:'marta@example.com',user_metadata:{}},ses={access_token:'demo',user:U},ok=d=>Promise.resolve({data:d,error:null}),ko=()=>Promise.resolve({data:null,error:{message:'No disponible en la demo'}});
  const T={app_state:[{key:'coach_cfg',ver:1,data:{name:'Marta Vidal',brand:{n:'Norte Salud',col:'#2f7de1',esp:['ent'],gen:'f'},zona:{name:'Marta Vidal',brand:'Norte Salud',color:'#2f7de1',esp:['ent'],gen:'f'}}}]},FI={};
  const from=t=>{const R=T[t]||(T[t]=[]),q={a:'select',f:[]};const pon=(d,up)=>[].concat(d).map(x=>{const v=cp(x),i=up?R.findIndex(r=>v.id!=null?r.id===v.id:v.key!=null&&r.key===v.key):-1;if(i>=0)Object.assign(R[i],v);else R.push(v);return v});
    const b={select(){if(q.a!=='select')q.r=1;return b},insert(d){q.a='ins';q.d=d;return b},upsert(d){q.a='ups';q.d=d;return b},update(d){q.a='upd';q.d=d;return b},delete(){q.a='del';return b},
      eq(c,v){q.f.push(r=>r[c]===v);return b},in(c,v){q.f.push(r=>v.indexOf(r[c])>=0);return b},maybeSingle(){q.s=1;return b},single(){q.s=1;return b},
      then(res,rej){let d=[];const m=r=>q.f.every(f=>f(r));
        if(q.a==='select')d=R.filter(m);else if(q.a==='ins'||q.a==='ups')d=pon(q.d,q.a==='ups');else if(q.a==='upd')d=R.filter(m).map(r=>Object.assign(r,cp(q.d)));else{d=R.filter(m);T[t]=R.filter(r=>!m(r))}
        d=cp(d);if(q.s)d=d[0]||null;return ok(d).then(res,rej)}};
    ['order','limit','gte','lte','gt','lt','neq','is','not','or','range','like','ilike'].forEach(k=>{b[k]=()=>b});return b};
  const rpc=(n,a)=>{if(n==='is_coach'||n==='is_pro')return ok(true);if(n==='my_folder')return ok('demo');if(n==='my_perms')return ok({});if(n==='hist_log_get')return ok([]);if(n==='hist_log_add'||n==='coach_trash_client'||n==='coach_set_password')return ok(true);
    if(n==='coach_delete_client'){T.clients=T.clients.filter(r=>r.id!==a.p_client);return ok(true)}
    if(n==='save_client'){const r=T.clients.find(x=>x.id===a.p_id);if(!r||a.p_ver!==r.ver)return ok(null);Object.assign(r.data,cp(a.p_patch||{}));(a.p_remove||[]).forEach(k=>{delete r.data[k]});r.ver++;return ok(r.ver)}
    return ko()};
  const url=b=>new Promise(r=>{const f=new FileReader();f.onload=()=>r(f.result);f.readAsDataURL(b)});
  const storage={from:()=>({async upload(p,b){FI[p]=await url(b);return ok({path:p})},createSignedUrls:p=>ok(p.map(x=>({path:x,signedUrl:FI[x]||null,error:FI[x]?null:'not found'}))),createSignedUrl:p=>FI[p]?ok({signedUrl:FI[p]}):ko(),async download(p){return FI[p]?ok(await(await F(FI[p])).blob()):ko()},
    list:f=>ok(Object.keys(FI).filter(p=>p.indexOf(f+'/')===0).map(p=>({name:p.slice(f.length+1)}))),remove:p=>{p.forEach(x=>{delete FI[x]});return ok([])},copy:ko,move:ko})};
  const auth={getSession:()=>ok({session:ses}),getUser:()=>ok({user:U}),refreshSession:()=>ok({session:ses}),signOut:()=>ok(null),updateUser:ko,signInWithPassword:ko,signUp:()=>ok({user:{id:'demo-u'+Date.now()}}),resetPasswordForEmail:ko,onAuthStateChange:()=>({data:{subscription:{unsubscribe(){}}}})};
  const ch={on(){return ch},subscribe(){return ch},unsubscribe(){return ch}};
  W.TB_SUPABASE={createClient:()=>({auth,from,rpc,storage,channel:()=>ch,removeChannel(){}})};

  /* los clientes: los inventados de la maqueta (Laura, con todo lo de la demo del cliente) */
  const semilla=state=>{const window={};

window.__tbSeed=()=>{const c=JSON.parse(JSON.stringify(state.clients.find(x=>x.id==='c1')));
  const d0=new Date();d0.setHours(0,0,0,0);const mon=new Date(d0);mon.setDate(d0.getDate()-((d0.getDay()+6)%7)-14);
  const iso=d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'),dm=d=>d.getDate()+'/'+(d.getMonth()+1);
  const at=(w,i)=>{const d=new Date(mon);d.setDate(mon.getDate()+w*7+i);return d};
  const N=10,weeks=[];
  for(let w=0;w<N;w++){const k=w===N-1,v=[30,32,35,30,38,40,42,30,30,20][w],l=[50,55,60,50,65,70,75,50,45,0][w];
    weeks.push({dates:dm(at(w,0))+' – '+dm(at(w,6)),phase:w<3?'Base':w<6?'Desarrollo':w<8?'Específica':'Afinar',vol:(k?'≈ 15':(2*v+l)/6|0)+' km',key:k?'Semana de carrera':w%4===3?'Semana de descarga':'',
      days:[null,{t:'suave',txt:'Rodaje '+v+' min Z2'},{t:'fuerza',txt:'Fuerza (tu rutina)'},
        k?{t:'suave',txt:'20 min suave + 4 rectas'}:{t:'calidad',txt:w<3?'6×1 min Z4 / 2 min suave':w<6?'4×4 min a ritmo 10K / 2 min':'3×2 km a ritmo 10K / 3 min'},
        null,k?{t:'descanso',txt:'Descanso'}:{t:'recup',txt:'30 min caminando o bici suave'},k?{t:'carrera',txt:'¡10K!'}:{t:'larga',txt:'Larga '+l+' min Z2'}]})}
  const ti=(d0.getDay()+6)%7,T=weeks[2].days[ti];if(!T||['fuerza','descanso','recup'].indexOf(T.t)>=0)weeks[2].days[ti]={t:'suave',txt:'Rodaje 30 min Z2'};
  // fotos de progreso de ejemplo: un maniquí dibujado (no es una persona), tres sesiones
  const fig=(pose,f)=>{const W=40+19*f,H=54+15*f,x=150;let b='';
    const bg='<defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#4a5250"/><stop offset="1" stop-color="#2b3130"/></linearGradient><radialGradient id="s" cx=".5" cy=".42" r=".6"><stop offset="0" stop-color="#fff" stop-opacity=".16"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></radialGradient><linearGradient id="k" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#a9b4b1"/><stop offset=".5" stop-color="#cfd8d5"/><stop offset="1" stop-color="#9aa5a2"/></linearGradient></defs><rect width="300" height="400" fill="url(#g)"/><rect y="352" width="300" height="48" fill="#222826"/><rect width="300" height="400" fill="url(#s)"/><ellipse cx="150" cy="372" rx="70" ry="8" fill="#000" opacity=".3"/>';
    const K='fill="url(#k)"',L='stroke="url(#k)" stroke-linecap="round" stroke-linejoin="round" fill="none"',D='fill="#1b2120"';
    if(/^Lateral/.test(pose)){const B=154+26*f;
      b='<path d="M150,112 L156,196 L160,256" '+L+' stroke-width="17"/><path d="M142,262 L140,368" '+L+' stroke-width="'+(30+4*f)+'"/><path d="M158,262 L162,368" '+L+' stroke-width="'+(28+4*f)+'"/>'+
        '<path d="M136,102 Q168,100 172,136 Q174,168 '+B+',204 Q'+(B+6)+',232 166,252 L168,272 L128,272 Q118,246 126,204 Q130,150 136,102 Z" '+K+'/>'+
        '<path d="M133,128 Q170,124 173,140 Q173,156 168,164 L130,164 Q128,146 133,128 Z" '+D+'/><path d="M124,236 Q150,'+(230-4*f)+' '+(B+4)+',236 L170,286 L126,286 Q118,262 124,236 Z" '+D+'/>'+
        '<rect x="142" y="80" width="15" height="26" rx="6" '+K+'/><ellipse cx="152" cy="62" rx="23" ry="27" '+K+'/><ellipse cx="140" cy="54" rx="15" ry="20" fill="#2a2523"/>'}
    else{const back=pose==='Espalda';
      b='<path d="M'+(x-55)+',116 L'+(x-68-3*f)+',196 L'+(x-72)+',260" '+L+' stroke-width="18"/><path d="M'+(x+55)+',116 L'+(x+68+3*f)+',196 L'+(x+72)+',260" '+L+' stroke-width="18"/>'+
        '<path d="M'+(x-22)+',262 L'+(x-20)+',368" '+L+' stroke-width="'+(30+9*f)+'"/><path d="M'+(x+22)+',262 L'+(x+20)+',368" '+L+' stroke-width="'+(30+9*f)+'"/>'+
        '<path d="M'+(x-56)+',110 Q'+x+',98 '+(x+56)+',110 L'+(x+50)+',132 Q'+(x+W+4)+',170 '+(x+W)+',202 Q'+(x+H+2)+',226 '+(x+H)+',246 L'+(x+H-4)+',270 L'+(x-H+4)+',270 L'+(x-H)+',246 Q'+(x-H-2)+',226 '+(x-W)+',202 Q'+(x-W-4)+',170 '+(x-50)+',132 Z" '+K+'/>'+
        '<path d="M'+(x-50)+',130 Q'+x+','+(back?126:136)+' '+(x+50)+',130 L'+(x+W+5)+',164 L'+(x-W-5)+',164 Z" '+D+'/><path d="M'+(x-H)+',238 Q'+x+','+(232-4*f)+' '+(x+H)+',238 L'+(x+H-2)+',288 L'+(x+3)+',290 L'+x+',276 L'+(x-3)+',290 L'+(x-H+2)+',288 Z" '+D+'/>'+
        (back?'<path d="M'+x+',140 L'+x+',228" stroke="#8d9895" stroke-width="2" opacity=".6"/>':'')+
        '<rect x="'+(x-9)+'" y="80" width="18" height="26" rx="6" '+K+'/><ellipse cx="'+x+'" cy="62" rx="22" ry="27" '+K+'/>'+(back?'<ellipse cx="'+x+'" cy="56" rx="23" ry="24" fill="#2a2523"/><ellipse cx="'+x+'" cy="84" rx="9" ry="8" fill="#2a2523"/>':'<path d="M'+(x-22)+',52 Q'+x+',22 '+(x+22)+',52 Q'+(x+18)+',36 '+x+',35 Q'+(x-18)+',36 '+(x-22)+',52 Z" fill="#2a2523"/>')}
    if(pose==='Lateral izquierdo')b='<g transform="matrix(-1 0 0 1 300 0)">'+b+'</g>';
    return 'data:image/svg+xml;charset=utf-8,'+encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="15 22 270 360">'+bg+b+'</svg>')};
  c.consent=c.consent||{ts:d0.getTime()-70*864e5,v:'1.0'};
  // 11 nov: «¿Cómo estás hoy?» de los últimos días (la semana en puntitos y la gráfica) y hoy sin contestar ni empezar el entreno, para que se vea la pregunta
  {c.wb={};const V=[[4,4,2],[3,3,3],[2,2,4],[2,1,5],[3,3,3],[4,4,2],[4,5,1],[5,4,2],[3,4,3],[4,4,2],[2,2,4],[3,3,3],[4,4,2],[4,3,2]];V.forEach((v,k)=>{if(k%5===4)return;const d=new Date(d0);d.setDate(d0.getDate()-1-k);c.wb[iso(d)]={s:v[0],e:v[1],a:v[2],ts:d.getTime()+8*36e5}});
    c.log=(c.log||[]).filter(l=>l.ts<d0.getTime())}
  c.photos=[[63,1],[35,.55],[3,0]].flatMap(([n,f],j)=>['Frente','Lateral izquierdo','Lateral derecho','Espalda'].map((po,i)=>({id:'dph'+j+i,ts:d0.getTime()-n*864e5+10*36e5+i,label:po,url:fig(po,f),fresh:false})));
  const logs=[];
  for(let w=0;w<3;w++)[1,3,6].forEach((i,j)=>{const d=at(w,i);if(d>=d0)return;const S=weeks[w].days[i];const min=j===0?30+w*2:j===1?45:50+w*5;
    logs.push({id:'dr'+w+i,w,i,st:w===1&&i===3?'part':'done',date:iso(d),ts:d.getTime()+19*36e5,min,km:Math.round(min/6.1*100)/100,up:20+j*15,hr:138+j*9,hrmax:158+j*10,kcal:Math.round(min*9.5),rpe:j===1?7:4,pain:0,note:w===1&&i===3?'Me faltó la última serie, iba justa.':'',fresh:false})});
  c.run={title:'Plan 10K',start:iso(mon),weeks,logs,
    race:{name:'10K de ejemplo',place:'',date:iso(at(N-1,6)),dist:'10 km',mod:'Asfalto',est:'55 min',salida:'09:00',oblig:''},
    zones:[['Z1','< 130','Muy suave','Calentar, soltar'],['Z2','130-145','Cómodo, puedes hablar','Rodajes y larga'],['Z3','146-158','Algo exigente','Tempo'],['Z4','159-170','Duro','Series'],['Z5','> 170','Máximo','Tramos cortos']],
    rules:['Si un día no te encuentras bien, cambia la sesión por un rodaje suave o descansa.','Si aparece dolor que va a más, para y avísame.','La salida larga siempre en Z2: lento es bien.'],legend:[]};
  // récords: como en la app, cuando una serie supera su mejor marca (1RM estimado) en ese ejercicio
  {const B={};c.log.slice().sort((x,y)=>x.ts-y.ts).forEach(l=>{if(l.u==='s')return;const v=Math.max(0,...(l.sets||[]).map(s=>+s[0]>0&&+s[1]>0?+s[0]*(1+ +s[1]/30):0));if(B[l.ex]>0&&v>B[l.ex]+.05)l.pr=true;B[l.ex]=Math.max(B[l.ex]||0,v)})}
  return [{id:c.id,email:'demo@tacticalbiscuit.com',user_id:'demo-user',ver:1,data:c}]};

    return window.__tbSeed()[0].data};
  N.semilla=state=>{const L=semilla(state),d=new Date(),mas=n=>{const x=new Date(d);x.setDate(d.getDate()+n);return ('0'+x.getDate()).slice(-2)+'/'+('0'+(x.getMonth()+1)).slice(-2)+'/'+x.getFullYear()};
    T.clients=state.clients.map((x,i)=>{const c=x.id===L.id?L:cp(x);c.review=mas([0,5,9,3][i%4]);delete c.revDate;c.consent=c.consent||{ts:Date.now()-60*864e5,v:'1.0'};return {id:c.id,email:'cliente'+(i+1)+'@example.com',user_id:'demo-u'+i,ver:1,data:c}})};
})();
