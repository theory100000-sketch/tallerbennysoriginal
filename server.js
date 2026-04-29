require('dotenv').config();
const express = require('express');
const http = require('http');
const { Server } = require('socket.io');
const fs = require('fs');
const path = require('path');
const cron = require('node-cron');
const XLSX = require('xlsx');

const app = express();
const server = http.createServer(app);
const io = new Server(server, { cors: { origin: '*' } });
const PORT = process.env.PORT || 3000;
const WEBHOOK = process.env.DISCORD_WEBHOOK_URL || '';
const APP_URL = (process.env.APP_URL || '').replace(/\/$/, '');
const DATA_DIR = path.join(__dirname, 'data');
const DB_FILE = path.join(DATA_DIR, 'db.json');

const defaultDb = {
  users: [
    { username:'Theory', password:'Theory_tm', name:'Theory', rank:'Jefe Del Taller', role:'Admin', avatar:'' },
    { username:'rblack', password:'rblack', name:'rblack', rank:'Mecanico', role:'Empleado', avatar:'' },
    { username:'Mk', password:'rblack', name:'Mk', rank:'Jefe Del Taller', role:'Admin', avatar:'' },
    { username:'Kursten', password:'karstenkursten', name:'Kursten', rank:'Aprendiz', role:'Empleado', avatar:'' }
  ],
  sessions: {}, fichajes: [], ventas: [], ausencias: [], eventos: [], placas: [], liveEvents: [],
  products: [
    {cat:'Reparación', name:'Reparación básica', normal:500, convenio:450, oferta:0},
    {cat:'Reparación', name:'Kit reparación completo', normal:1000, convenio:900, oferta:0},
    {cat:'Reparación Avanzada', name:'Full Tuning sin motor', normal:5000, convenio:4500, oferta:0},
    {cat:'Reparación Avanzada', name:'Blindaje / extras avanzados', normal:3500, convenio:3150, oferta:0},
    {cat:'Sedans', name:'Mantenimiento Sedans', normal:1200, convenio:1080, oferta:0},
    {cat:'Motos', name:'Mantenimiento Motos', normal:900, convenio:810, oferta:0},
    {cat:'Vans', name:'Mantenimiento Vans', normal:1300, convenio:1170, oferta:0},
    {cat:'Off-Road', name:'Mantenimiento Off-Road', normal:1400, convenio:1260, oferta:0},
    {cat:'Compactos', name:'Mantenimiento Compactos', normal:900, convenio:810, oferta:0},
    {cat:'Bicicletas', name:'Mantenimiento Bicicletas', normal:300, convenio:270, oferta:0},
    {cat:'Coupes', name:'Mantenimiento Coupes', normal:1200, convenio:1080, oferta:0},
    {cat:'SUVs', name:'Mantenimiento SUVs', normal:1400, convenio:1260, oferta:0},
    {cat:'Muscle', name:'Mantenimiento Muscle', normal:1500, convenio:1350, oferta:0},
    {cat:'Super', name:'Mantenimiento Super', normal:2500, convenio:2250, oferta:0},
    {cat:'Sport Classic', name:'Mantenimiento Sport Classic', normal:1800, convenio:1620, oferta:0},
    {cat:'Deportivos', name:'Mantenimiento Deportivos', normal:2000, convenio:1800, oferta:0}
  ]
};

function normalizeDb(db){
  db.users = db.users || defaultDb.users;
  db.sessions = (db.sessions && !Array.isArray(db.sessions)) ? db.sessions : {};
  db.fichajes = db.fichajes || [];
  db.ventas = db.ventas || db.sales || [];
  db.ausencias = db.ausencias || db.absences || [];
  db.eventos = db.eventos || db.events || [];
  db.placas = db.placas || db.plates || [];
  db.liveEvents = Array.isArray(db.liveEvents) ? db.liveEvents : [];
  db.products = (db.products || defaultDb.products).map((p,idx) => ({
    id: p.id || ((String(p.cat || p.category || 'cat')+'-'+String(p.name || 'producto')+'-'+idx).toLowerCase().replace(/[^a-z0-9]+/g,'-')),
    cat: p.cat || p.category,
    name: p.name,
    normal: Number(p.normal || 0),
    convenio: Number(p.convenio || 0),
    oferta: Number(p.oferta || p.offer || p.fullTuning || 0)
  }));

  const defaultConvenios = {
    Servicios: [
      { id:'lspd', name:'LSPD', desc:'Departamento de Policía', icon:'🚓', active:true },
      { id:'ems', name:'EMS', desc:'Servicios Médicos', icon:'🚑', active:true }
    ],
    Badulaques: [
      { id:'koi', name:'KOI', desc:'Proveedor oficial', icon:'🏪', active:true }
    ]
  };
  const iconFor = (name, cat) => {
    const n = String(name||'').toUpperCase();
    if(n.includes('LSPD') || n.includes('POL')) return '🚓';
    if(n.includes('EMS') || n.includes('MED')) return '🚑';
    if(n.includes('KOI') || String(cat).toLowerCase().includes('badula')) return '🏪';
    if(String(cat).toLowerCase().includes('serv')) return '🛠️';
    return '🤝';
  };
  db.convenios = db.convenios || defaultConvenios;
  Object.keys(defaultConvenios).forEach(k => { if(!db.convenios[k]) db.convenios[k] = defaultConvenios[k]; });
  Object.keys(db.convenios).forEach(cat => {
    db.convenios[cat] = (db.convenios[cat] || []).map((item, idx) => {
      if(typeof item === 'string') return { id: item.toLowerCase().replace(/\s+/g,'-')+'-'+idx, name:item, desc:'Convenio disponible', icon:iconFor(item, cat), active:true, termsUrl:'' };
      return { id:item.id || (String(item.name||'convenio').toLowerCase().replace(/\s+/g,'-')+'-'+idx), name:item.name || 'Convenio', desc:item.desc || 'Convenio disponible', icon:item.icon || iconFor(item.name, cat), active:item.active !== false, termsUrl:item.termsUrl || '' };
    });
  });
  return db;
}
function readDb(){
  if(!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR,{recursive:true});
  if(!fs.existsSync(DB_FILE)) fs.writeFileSync(DB_FILE, JSON.stringify(defaultDb,null,2));
  const db = normalizeDb(JSON.parse(fs.readFileSync(DB_FILE,'utf8')));
  fs.writeFileSync(DB_FILE, JSON.stringify(db,null,2));
  return db;
}

function addLiveEvent(db, type, title, detail){
  db.liveEvents = Array.isArray(db.liveEvents) ? db.liveEvents : [];
  db.liveEvents.unshift({ id: uid(), type, title, detail, at: new Date().toISOString() });
  db.liveEvents = db.liveEvents.slice(0, 60);
}
function writeDb(db){
  fs.writeFileSync(DB_FILE, JSON.stringify(db,null,2));
  io.emit('state', publicState(db));
  io.emit('live-event', (db.liveEvents || [])[0] || null);
}
function uid(){ return Date.now().toString(36)+Math.random().toString(36).slice(2,8); }
function money(n){ return Number(n||0).toLocaleString('es-ES',{minimumFractionDigits:2, maximumFractionDigits:2}); }
function payRank(rank){ return ({'Jefe Del Taller':700,'Gerente':600,'Mecanico Sennior':550,'Mecanico Senior':550,'Mecanico':500,'Aprendiz':300}[rank] || 300); }
function canManageConvenios(user){ const rank=String(user?.rank||'').toLowerCase(); return rank.includes('jefe') || rank.includes('gerente'); }
function minutesBetween(a,b){ return Math.max(0, Math.round((new Date(b)-new Date(a))/60000)); }
function userMinutes(db, username){ return db.fichajes.filter(f=>f.username===username).reduce((t,f)=> t + (f.out ? minutesBetween(f.in,f.out) : minutesBetween(f.in,new Date().toISOString())),0); }
function publicState(db){ const active = Object.values(db.sessions||{}); return {...db, users: db.users.map(u=>({...u,password:undefined, minutes:userMinutes(db,u.username)})), active}; }

function discordLogoUrl(){
  // Discord solo puede mostrar el logo si la web está desplegada con APP_URL público.
  // En localhost el embed funciona, pero Discord no podrá cargar imágenes locales.
  return APP_URL ? `${APP_URL}/assets/logo.png` : '';
}
const GTA_COLORS = {
  venta: 0x2ecc71,      // verde
  evento: 0xf1c40f,     // amarillo
  policia: 0xe74c3c,    // rojo
  ausencia: 0xe67e22,   // naranja
  servicio: 0xe74c3c,   // rojo
  convenio: 0x3498db,   // azul
  producto: 0x9b59b6,   // morado
  sistema: 0x95a5a6     // gris
};
function gtaField(name, value, inline=true){
  return { name: String(name), value: String(value ?? '—') || '—', inline };
}
async function sendGtaDiscord(type, title, fields=[], description=''){
  if(!WEBHOOK || WEBHOOK.includes('PEGA_AQUI')){ console.warn('Discord webhook no configurada'); return false; }
  const logo = discordLogoUrl();
  const embed = {
    title,
    description,
    color: GTA_COLORS[type] || GTA_COLORS.sistema,
    fields,
    footer: { text: "Benny's Original Motorworks · Sistema GTA RP" },
    timestamp: new Date().toISOString()
  };
  if(logo) embed.thumbnail = { url: logo };
  const body = {
    username: "Bennys Original",
    embeds: [embed]
  };
  if(logo) body.avatar_url = logo;
  try{
    const r=await fetch(WEBHOOK,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
    if(!r.ok){ console.error('Discord webhook error:', r.status, await r.text().catch(() => '')); return false; }
    return true;
  }catch(e){ console.error('Discord error:', e.message); return false; }
}
async function discord(content, embeds=[]){
  if(embeds && embeds.length) return sendGtaDiscord('sistema', 'Notificación Benny\'s Original', [], content);
  return sendGtaDiscord('sistema', 'Notificación del sistema', [gtaField('Mensaje', content, false)]);
}

app.use(express.json());
app.use(express.static(path.join(__dirname,'public')));

app.post('/api/login',(req,res)=>{ const db=readDb(); const username=String(req.body.username||'').trim().toLowerCase(); const password=String(req.body.password||'').trim(); const u=db.users.find(x=>String(x.username).toLowerCase()===username && String(x.password)===password); if(!u) return res.status(401).json({error:'Usuario o contraseña incorrectos'}); res.json({user:{username:u.username,name:u.name,rank:u.rank,role:u.role,avatar:u.avatar,pay:payRank(u.rank)}}); });
app.get('/api/state',(req,res)=>res.json(publicState(readDb())));
app.get('/api/discord-status',(req,res)=>res.json({configured:Boolean(WEBHOOK && !WEBHOOK.includes('PEGA_AQUI'))}));
app.post('/api/test-discord', async (req,res)=>res.json({ok: await sendGtaDiscord('sistema', '✅ Prueba de Discord correcta', [gtaField('Estado','Conectado correctamente'), gtaField('Negocio',"Benny's Original")], 'Sistema de avisos listo.')}));
app.post('/api/clock-in',(req,res)=>{ const db=readDb(); const u=db.users.find(x=>x.username===req.body.username); if(!u) return res.status(404).json({error:'Usuario no existe'}); if(!db.sessions[u.username]){ db.sessions[u.username]={username:u.username,name:u.name,rank:u.rank,since:new Date().toISOString()}; db.fichajes.push({id:uid(),username:u.username,name:u.name,date:new Date().toISOString().slice(0,10),in:new Date().toISOString(),out:null}); addLiveEvent(db,'servicio','Entrada en servicio',`${u.name} ha entrado en servicio`); sendGtaDiscord('sistema','🟢 Entrada en servicio',[gtaField('Empleado',u.name),gtaField('Rango',u.rank),gtaField('Hora',new Date().toLocaleString('es-ES'))],'Un mecánico ha iniciado turno.'); } writeDb(db); res.json({ok:true}); });
app.post('/api/clock-out',(req,res)=>{ const db=readDb(); const u=db.users.find(x=>x.username===req.body.username); const open=db.fichajes.slice().reverse().find(f=>f.username===req.body.username && !f.out); if(open) open.out=new Date().toISOString(); delete db.sessions[req.body.username]; addLiveEvent(db,'servicio','Salida de servicio',`${u?.name||req.body.username} ha salido de servicio`); sendGtaDiscord('sistema','🔴 Salida de servicio',[gtaField('Empleado',u?.name||req.body.username),gtaField('Rango',u?.rank||'—'),gtaField('Hora',new Date().toLocaleString('es-ES'))],'Un mecánico ha finalizado turno.'); writeDb(db); res.json({ok:true}); });
app.post('/api/absence',(req,res)=>{ const db=readDb(); const item={id:uid(),...req.body,createdAt:new Date().toISOString()}; db.ausencias.unshift(item); addLiveEvent(db,'ausencia','Ausencia registrada',`${item.name} ha registrado una ausencia`); sendGtaDiscord('ausencia','⚠️ Ausencia registrada',[gtaField('Empleado',item.name),gtaField('Inicio',item.start),gtaField('Fin',item.end),gtaField('Motivo',item.reason,false)],'Solicitud registrada en Benny\'s Original.'); writeDb(db); res.json({ok:true}); });
app.post('/api/sale',(req,res)=>{ const db=readDb(); const item={id:uid(),...req.body,amount:Number(req.body.amount||0),createdAt:new Date().toISOString()}; db.ventas.unshift(item); addLiveEvent(db,'venta','Nueva venta',`${item.name} registró ${item.product} por $${money(item.amount)}`); sendGtaDiscord('venta','💵 Nueva venta registrada',[gtaField('Producto',item.product),gtaField('Monto','$'+money(item.amount)),gtaField('Categoría',item.category||item.cat||'—'),gtaField('Empleado',item.name),gtaField('Rango',item.rank||'—'),gtaField('Fecha',new Date(item.createdAt).toLocaleString('es-ES'))],'Registro económico de Benny\'s Original.'); writeDb(db); res.json({ok:true}); });
app.post('/api/event',(req,res)=>{ const db=readDb(); const item={id:uid(),...req.body,createdAt:new Date().toISOString()}; db.eventos.unshift(item); addLiveEvent(db,'evento','Nuevo evento',`${item.name} registró ${item.event}`); sendGtaDiscord('evento','🏆 Nueva inscripción de evento',[gtaField('Participante',item.participant||item.name),gtaField('Evento',item.event),gtaField('Registrado por',item.name),gtaField('Rango',item.rank||'—'),gtaField('Fecha',new Date(item.createdAt).toLocaleString('es-ES')),gtaField('Observación',item.note||'Sin observación',false)],'Evento registrado en el panel del taller.'); writeDb(db); res.json({ok:true}); });
app.post('/api/plate',(req,res)=>{ const db=readDb(); const item={id:uid(),...req.body,value:Number(req.body.value||0),createdAt:new Date().toISOString()}; db.placas.unshift(item); addLiveEvent(db,'policia','Nuevo servicio',`${item.name} registró placa ${item.plate} por $${money(item.value)}`); sendGtaDiscord('policia','🚨 Registro policial / servicio',[gtaField('Número de placa',item.plate),gtaField('Servicio hecho',item.service),gtaField('Valor','$'+money(item.value)),gtaField('Registrado por',item.name),gtaField('Rango',item.rank||'—'),gtaField('Fecha',new Date(item.createdAt).toLocaleString('es-ES'))],'Control de servicios y multas registrado.'); writeDb(db); res.json({ok:true}); });


app.post('/api/convenio/toggle',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  const actor=db.users.find(u=>String(u.username).toLowerCase()===username);
  if(!actor || !canManageConvenios(actor)) {
    return res.status(403).json({ok:false,error:'Solo Jefes Del Taller y Gerentes pueden activar o desactivar convenios'});
  }
  const category=String(req.body.category||'').trim();
  const name=String(req.body.name||'').trim();
  if(!category || !name || !db.convenios?.[category]) return res.status(400).json({ok:false,error:'Convenio no encontrado'});
  const item=db.convenios[category].find(c=>String(c.name).toLowerCase()===name.toLowerCase() || String(c.id)===name);
  if(!item) return res.status(404).json({ok:false,error:'Convenio no encontrado'});
  item.active = item.active === false ? true : false;
  sendGtaDiscord('convenio',`${item.active?'✅ Convenio activado':'⛔ Convenio desactivado'}`,[gtaField('Categoría',category),gtaField('Convenio',item.name),gtaField('Estado',item.active?'Activo':'Inactivo'),gtaField('Modificado por',actor.name||actor.username),gtaField('Rango',actor.rank)],'Gestión de convenios actualizada en tiempo real.');
  writeDb(db);
  res.json({ok:true,item});
});

app.post('/api/convenio/create',(req,res)=>{
  const db=readDb();
  const category=String(req.body.category||'Servicios').trim();
  const name=String(req.body.name||'').trim();
  const desc=String(req.body.desc||'Convenio disponible').trim();
  const icon=String(req.body.icon||'🤝').trim();
  if(!name) return res.status(400).json({ok:false,error:'Pon un nombre al convenio'});
  if(!db.convenios[category]) db.convenios[category]=[];
  if(db.convenios[category].some(c=>String(c.name).toLowerCase()===name.toLowerCase())) return res.status(409).json({ok:false,error:'Ese convenio ya existe'});
  const item={id:uid(),name,desc,icon,active:true,termsUrl:'',createdAt:new Date().toISOString(),createdBy:req.body.user||'Sistema'};
  db.convenios[category].push(item);
  sendGtaDiscord('convenio','➕ Nuevo convenio creado',[gtaField('Categoría',category),gtaField('Convenio',name),gtaField('Descripción',desc,false),gtaField('Creado por',req.body.user||'Sistema')],'Nuevo acuerdo añadido al panel.');
  writeDb(db);
  res.json({ok:true,item});
});


app.post('/api/convenio/delete',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  if(username!=='theory') return res.status(403).json({ok:false,error:'Solo Theory puede eliminar convenios'});
  const category=String(req.body.category||'').trim();
  const id=String(req.body.id||'').trim();
  if(!category || !id || !db.convenios?.[category]) return res.status(400).json({ok:false,error:'Convenio no encontrado'});
  const idx=db.convenios[category].findIndex(c=>String(c.id)===id || String(c.name).toLowerCase()===id.toLowerCase());
  if(idx<0) return res.status(404).json({ok:false,error:'Convenio no encontrado'});
  const [removed]=db.convenios[category].splice(idx,1);
  addLiveEvent(db,'convenio','Convenio eliminado',`${actor.name} eliminó un convenio`); sendGtaDiscord('convenio','🗑️ Convenio eliminado',[gtaField('Categoría',category),gtaField('Convenio',removed.name),gtaField('Eliminado por',req.body.user||'Theory')],'Un convenio fue retirado del sistema.');
  writeDb(db);
  res.json({ok:true});
});

app.post('/api/convenio/terms',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  if(username!=='theory') return res.status(403).json({ok:false,error:'Solo Theory puede poner o cambiar términos'});
  const category=String(req.body.category||'').trim();
  const id=String(req.body.id||'').trim();
  const termsUrl=String(req.body.termsUrl||'').trim();
  if(!category || !id || !db.convenios?.[category]) return res.status(400).json({ok:false,error:'Convenio no encontrado'});
  const item=db.convenios[category].find(c=>String(c.id)===id || String(c.name).toLowerCase()===id.toLowerCase());
  if(!item) return res.status(404).json({ok:false,error:'Convenio no encontrado'});
  if(termsUrl && !/^https?:\/\//i.test(termsUrl)) return res.status(400).json({ok:false,error:'El link debe empezar por http:// o https://'});
  item.termsUrl=termsUrl;
  sendGtaDiscord('convenio','📄 Términos actualizados',[gtaField('Categoría',category),gtaField('Convenio',item.name),gtaField('Contrato',termsUrl || 'Quitado',false),gtaField('Editado por',req.body.user||'Theory')],'Contrato de convenio actualizado.');
  writeDb(db);
  res.json({ok:true,item});
});


app.post('/api/product/save',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  if(username!=='theory') return res.status(403).json({ok:false,error:'Solo Theory puede crear o editar productos'});
  const id=String(req.body.id||'').trim();
  const name=String(req.body.name||'').trim();
  const cat=String(req.body.cat||'').trim();
  if(!name || !cat) return res.status(400).json({ok:false,error:'Falta nombre o categoría'});
  let item=id ? db.products.find(p=>String(p.id)===id) : null;
  if(!item){ item={id:uid(), name, cat, normal:0, convenio:0, oferta:0}; db.products.push(item); }
  item.name=name; item.cat=cat; item.normal=Number(req.body.normal||0); item.convenio=Number(req.body.convenio||0); item.oferta=Number(req.body.oferta||0);
  sendGtaDiscord('producto','🛠️ Producto '+(id?'editado':'creado'),[gtaField('Producto',item.name),gtaField('Categoría',item.cat),gtaField('Precio normal','$'+money(item.normal)),gtaField('Precio convenio',item.convenio?'$'+money(item.convenio):'—'),gtaField('Por','Theory')],'Catálogo actualizado.');
  writeDb(db); res.json({ok:true,item});
});
app.post('/api/product/delete',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  if(username!=='theory') return res.status(403).json({ok:false,error:'Solo Theory puede borrar productos'});
  const id=String(req.body.id||'').trim();
  const idx=db.products.findIndex(p=>String(p.id)===id);
  if(idx<0) return res.status(404).json({ok:false,error:'Producto no encontrado'});
  const removed=db.products.splice(idx,1)[0];
  addLiveEvent(db,'producto','Producto eliminado',`${actor.name} eliminó un producto`); sendGtaDiscord('producto','🗑️ Producto eliminado',[gtaField('Producto',removed.name),gtaField('Categoría',removed.cat),gtaField('Por','Theory')],'Catálogo actualizado.');
  writeDb(db); res.json({ok:true});
});

app.post('/api/reset-all',(req,res)=>{
  const db=readDb();
  const username=String(req.body.username||'').toLowerCase();
  const u=db.users.find(x=>String(x.username).toLowerCase()===username);
  if(!u || String(u.username).toLowerCase()!=='theory') return res.status(403).json({error:'Solo Theory puede borrar todos los datos'});
  db.sessions={};
  db.fichajes=[];
  db.ventas=[];
  db.ausencias=[];
  db.eventos=[];
  db.placas=[];
  sendGtaDiscord('sistema','🧹 Datos borrados',[gtaField('Acción','Borrado completo'),gtaField('Responsable','Theory'),gtaField('Hora',new Date().toLocaleString('es-ES'))],'Se han reiniciado fichajes, ventas, ausencias, eventos, placas y personal activo.');
  writeDb(db);
  res.json({ok:true});
});

app.get('/api/export/:type',(req,res)=>{ const db=readDb(); const map={ventas:db.ventas,fichajes:db.fichajes,eventos:db.eventos,placas:db.placas,ausencias:db.ausencias}; const rows=map[req.params.type]||[]; const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Datos'); const buf=XLSX.write(wb,{type:'buffer',bookType:'xlsx'}); res.setHeader('Content-Disposition',`attachment; filename=${req.params.type}.xlsx`); res.end(buf); });

cron.schedule('0 20 * * 0',()=>{ const db=readDb(); const lines=db.users.map(u=>`• ${u.name}: ${Math.floor(userMinutes(db,u.username)/60)}h ${userMinutes(db,u.username)%60}min`).join('\n'); sendGtaDiscord('sistema',"📊 Resumen semanal de horas",[gtaField('Horas por empleado',lines,false)],"Reporte automático dominical de Benny's Original."); }, { timezone:'Europe/Madrid' });
io.on('connection', socket=>{ socket.emit('state', publicState(readDb())); });
server.listen(PORT,()=>console.log('Benny server http://localhost:'+PORT));
