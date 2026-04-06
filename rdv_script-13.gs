// ═══════════════════════════════════════════════════
// APP RÉSERVATION PRO v8 — Google Apps Script
// ═══════════════════════════════════════════════════

var CONFIG = {
  NOM: "Mon Salon Pro",
  ADRESSE: "12 rue de la Paix, Lyon",
  TEL: "04 72 00 00 00",
  EMAIL_PRO: "",
  COULEUR: "#6366F1",
  EMOJI: "💈",
  DUREE: 30,
  HEURE_DEBUT: "09:00",
  HEURE_FIN: "19:00",
  MOT_DE_PASSE: "salon2026",
  SERVICES: [
    { nom: "Coupe homme", duree: 30, prix: 20 },
    { nom: "Coupe femme", duree: 45, prix: 35 },
    { nom: "Barbe", duree: 20, prix: 15 },
    { nom: "Coupe et Barbe", duree: 50, prix: 30 },
    { nom: "Coloration", duree: 90, prix: 65 },
    { nom: "Brushing", duree: 30, prix: 25 }
  ]
};

function doGet(e) {
  var page = e.parameter.page || "home";
  if (page === "creneaux") return getCreneaux(e);
  if (page === "confirmer") return confirmerRDV(e);
  if (page === "admin") return showAdmin(e);
  if (page === "annuler") return annulerRDV(e);
  if (page === "saveajout") return saveAjoutManuel(e);
  return showHome();
}

function timeToMin(t) { var p=t.split(":"); return parseInt(p[0])*60+parseInt(p[1]); }
function minToTime(m) { var h=Math.floor(m/60),mn=m%60; return (h<10?"0":"")+h+":"+(mn<10?"0":"")+mn; }
function getTomorrow() { var d=new Date(); d.setDate(d.getDate()+1); return d.toISOString().split("T")[0]; }
function getMaxDate() { var d=new Date(); d.setDate(d.getDate()+60); return d.toISOString().split("T")[0]; }
function getToday() { return new Date().toISOString().split("T")[0]; }

function getWS() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName("RDV");
  if (!ws) {
    ws = ss.insertSheet("RDV");
    ws.getRange(1,1,1,10).setValues([["ID","Date","Heure","Client","Tel","Email","Service","Prix","Duree","Statut"]]);
  }
  return ws;
}

function dateToISO(val) {
  // Convertit n'importe quel format en YYYY-MM-DD
  if (val instanceof Date) {
    var yyyy = val.getFullYear();
    var mm = (val.getMonth()+1 < 10 ? "0" : "") + (val.getMonth()+1);
    var dd = (val.getDate() < 10 ? "0" : "") + val.getDate();
    return yyyy + "-" + mm + "-" + dd;
  }
  if (typeof val === "string") {
    // Format DD/MM/YYYY
    if (val.indexOf("/") > -1) {
      var p = val.split("/");
      if (p.length === 3) {
        if (p[2].length === 4) return p[2]+"-"+p[1]+"-"+p[0]; // DD/MM/YYYY
        if (p[0].length === 4) return p[0]+"-"+p[1]+"-"+p[2]; // YYYY/MM/DD
      }
    }
    // Format DD-MM-YYYY
    if (val.indexOf("-") > -1) {
      var p2 = val.split("-");
      if (p2.length === 3 && p2[0].length === 2) return p2[2]+"-"+p2[1]+"-"+p2[0];
    }
  }
  return val; // Déjà en YYYY-MM-DD
}

function getRDVs() {
  var ws = getWS();
  if (ws.getLastRow() < 2) return [];
  var vals = ws.getRange(2,1,ws.getLastRow()-1,10).getValues();
  return vals.map(function(r) {
    r[1] = dateToISO(r[1]);
    return r;
  });
}

function getCreneaux(e) {
  var date=e.parameter.date, duree=parseInt(e.parameter.duree)||CONFIG.DUREE;
  var pris=[];
  getRDVs().forEach(function(r){ if(r[1]===date&&r[9]!=="Annule") pris.push({heure:r[2],duree:parseInt(r[8])||30}); });
  var creneaux=[], debut=timeToMin(CONFIG.HEURE_DEBUT), fin=timeToMin(CONFIG.HEURE_FIN);
  for(var t=debut;t+duree<=fin;t+=CONFIG.DUREE){
    var h=minToTime(t), ok=true;
    pris.forEach(function(p){ var ps=timeToMin(p.heure),pe=ps+p.duree; if(t<pe&&t+duree>ps)ok=false; });
    if(ok) creneaux.push(h);
  }
  return ContentService.createTextOutput(JSON.stringify({creneaux:creneaux})).setMimeType(ContentService.MimeType.JSON);
}

function confirmerRDV(e) {
  var ws=getWS();
  var id="RDV-"+ws.getLastRow().toString().padStart(4,"0");
  ws.appendRow([id,e.parameter.date,e.parameter.heure,e.parameter.nom,e.parameter.tel,e.parameter.email||"",e.parameter.service,e.parameter.prix,e.parameter.duree,"Confirme"]);
  if(e.parameter.email&&e.parameter.email.indexOf("@")>0){
    try{ MailApp.sendEmail(e.parameter.email,"RDV confirme - "+CONFIG.NOM,"Bonjour "+e.parameter.nom+",\n\nVotre RDV est confirme!\n\nDate: "+e.parameter.date+"\nHeure: "+e.parameter.heure+"\nService: "+e.parameter.service+"\nPrix: "+e.parameter.prix+" EU\n\n"+CONFIG.ADRESSE+"\n"+CONFIG.TEL); }catch(err){}
  }
  return HtmlService.createHtmlOutput(getConfirmPage(e.parameter,id)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function annulerRDV(e) {
  var id=e.parameter.id, pwd=e.parameter.pwd;
  if(pwd!==CONFIG.MOT_DE_PASSE) return HtmlService.createHtmlOutput(msgPage("Erreur","Mot de passe incorrect","#EF4444","❌",e)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var ws=getWS(), vals=ws.getDataRange().getValues();
  for(var i=1;i<vals.length;i++){
    if(vals[i][0]===id){ ws.getRange(i+1,10).setValue("Annule");
      return HtmlService.createHtmlOutput(msgPage("Annule","RDV "+id+" annule.","#10B981","✅",e)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }
  return HtmlService.createHtmlOutput(msgPage("Erreur","RDV introuvable","#EF4444","❌",e)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function saveAjoutManuel(e) {
  if(e.parameter.pwd!==CONFIG.MOT_DE_PASSE) return HtmlService.createHtmlOutput(msgPage("Erreur","Mot de passe incorrect","#EF4444","❌",e)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var ws=getWS();
  var id="RDV-"+ws.getLastRow().toString().padStart(4,"0");
  ws.appendRow([id,e.parameter.date,e.parameter.heure,e.parameter.nom,e.parameter.tel,"",e.parameter.service,e.parameter.prix||0,e.parameter.duree||30,"Confirme"]);
  return HtmlService.createHtmlOutput(msgPage("Ajoute","RDV "+id+" cree pour "+e.parameter.nom,"#10B981","✅",e)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function msgPage(titre,msg,color,icon,e) {
  var url=ScriptApp.getService().getUrl();
  return '<html><head><meta name="viewport" content="width=device-width,initial-scale=1"><style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0A0A0F;color:#fff;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;text-align:center}.t{font-size:22px;font-weight:800;margin-bottom:8px}.m{font-size:14px;color:#888;margin-bottom:24px}.btn{padding:14px 28px;background:#6366F1;color:#fff;border-radius:10px;text-decoration:none;font-weight:700;font-size:15px}</style></head><body>'
  +'<div style="font-size:64px;margin-bottom:16px">'+icon+'</div>'
  +'<div class="t" style="color:'+color+'">'+titre+'</div>'
  +'<div class="m">'+msg+'</div>'
  +'<a href="'+url+'?page=admin" class="btn">Retour admin</a>'
  +'</body></html>';
}

function formatDateFR(d) {
  if (!d) return d;
  var p = d.split("-");
  if (p.length === 3) return p[2]+"/"+p[1]+"/"+p[0];
  return d;
}

function getConfirmPage(d,id) {
  var url=ScriptApp.getService().getUrl();
  return '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="UTF-8"><style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0A0A0F;color:#fff;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;text-align:center}.icon{font-size:80px;margin-bottom:16px;animation:pop .5s ease}@keyframes pop{0%{transform:scale(0)}100%{transform:scale(1)}}.t{font-size:24px;font-weight:800;color:#10B981;margin-bottom:6px}.s{font-size:14px;color:#666;margin-bottom:24px}.card{background:#111118;border:1.5px solid rgba(99,102,241,.3);border-radius:14px;padding:18px;width:100%;max-width:340px;text-align:left;margin-bottom:20px}.row{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid #1e1e2e;font-size:14px}.row:last-child{border-bottom:none;font-weight:700;color:#6366F1;font-size:16px}.lbl{color:#666}.ref{color:#333;font-size:11px;margin-bottom:20px}.btn{display:block;width:100%;max-width:340px;padding:14px;border:none;border-radius:12px;font-size:15px;font-weight:700;cursor:pointer;text-decoration:none;text-align:center;margin-bottom:10px}.bp{background:linear-gradient(135deg,#6366F1,#a855f7);color:#fff}.bs{background:#111118;color:#666;border:1.5px solid #1e1e2e}</style></head><body>'
  +'<div class="icon">✅</div>'
  +'<div class="t">RDV Confirme !</div>'
  +'<div class="s">Votre reservation est enregistree</div>'
  +'<div class="card">'
  +'<div class="row"><span class="lbl">Service</span><span>'+d.service+'</span></div>'
  +'<div class="row"><span class="lbl">Date</span><span>'+formatDateFR(d.date)+'</span></div>'
  +'<div class="row"><span class="lbl">Heure</span><span>'+d.heure+'</span></div>'
  +'<div class="row"><span class="lbl">Duree</span><span>'+d.duree+' min</span></div>'
  +'<div class="row"><span class="lbl">Client</span><span>'+d.nom+'</span></div>'
  +'<div class="row"><span class="lbl">Prix</span><span>'+d.prix+' EU</span></div>'
  +'</div>'
  +'<div class="ref">Ref : '+id+'</div>'
  +'<a href="'+url+'" class="btn bp">Nouveau RDV</a>'
  +'<a href="tel:'+CONFIG.TEL+'" class="btn bs">📞 Appeler</a>'
  +'</body></html>';
}

// ═══════════════════════
// PAGE ADMIN
// ═══════════════════════
function showAdmin(e) {
  var url=ScriptApp.getService().getUrl();
  var pwd=e.parameter.pwd||"";
  if(pwd!==CONFIG.MOT_DE_PASSE) return HtmlService.createHtmlOutput(getLoginPage(url)).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var rdvs=getRDVs(), today=getToday();
  var total=rdvs.length;
  var confirmes=rdvs.filter(function(r){return r[9]==="Confirme";}).length;
  var annules=rdvs.filter(function(r){return r[9]==="Annule";}).length;
  var ca=rdvs.filter(function(r){return r[9]!=="Annule";}).reduce(function(s,r){return s+(parseFloat(r[7])||0);},0);
  var aujourd=rdvs.filter(function(r){return r[1]===today&&r[9]!=="Annule";}).sort(function(a,b){return a[2]>b[2]?1:-1;});
  var avenir=rdvs.filter(function(r){return r[1]>today&&r[9]!=="Annule";}).sort(function(a,b){return a[1]>b[1]?1:a[1]<b[1]?-1:a[2]>b[2]?1:-1;}).slice(0,15);
  var passes=rdvs.filter(function(r){return r[1]<today;}).sort(function(a,b){return a[1]>b[1]?-1:1;}).slice(0,15);
  var statsSvc={};
  rdvs.filter(function(r){return r[9]!=="Annule";}).forEach(function(r){var k=r[6]||"Autre";if(!statsSvc[k])statsSvc[k]={nb:0,ca:0};statsSvc[k].nb++;statsSvc[k].ca+=(parseFloat(r[7])||0);});
  var statsArr=Object.keys(statsSvc).map(function(k){return{nom:k,nb:statsSvc[k].nb,ca:statsSvc[k].ca};}).sort(function(a,b){return b.ca-a.ca;});

  function rdvCard(r) {
    var c=r[9]==="Confirme"?"#10B981":r[9]==="Annule"?"#EF4444":"#F59E0B";
    return '<div style="background:#111118;border-radius:10px;padding:12px;margin-bottom:8px;border-left:3px solid '+c+'">'
    +'<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:5px">'
    +'<span style="font-size:13px;font-weight:700">'+r[2]+' — '+r[3]+'</span>'
    +'<span style="font-size:11px;font-weight:600;color:'+c+'">'+r[9]+'</span>'
    +'</div>'
    +'<div style="font-size:12px;color:#aaa;margin-bottom:3px">📅 '+r[1]+' &nbsp; 📞 <a href="tel:'+r[4]+'" style="color:#6366F1;text-decoration:none">'+r[4]+'</a></div>'
    +'<div style="display:flex;justify-content:space-between;align-items:center">'
    +'<span style="font-size:12px;color:#666">✂️ '+r[6]+' &nbsp; 💰 '+r[7]+' EU</span>'
    +(r[9]==="Confirme"?'<a href="'+url+'?page=annuler&id='+r[0]+'&pwd='+pwd+'" onclick="return confirm(\'Annuler ce RDV ?\')" style="font-size:11px;color:#EF4444;text-decoration:none;padding:3px 8px;background:#1A0505;border-radius:6px">Annuler</a>':"")
    +'</div></div>';
  }

  var servOpts=CONFIG.SERVICES.map(function(s){return '<option value="'+s.nom+'">'+s.nom+' ('+s.prix+' EU)</option>';}).join("");

  var html='<!DOCTYPE html><html><head>'
  +'<meta name="viewport" content="width=device-width,initial-scale=1">'
  +'<meta charset="UTF-8"><title>Admin</title>'
  +'<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0A0A0F;color:#fff}'
  +'.hdr{background:linear-gradient(135deg,#6366F1,#4F46E5);padding:16px;display:flex;justify-content:space-between;align-items:center}'
  +'.hdr h1{font-size:16px;font-weight:700}.hdr a{color:rgba(255,255,255,.8);font-size:12px;text-decoration:none;background:rgba(255,255,255,.15);padding:6px 12px;border-radius:8px}'
  +'.stats{display:grid;grid-template-columns:1fr 1fr;gap:10px;padding:14px}'
  +'.stat{background:#111118;border-radius:12px;padding:14px;text-align:center;border:1px solid #1e1e2e}'
  +'.sv{font-size:20px;font-weight:800}.sl{font-size:10px;color:#888;margin-top:3px}'
  +'.tabs{display:flex;overflow-x:auto;gap:6px;padding:0 14px 12px;scrollbar-width:none}'
  +'.tab{flex-shrink:0;padding:8px 14px;border-radius:20px;font-size:12px;font-weight:600;cursor:pointer;border:none;font-family:sans-serif}'
  +'.tab.on{background:#6366F1;color:#fff}.tab.off{background:#1e1e2e;color:#888}'
  +'.sec{padding:0 14px 16px;display:none}.sec.show{display:block}'
  +'.stitle{font-size:10px;font-weight:700;color:#6366F1;text-transform:uppercase;letter-spacing:1px;margin-bottom:10px}'
  +'.empty{text-align:center;color:#555;padding:24px;font-size:13px}'
  +'input,select{width:100%;padding:12px;background:#111118;border:1.5px solid #1e1e2e;border-radius:10px;color:#fff;font-size:14px;font-family:sans-serif;margin-bottom:10px}'
  +'.sbtn{width:100%;padding:14px;background:#6366F1;color:#fff;border:none;border-radius:10px;font-size:15px;font-weight:700;cursor:pointer;font-family:sans-serif}'
  +'.safe{height:40px}'
  +'</style></head><body>'
  +'<div class="hdr"><h1>'+CONFIG.EMOJI+' '+CONFIG.NOM+'</h1><a href="'+url+'">Site client</a></div>'
  +'<div class="stats">'
  +'<div class="stat"><div class="sv" style="color:#F59E0B">'+ca.toFixed(0)+' EU</div><div class="sl">CA Total</div></div>'
  +'<div class="stat"><div class="sv" style="color:#10B981">'+confirmes+'</div><div class="sl">Confirmes</div></div>'
  +'<div class="stat"><div class="sv" style="color:#6366F1">'+aujourd.length+'</div><div class="sl">Aujourd\'hui</div></div>'
  +'<div class="stat"><div class="sv" style="color:#EF4444">'+annules+'</div><div class="sl">Annules</div></div>'
  +'</div>'
  +'<div class="tabs">'
  +'<button class="tab on" onclick="showTab(0,this)">📅 Aujourd\'hui ('+aujourd.length+')</button>'
  +'<button class="tab off" onclick="showTab(1,this)">⏳ A venir ('+avenir.length+')</button>'
  +'<button class="tab off" onclick="showTab(2,this)">📊 Stats</button>'
  +'<button class="tab off" onclick="showTab(3,this)">📋 Historique</button>'
  +'<button class="tab off" onclick="showTab(4,this)">➕ Ajouter</button>'
  +'</div>'
  +'<div class="sec show" id="tab0"><div class="stitle">RDV du jour</div>'+(aujourd.length?aujourd.map(rdvCard).join(""):'<div class="empty">😴 Aucun RDV aujourd\'hui</div>')+'</div>'
  +'<div class="sec" id="tab1"><div class="stitle">Prochains RDV</div>'+(avenir.length?avenir.map(rdvCard).join(""):'<div class="empty">Aucun RDV a venir</div>')+'</div>'
  +'<div class="sec" id="tab2"><div class="stitle">Performance par service</div>'
  +(statsArr.length?statsArr.map(function(s){var pct=ca>0?Math.round(s.ca/ca*100):0;return '<div style="background:#111118;border-radius:10px;padding:12px;margin-bottom:8px;display:flex;justify-content:space-between;align-items:center"><div><div style="font-size:13px;font-weight:600;margin-bottom:4px">'+s.nom+'</div><div style="font-size:11px;color:#666">'+s.nb+' RDV &nbsp; '+pct+'% du CA</div><div style="margin-top:6px;height:4px;background:#1e1e2e;border-radius:2px"><div style="height:4px;background:#6366F1;border-radius:2px;width:'+pct+'%"></div></div></div><div style="text-align:right"><div style="font-size:15px;font-weight:800;color:#6366F1">'+s.ca.toFixed(0)+' EU</div><div style="font-size:11px;color:#666">'+s.nb+' rdv</div></div></div>';}).join(""):'<div class="empty">Aucune donnee</div>')
  +'</div>'
  +'<div class="sec" id="tab3"><div class="stitle">Historique</div>'+(passes.length?passes.map(rdvCard).join(""):'<div class="empty">Aucun historique</div>')+'</div>'
  +'<div class="sec" id="tab4"><div class="stitle">Ajouter un RDV</div>'
  +'<form action="'+url+'" method="get">'
  +'<input type="hidden" name="page" value="saveajout">'
  +'<input type="hidden" name="pwd" value="'+pwd+'">'
  +'<input type="text" name="nom" placeholder="Nom du client *" required>'
  +'<input type="tel" name="tel" placeholder="Telephone *" required>'
  +'<input type="date" name="date" min="'+getToday()+'" required>'
  +'<input type="time" name="heure" required>'
  +'<select name="service">'+servOpts+'</select>'
  +'<input type="number" name="prix" placeholder="Prix EU">'
  +'<input type="hidden" name="duree" value="30">'
  +'<button type="submit" class="sbtn">Ajouter le RDV</button>'
  +'</form></div>'
  +'<div class="safe"></div>'
  +'<script>function showTab(n,el){for(var i=0;i<5;i++){var t=document.getElementById("tab"+i);if(t)t.className="sec"+(i===n?" show":"");}document.querySelectorAll(".tab").forEach(function(t,i){t.className="tab "+(i===n?"on":"off");});}</script>'
  +'</body></html>';

  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getLoginPage(url) {
  return '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta charset="UTF-8"><style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:sans-serif;background:#0A0A0F;color:#fff;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px}.card{background:#111118;border:1.5px solid #1e1e2e;border-radius:16px;padding:28px;width:100%;max-width:340px;text-align:center}.logo{font-size:48px;margin-bottom:12px}.t{font-size:20px;font-weight:800;margin-bottom:4px}.s{font-size:13px;color:#666;margin-bottom:24px}input{width:100%;padding:14px;background:#0A0A0F;border:1.5px solid #1e1e2e;border-radius:10px;color:#fff;font-size:16px;font-family:sans-serif;text-align:center;letter-spacing:4px;margin-bottom:14px}input:focus{outline:none;border-color:#6366F1}.btn{width:100%;padding:14px;background:linear-gradient(135deg,#6366F1,#a855f7);color:#fff;border:none;border-radius:10px;font-size:16px;font-weight:700;cursor:pointer;font-family:sans-serif}</style></head><body><div class="card"><div class="logo">🔒</div><div class="t">Acces Pro</div><div class="s">Entrez votre mot de passe</div><form action="'+url+'" method="get"><input type="hidden" name="page" value="admin"><input type="password" name="pwd" placeholder="••••••••" autofocus><button type="submit" class="btn">Connexion</button></form></div></body></html>';
}

// ═══════════════════════
// PAGE ACCUEIL CLIENT
// ═══════════════════════
function showHome() {
  var url = ScriptApp.getService().getUrl();

  // Générer les cartes services en HTML pur côté serveur
  var servicesCards = "";
  var servicesData = "var SVCS=[";
  for (var i = 0; i < CONFIG.SERVICES.length; i++) {
    var s = CONFIG.SERVICES[i];
    servicesCards += '<button type="button" class="scard" id="sc'+i+'" onclick="pickSvc('+i+')">'
      + '<div class="sname">'+s.nom+'</div>'
      + '<div class="sinfo"><span class="sprix">'+s.prix+' EU</span><span class="sdur">'+s.duree+' min</span></div>'
      + '</button>';
    servicesData += '{nom:"'+s.nom+'",duree:'+s.duree+',prix:'+s.prix+'}';
    if (i < CONFIG.SERVICES.length-1) servicesData += ",";
  }
  servicesData += "];";

  var html = '<!DOCTYPE html><html><head>'
  + '<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">'
  + '<meta charset="UTF-8"><title>'+CONFIG.NOM+'</title>'
  + '<style>'
  + '*{margin:0;padding:0;box-sizing:border-box;-webkit-tap-highlight-color:transparent}'
  + 'body{font-family:sans-serif;background:#0A0A0F;color:#fff;min-height:100vh}'
  + '.hero{background:linear-gradient(160deg,#1a1a2e,#16213e,#0f3460);padding:32px 20px 24px;text-align:center;position:relative;overflow:hidden}'
  + '.hero::before{content:"";position:absolute;top:0;left:0;right:0;bottom:0;background:radial-gradient(circle at 30% 50%,rgba(99,102,241,.3),transparent 60%)}'
  + '.hero-in{position:relative;z-index:1}'
  + '.badge{display:inline-block;background:linear-gradient(135deg,#f59e0b,#ef4444);color:#fff;font-size:11px;font-weight:700;padding:5px 14px;border-radius:20px;letter-spacing:1px;text-transform:uppercase;margin-bottom:14px}'
  + '.logo-w{width:76px;height:76px;background:rgba(255,255,255,.1);border-radius:22px;display:flex;align-items:center;justify-content:center;font-size:38px;margin:0 auto 14px;border:1px solid rgba(255,255,255,.2)}'
  + '.htitle{font-size:24px;font-weight:800;margin-bottom:6px}'
  + '.hsous{font-size:13px;color:rgba(255,255,255,.6);margin-bottom:14px}'
  + '.stars{color:#f59e0b;font-size:15px;letter-spacing:2px}'
  + '.note{font-size:14px;font-weight:700;margin-left:6px}'
  + '.navis{font-size:12px;color:rgba(255,255,255,.4);margin-left:4px}'
  + '.chips{display:flex;flex-wrap:wrap;justify-content:center;gap:8px;margin-top:12px}'
  + '.chip{background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.12);border-radius:20px;padding:5px 12px;font-size:11px;color:rgba(255,255,255,.7)}'
  + '.steps{display:flex;justify-content:center;align-items:center;gap:4px;padding:12px 16px;background:#111118;border-bottom:1px solid #1e1e2e}'
  + '.step{font-size:11px;font-weight:600;color:#555;display:flex;align-items:center;gap:4px}'
  + '.step.on{color:#6366F1}.step.ok{color:#10B981}'
  + '.sn{width:20px;height:20px;border-radius:50%;background:#1e1e2e;display:flex;align-items:center;justify-content:center;font-size:10px;font-weight:700}'
  + '.step.on .sn{background:#6366F1;color:#fff}.step.ok .sn{background:#10B981;color:#fff}'
  + '.sep{flex:1;height:1px;background:#1e1e2e;max-width:14px}'
  + '.ct{padding:18px;max-width:480px;margin:0 auto}'
  + '.stl{font-size:10px;font-weight:700;color:#6366F1;text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px}'
  + '.sgrid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:20px}'
  + '.scard{background:#111118;border:2px solid #1e1e2e;border-radius:14px;padding:16px 12px;cursor:pointer;display:block;width:100%;text-align:left;color:#fff;font-family:sans-serif}'
  + '.scard.sel{border-color:#6366F1;background:rgba(99,102,241,.12)}'
  + '.sname{font-size:13px;font-weight:600;margin-bottom:10px}'
  + '.sinfo{display:flex;justify-content:space-between;align-items:center}'
  + '.sprix{font-size:16px;font-weight:800;color:#6366F1}'
  + '.sdur{font-size:10px;color:#555;background:#1e1e2e;padding:2px 7px;border-radius:6px}'
  + '.avis-row{display:flex;gap:10px;overflow-x:auto;padding-bottom:8px;margin-bottom:20px;scrollbar-width:none}'
  + '.av{flex-shrink:0;width:200px;background:#111118;border:1px solid #1e1e2e;border-radius:12px;padding:12px}'
  + '.av-s{color:#f59e0b;font-size:13px;margin-bottom:6px}'
  + '.av-t{font-size:12px;color:#888;line-height:1.5;margin-bottom:6px}'
  + '.av-a{font-size:11px;font-weight:600;color:#555}'
  + '.ninfo{background:#111118;border:1px solid #1e1e2e;border-radius:12px;padding:14px;font-size:12px;color:#666;margin-bottom:16px;line-height:1.9}'
  + '.field{margin-bottom:14px}'
  + '.field label{display:block;font-size:10px;font-weight:700;color:#888;text-transform:uppercase;letter-spacing:.5px;margin-bottom:7px}'
  + '.field input{width:100%;padding:14px;background:#111118;border:2px solid #1e1e2e;border-radius:12px;color:#fff;font-size:15px;font-family:sans-serif}'
  + '.field input:focus{outline:none;border-color:#6366F1}'
  + '.iw{position:relative;margin-bottom:14px}'
  + '.iw label{display:block;font-size:10px;font-weight:700;color:#888;text-transform:uppercase;letter-spacing:.5px;margin-bottom:7px}'
  + '.iw input{width:100%;padding:14px 14px 14px 42px;background:#111118;border:2px solid #1e1e2e;border-radius:12px;color:#fff;font-size:15px;font-family:sans-serif}'
  + '.iw input:focus{outline:none;border-color:#6366F1}'
  + '.ii{position:absolute;left:13px;bottom:14px;font-size:16px}'
  + '.clist{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:16px}'
  + '.ci{background:#111118;border:2px solid #1e1e2e;border-radius:10px;padding:10px 4px;text-align:center;font-size:13px;font-weight:600;cursor:pointer;display:block;width:100%;color:#fff;font-family:sans-serif}'
  + '.ci.sel{background:#6366F1;border-color:#6366F1;color:#fff}'
  + '.recap{background:#111118;border:2px solid rgba(99,102,241,.3);border-radius:14px;padding:16px;margin-bottom:16px}'
  + '.rr{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid #1e1e2e;font-size:14px}'
  + '.rr:last-child{border-bottom:none;font-weight:700;color:#6366F1;font-size:16px}'
  + '.rl{color:#666}'
  + '.btn{display:block;width:100%;padding:16px;border:none;border-radius:12px;font-size:16px;font-weight:700;cursor:pointer;font-family:sans-serif;margin-bottom:10px}'
  + '.bp{background:linear-gradient(135deg,#6366F1,#a855f7);color:#fff}'
  + '.bp:disabled{opacity:.4}'
  + '.bs{background:#111118;color:#555;border:2px solid #1e1e2e}'
  + '.wa{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;padding:14px;background:#25D366;color:#fff;border:none;border-radius:12px;font-size:15px;font-weight:700;cursor:pointer;font-family:sans-serif;margin-bottom:10px;text-decoration:none}'
  + '.gm{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;padding:14px;background:#111118;color:#4285F4;border:2px solid #1e1e2e;border-radius:12px;font-size:15px;font-weight:700;cursor:pointer;font-family:sans-serif;margin-bottom:10px;text-decoration:none}'
  + '.safe{height:50px}'
  + '.adm{text-align:center;padding:12px;color:#222;font-size:11px}'
  + '.adm a{color:#222;text-decoration:none}'
  + '.et{display:none}.et.show{display:block}'
  + '.nc{text-align:center;color:#555;font-size:13px;padding:20px;background:#111118;border-radius:12px}'
  + '.ld{text-align:center;padding:20px;color:#6366F1;font-size:13px}'
  + '</style></head><body>'

  + '<div class="hero"><div class="hero-in">'
  + '<div class="badge">🎁 -10% pour le 1er RDV</div>'
  + '<div class="logo-w">'+CONFIG.EMOJI+'</div>'
  + '<div class="htitle">'+CONFIG.NOM+'</div>'
  + '<div class="hsous">Reservez en ligne · Rapide et simple</div>'
  + '<div><span class="stars">★★★★★</span><span class="note">4.9</span><span class="navis">(127 avis)</span></div>'
  + '<div class="chips">'
  + '<div class="chip">📍 '+CONFIG.ADRESSE+'</div>'
  + '<div class="chip">📞 '+CONFIG.TEL+'</div>'
  + '<div class="chip">⏰ '+CONFIG.HEURE_DEBUT+'-'+CONFIG.HEURE_FIN+'</div>'
  + '</div></div></div>'

  + '<div class="steps" id="steps">'
  + '<div class="step on" id="st1"><div class="sn">1</div><span>Service</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st2"><div class="sn">2</div><span>Creneau</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st3"><div class="sn">3</div><span>Infos</span></div>'
  + '<div class="sep"></div>'
  + '<div class="step" id="st4"><div class="sn">4</div><span>Confirm.</span></div>'
  + '</div>'

  + '<div class="ct">'

  // ÉTAPE 1
  + '<div class="et show" id="e1">'
  + '<div class="stl">Nos services</div>'
  + '<div class="sgrid">' + servicesCards + '</div>'
  + '<div class="stl">Avis clients</div>'
  + '<div class="avis-row">'
  + '<div class="av"><div class="av-s">★★★★★</div><div class="av-t">Super salon ! Coupe impeccable et ambiance top. Je recommande vivement.</div><div class="av-a">Marie L.</div></div>'
  + '<div class="av"><div class="av-s">★★★★★</div><div class="av-t">Reservation ultra simple, personnel au top. Je reviens chaque mois !</div><div class="av-a">Thomas R.</div></div>'
  + '<div class="av"><div class="av-s">★★★★☆</div><div class="av-t">Excellent travail sur la barbe. Propre et professionnel.</div><div class="av-a">Kevin M.</div></div>'
  + '<div class="av"><div class="av-s">★★★★★</div><div class="av-t">La meilleure coloration. Resultat parfait !</div><div class="av-a">Sophie B.</div></div>'
  + '</div>'
  + '<div class="ninfo">⏰ Ouvert '+CONFIG.HEURE_DEBUT+' - '+CONFIG.HEURE_FIN+'<br>📍 '+CONFIG.ADRESSE+'<br>📞 '+CONFIG.TEL+'</div>'
  + '<button class="btn bp" id="btn1" onclick="go(2)">Continuer →</button>'
  + '<a href="https://wa.me/33'+CONFIG.TEL.replace(/[^0-9]/g,'').slice(1)+'" class="wa">💬 WhatsApp</a>'
  + '<a href="https://maps.google.com/?q='+CONFIG.ADRESSE+'" target="_blank" class="gm">📍 Google Maps</a>'
  + '</div>'

  // ÉTAPE 2
  + '<div class="et" id="e2">'
  + '<div class="stl">Choisissez une date</div>'
  + '<div class="field"><label>Date</label><input type="date" id="dateIn" min="'+getTomorrow()+'" max="'+getMaxDate()+'" onchange="loadC()"></div>'
  + '<div class="stl" style="margin-top:14px">Creneaux disponibles</div>'
  + '<div id="czone"><div class="nc">Selectionnez une date</div></div>'
  + '<button class="btn bs" onclick="go(1)" style="margin-top:12px">← Retour</button>'
  + '</div>'

  // ÉTAPE 3
  + '<div class="et" id="e3">'
  + '<div class="stl">Vos coordonnees</div>'
  + '<div class="iw"><label>Nom complet *</label><span class="ii">👤</span><input type="text" id="nom" placeholder="Jean Martin"></div>'
  + '<div class="iw"><label>Telephone *</label><span class="ii">📞</span><input type="tel" id="tel" placeholder="06 00 00 00 00"></div>'
  + '<div class="iw"><label>Email (confirmation)</label><span class="ii">📧</span><input type="email" id="email" placeholder="jean@email.fr"></div>'
  + '<div class="ninfo">🔒 Vos donnees sont confidentielles</div>'
  + '<button class="btn bp" onclick="go(4)">Continuer →</button>'
  + '<button class="btn bs" onclick="go(2)">← Retour</button>'
  + '</div>'

  // ÉTAPE 4
  + '<div class="et" id="e4">'
  + '<div class="stl">Recapitulatif</div>'
  + '<div class="recap" id="recap"></div>'
  + '<div class="ninfo">⏰ Arrivez 5 min en avance<br>📞 Annulation possible 2h avant</div>'
  + '<button class="btn bp" id="btnC" onclick="conf()">✅ Confirmer mon RDV</button>'
  + '<button class="btn bs" onclick="go(3)">← Modifier</button>'
  + '</div>'

  + '<div class="safe"></div></div>'
  + '<div class="adm"><a href="'+url+'?page=admin">⚙️ Acces pro</a></div>'

  + '<script>'
  + servicesData
  + 'var URL="'+url+'";'
  + 'function fmtDate(d){if(!d)return d;var p=d.split("-");if(p.length===3&&p[0].length===4)return p[2]+"/"+p[1]+"/"+p[0];return d;}'

  + 'var sel=null,date=null,heure=null;'

  + 'function pickSvc(i){'
  + '  sel=SVCS[i];'
  + '  for(var k=0;k<SVCS.length;k++){var el=document.getElementById("sc"+k);if(el)el.classList.remove("sel");}'
  + '  var c=document.getElementById("sc"+i);if(c)c.classList.add("sel");'
  + '}'

  + 'function go(n){'
  + '  if(n===2&&!sel){alert("Choisissez un service");return;}'
  + '  if(n===4){'
  + '    var nm=document.getElementById("nom").value.trim();'
  + '    var tl=document.getElementById("tel").value.trim();'
  + '    if(!nm||!tl){alert("Nom et telephone obligatoires");return;}'
  + '    if(!heure){alert("Choisissez un creneau");go(2);return;}'
  + '    showRecap();'
  + '  }'
  + '  for(var i=1;i<=4;i++){'
  + '    document.getElementById("e"+i).className="et"+(i===n?" show":"");'
  + '    var st=document.getElementById("st"+i);'
  + '    st.className="step"+(i===n?" on":i<n?" ok":"");'
  + '  }'
  + '  window.scrollTo(0,0);'
  + '}'

  + 'function loadC(){'
  + '  var raw=document.getElementById("dateIn").value;'
  + '  if(!raw)return;heure=null;'
  + '  // Convertir DD/MM/YYYY en YYYY-MM-DD si necessaire'
  + '  if(raw.indexOf("/")>-1){var p=raw.split("/");date=p[2]+"-"+p[1]+"-"+p[0];}else{date=raw;}'
  + '  var z=document.getElementById("czone");'
  + '  z.innerHTML="<div class=\'ld\'>⏳ Chargement...</div>";'
  + '  fetch(URL+"?page=creneaux&date="+date+"&duree="+(sel?sel.duree:30))'
  + '  .then(function(r){return r.json();})'
  + '  .then(function(d){'
  + '    if(!d.creneaux||!d.creneaux.length){z.innerHTML="<div class=\'nc\'>😔 Aucun creneau disponible<br>Essayez une autre date</div>";return;}'
  + '    var div=document.createElement("div");div.className="clist";'
  + '    d.creneaux.forEach(function(h){'
  + '      var btn=document.createElement("button");'
  + '      btn.className="ci";btn.type="button";btn.textContent=h;'
  + '      (function(hh,el){el.addEventListener("click",function(){'
  + '        heure=hh;'
  + '        document.querySelectorAll(".ci").forEach(function(c){c.classList.remove("sel");});'
  + '        el.classList.add("sel");'
  + '      });})(h,btn);'
  + '      div.appendChild(btn);'
  + '    });'
  + '    z.innerHTML="";z.appendChild(div);'
  + '    var nb=document.createElement("button");'
  + '    nb.className="btn bp";nb.style.marginTop="12px";nb.textContent="Continuer →";'
  + '    nb.addEventListener("click",function(){go(3);});'
  + '    z.appendChild(nb);'
  + '  })'
  + '  .catch(function(){z.innerHTML="<div class=\'nc\'>❌ Erreur</div>";});'
  + '}'

  + 'function showRecap(){'
  + '  var nm=document.getElementById("nom").value.trim();'
  + '  document.getElementById("recap").innerHTML='
  + '    "<div class=\'rr\'><span class=\'rl\'>Service</span><span>"+sel.nom+"</span></div>"'
  + '    +"<div class=\'rr\'><span class=\'rl\'>Date</span><span>"+date+"</span></div>"'
  + '    +"<div class=\'rr\'><span class=\'rl\'>Heure</span><span>"+heure+"</span></div>"'
  + '    +"<div class=\'rr\'><span class=\'rl\'>Duree</span><span>"+sel.duree+" min</span></div>"'
  + '    +"<div class=\'rr\'><span class=\'rl\'>Client</span><span>"+nm+"</span></div>"'
  + '    +"<div class=\'rr\'><span class=\'rl\'>Prix</span><span>"+sel.prix+" EU</span></div>";'
  + '}'

  + 'function conf(){'
  + '  var btn=document.getElementById("btnC");'
  + '  btn.disabled=true;btn.textContent="⏳ En cours...";'
  + '  var nm=document.getElementById("nom").value.trim();'
  + '  var tl=document.getElementById("tel").value.trim();'
  + '  var em=document.getElementById("email").value.trim();'
  + '  window.location.href=URL+"?page=confirmer&nom="+encodeURIComponent(nm)'
  + '    +"&tel="+encodeURIComponent(tl)'
  + '    +"&email="+encodeURIComponent(em)'
  + '    +"&date="+date+"&heure="+heure'
  + '    +"&service="+encodeURIComponent(sel.nom)'
  + '    +"&prix="+sel.prix+"&duree="+sel.duree;'
  + '}'
  + '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle(CONFIG.NOM)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
