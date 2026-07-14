// ============================================================
// CoachIEB — Code.gs
// ============================================================

function _adminSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function _deptSS(sheetsId) {
  return SpreadsheetApp.openById(sheetsId);
}

// ──────────────────────────────────────────────────────────────
// WEB APP
// ──────────────────────────────────────────────────────────────

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CoachIEB')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ──────────────────────────────────────────────────────────────
// AUTH
// Login per columna Usuari (col D). Fallback a email.
// ──────────────────────────────────────────────────────────────

function login(usuari, password) {
  try {
    var ss    = _adminSS();
    var sheet = ss.getSheetByName('Usuaris');
    if (!sheet) return { ok: false, error: 'Full Usuaris no trobat' };

    var data    = sheet.getDataRange().getValues();
    var headers = data[0];

    var col = {
      id:       headers.indexOf('id'),
      nom:      headers.indexOf('nom'),
      email:    headers.indexOf('email'),
      usuari:   headers.indexOf('Usuari'),
      pass:     headers.indexOf('passwordHash'),
      rol:      headers.indexOf('rol'),
      depts:    headers.indexOf('depts'),
      classe:   headers.indexOf('classe'),
      sheetsId: headers.indexOf('id Sheets')
    };

    var input     = usuari.trim().toLowerCase();
    var passInput = password.trim();

    for (var i = 1; i < data.length; i++) {
      var row       = data[i];
      var rowUsuari = col.usuari >= 0 ? String(row[col.usuari] || '').trim().toLowerCase() : '';
      var rowEmail  = String(row[col.email]  || '').trim().toLowerCase();
      var rowPass   = String(row[col.pass]   || '').trim();

      var match = (rowUsuari === input) || (rowEmail === input);
      if (match && rowPass === passInput) {
        return {
          ok: true,
          user: {
            id:       String(row[col.id]       || ''),
            nom:      String(row[col.nom]       || ''),
            email:    String(row[col.email]     || ''),
            usuari:   String(row[col.usuari >= 0 ? col.usuari : col.email] || ''),
            rol:      String(row[col.rol]       || ''),
            depts:    String(row[col.depts]     || ''),
            classe:   String(row[col.classe]    || ''),
            sheetsId: String(row[col.sheetsId]  || '')
          }
        };
      }
    }
    return { ok: false, error: 'Credencials incorrectes' };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}

// ──────────────────────────────────────────────────────────────
// DIAGNÒSTIC LOGIN
// ──────────────────────────────────────────────────────────────

function diagLogin(usuari, password) {
  var log    = [];
  var result = { ok: false, log: log };

  try {
    var ss;
    try {
      ss = _adminSS();
      log.push({ ok: true, msg: 'Spreadsheet: "' + ss.getName() + '" (id: ' + ss.getId() + ')' });
    } catch(e) {
      log.push({ ok: false, msg: 'ERROR obrint Spreadsheet: ' + e.toString() });
      return result;
    }

    var sheet = ss.getSheetByName('Usuaris');
    if (!sheet) {
      log.push({ ok: false, msg: 'Full "Usuaris" NO trobat' });
      log.push({ ok: false, msg: 'Fulls disponibles: ' + ss.getSheets().map(function(s){ return s.getName(); }).join(', ') });
      return result;
    }
    log.push({ ok: true, msg: 'Full "Usuaris" trobat' });

    var data    = sheet.getDataRange().getValues();
    var headers = data[0];
    log.push({ ok: true, msg: 'Files: ' + data.length + ' | Capçaleres: ' + headers.join(' | ') });

    var col = {
      id:       headers.indexOf('id'),
      nom:      headers.indexOf('nom'),
      email:    headers.indexOf('email'),
      usuari:   headers.indexOf('Usuari'),
      pass:     headers.indexOf('passwordHash'),
      rol:      headers.indexOf('rol'),
      depts:    headers.indexOf('depts'),
      classe:   headers.indexOf('classe'),
      sheetsId: headers.indexOf('id Sheets')
    };

    var required = ['id','nom','email','pass','rol'];
    var missing  = required.filter(function(k){ return col[k] === -1; });
    if (missing.length) {
      log.push({ ok: false, msg: 'Columnes no trobades: ' + missing.join(', ') });
      return result;
    }
    log.push({ ok: true, msg: 'Columnes OK. Usuari a col ' + col.usuari });

    var input = usuari.trim().toLowerCase();
    var filaT = -1;
    for (var i = 1; i < data.length; i++) {
      var rU = col.usuari >= 0 ? String(data[i][col.usuari] || '').trim().toLowerCase() : '';
      var rE = String(data[i][col.email] || '').trim().toLowerCase();
      if (rU === input || rE === input) { filaT = i; break; }
    }

    if (filaT === -1) {
      log.push({ ok: false, msg: 'Usuari "' + usuari + '" NO trobat' });
      var llista = [];
      for (var j = 1; j < data.length; j++) {
        var u = col.usuari >= 0 ? String(data[j][col.usuari] || '').trim() : '';
        var e = String(data[j][col.email] || '').trim();
        if (u) llista.push(u + ' (' + e + ')');
      }
      log.push({ ok: false, msg: 'Usuaris registrats: ' + (llista.length ? llista.join(', ') : '(cap)') });
      return result;
    }
    log.push({ ok: true, msg: 'Usuari trobat a fila ' + (filaT + 1) });

    var row    = data[filaT];
    var passDB = String(row[col.pass] || '').trim();
    if (passDB !== password.trim()) {
      log.push({ ok: false, msg: 'Contrasenya incorrecta (longitud BD: ' + passDB.length + ', input: ' + password.trim().length + ')' });
      return result;
    }
    log.push({ ok: true, msg: 'Contrasenya correcta' });

    var user = {
      id: String(row[col.id]||''), nom: String(row[col.nom]||''),
      email: String(row[col.email]||''), rol: String(row[col.rol]||''),
      depts: String(row[col.depts]||''), classe: String(row[col.classe]||''),
      sheetsId: String(row[col.sheetsId]||'')
    };
    log.push({ ok: true, msg: 'Usuari: ' + JSON.stringify(user) });

    if (user.rol === 'professor' && user.sheetsId) {
      try {
        var ds = SpreadsheetApp.openById(user.sheetsId);
        log.push({ ok: true, msg: 'Sheets professor accessible: "' + ds.getName() + '"' });
        log.push({ ok: true, msg: 'Fulls: ' + ds.getSheets().map(function(s){ return s.getName(); }).join(', ') });
      } catch(e2) {
        log.push({ ok: false, msg: 'ERROR accedint Sheets professor: ' + e2.toString() });
      }
    } else if (user.rol === 'professor') {
      log.push({ ok: false, msg: 'Professor sense id Sheets configurat' });
    }

    result.ok   = true;
    result.user = user;
    return result;

  } catch(e) {
    log.push({ ok: false, msg: 'ERROR inesperat: ' + e.toString() });
    return result;
  }
}

// ──────────────────────────────────────────────────────────────
// CRUD GENÈRIC
// ──────────────────────────────────────────────────────────────

function getData(sheetsId, sheetName) {
  try {
    var ss    = sheetsId ? _deptSS(sheetsId) : _adminSS();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    var headers = data[0];
    var result  = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var obj = {};
      var hasContent = false;
      for (var j = 0; j < headers.length; j++) {
        var val = row[j];
        if (val instanceof Date) val = val.toISOString();
        obj[headers[j]] = val;
        if (val !== '' && val !== null && val !== undefined) hasContent = true;
      }
      if (hasContent) result.push(obj);
    }
    return result;
  } catch(e) {
    Logger.log('getData error: ' + e);
    return [];
  }
}

function saveRecord(sheetsId, sheetName, rec) {
  try {
    var ss    = sheetsId ? _deptSS(sheetsId) : _adminSS();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { ok: false, error: 'Full no trobat: ' + sheetName };

    var data    = sheet.getDataRange().getValues();
    var headers = data[0];

    if (!rec.id || rec.id === '' || rec.id === 'undefined') {
      rec.id = sheetName.replace(/[^a-zA-Z]/g,'').toLowerCase().slice(0,3) + '_' + Date.now();
    }
    rec.ts = rec.ts || Date.now();

    var idIdx      = headers.indexOf('id');
    var existingRow = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][idIdx]) === String(rec.id)) { existingRow = i + 1; break; }
    }

    var rowData = headers.map(function(h){ return rec[h] !== undefined ? rec[h] : ''; });

    if (existingRow > 0) {
      sheet.getRange(existingRow, 1, 1, rowData.length).setValues([rowData]);
      return { ok: true, action: 'updated', id: rec.id };
    } else {
      sheet.appendRow(rowData);
      return { ok: true, action: 'inserted', id: rec.id };
    }
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

function deleteRecord(sheetsId, sheetName, id) {
  try {
    var ss    = sheetsId ? _deptSS(sheetsId) : _adminSS();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { ok: false, error: 'Full no trobat' };

    var data  = sheet.getDataRange().getValues();
    var idIdx = data[0].indexOf('id');

    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][idIdx]) === String(id)) {
        sheet.deleteRow(i + 1);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Registre no trobat' };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

// ──────────────────────────────────────────────────────────────
// ALUMNES
// ──────────────────────────────────────────────────────────────

function importAlumnes(sheetsId, classe, rows) {
  try {
    var sheetName = classe + '_alumnes';
    var inserits  = 0, actualitzats = 0;
    rows.forEach(function(rec) {
      if (!rec.id) rec.id = 'alum_' + Date.now() + '_' + Math.random().toString(36).slice(2,6);
      var res = saveRecord(sheetsId, sheetName, rec);
      if (res.action === 'inserted') inserits++; else actualitzats++;
    });
    return { ok: true, inserits: inserits, actualitzats: actualitzats };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

// ──────────────────────────────────────────────────────────────
// CONFIG COACH (_config: B2=pat_url, B3=estades_url)
// Estructura: fila 1 = capçalera (clau|valor), B2=pat url, B3=estades url
// ──────────────────────────────────────────────────────────────

function getCoachConfig(sheetsId) {
  try {
    var ss    = _deptSS(sheetsId);
    var sheet = ss.getSheetByName('_config');
    if (!sheet) return { pat_url: '', estades_url: '' };
    var data = sheet.getDataRange().getValues();
    // Llegim per clau (col A) → valor (col B), ignorant la capçalera
    var config = { pat_url: '', estades_url: '' };
    for (var i = 1; i < data.length; i++) {
      var clau = String(data[i][0] || '').trim();
      var val  = String(data[i][1] || '').trim();
      if (clau === 'pat_url' || clau === 'pat')      config.pat_url     = val;
      if (clau === 'estades_url' || clau === 'estades') config.estades_url = val;
    }
    return config;
  } catch(e) {
    Logger.log('getCoachConfig error: ' + e);
    return { pat_url: '', estades_url: '' };
  }
}

function saveCoachConfig(sheetsId, clau, valor) {
  try {
    var ss    = _deptSS(sheetsId);
    var sheet = ss.getSheetByName('_config');
    if (!sheet) {
      sheet = ss.insertSheet('_config');
      sheet.appendRow(['clau', 'valor']);
    }
    var data = sheet.getDataRange().getValues();
    // Cerca la clau i actualitza, o afegeix nova fila
    var clauNorm = (clau === 'pat_url' || clau === 'pat') ? 'pat_url' : 'estades_url';
    for (var i = 1; i < data.length; i++) {
      var k = String(data[i][0] || '').trim();
      if (k === 'pat_url' || k === 'pat') {
        if (clauNorm === 'pat_url') { sheet.getRange(i+1,2).setValue(valor); return { ok: true }; }
      }
      if (k === 'estades_url' || k === 'estades') {
        if (clauNorm === 'estades_url') { sheet.getRange(i+1,2).setValue(valor); return { ok: true }; }
      }
    }
    sheet.appendRow([clauNorm, valor]);
    return { ok: true };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

// ──────────────────────────────────────────────────────────────
// PAT ADMIN (_PAT_: fila 1=capçalera, fila 2=URLs)
// Col A=id, Col B=PAT_1r (url), Col C=PAT_2n (url)
// ──────────────────────────────────────────────────────────────

function getAdminPATUrls() {
  try {
    var ss    = _adminSS();
    var sheet = ss.getSheetByName('_PAT_');
    if (!sheet) return { pat_url_1r: '', pat_url_2n: '' };
    var data = sheet.getDataRange().getValues();
    // Fila 2 (index 1) conté les URLs
    if (data.length < 2) return { pat_url_1r: '', pat_url_2n: '' };
    return {
      pat_url_1r: String(data[1][1] || '').trim(),
      pat_url_2n: String(data[1][2] || '').trim()
    };
  } catch(e) {
    Logger.log('getAdminPATUrls error: ' + e);
    return { pat_url_1r: '', pat_url_2n: '' };
  }
}

function saveAdminPATUrl(curs, url) {
  try {
    var ss    = _adminSS();
    var sheet = ss.getSheetByName('_PAT_');
    if (!sheet) {
      sheet = ss.insertSheet('_PAT_');
      sheet.appendRow(['id','PAT_1r','PAT_2n']);
      sheet.appendRow(['urls','','']);
    }
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      sheet.appendRow(['urls','','']);
      data = sheet.getDataRange().getValues();
    }
    // Col B = 1r (index 1), Col C = 2n (index 2)
    var col = (curs === '2n') ? 3 : 2;
    sheet.getRange(2, col).setValue(url);
    return { ok: true };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

// ──────────────────────────────────────────────────────────────
// CONFIG ADMIN (Config)
// ──────────────────────────────────────────────────────────────

function getConfig() {
  try {
    var ss    = _adminSS();
    var sheet = ss.getSheetByName('Config');
    if (!sheet) return {};
    var data   = sheet.getDataRange().getValues();
    var config = {};
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) config[data[i][0]] = data[i][1];
    }
    return config;
  } catch(e) { return {}; }
}

// ──────────────────────────────────────────────────────────────
// USUARIS
// ──────────────────────────────────────────────────────────────

function getUsuaris() {
  try {
    var ss    = _adminSS();
    var sheet = ss.getSheetByName('Usuaris');
    if (!sheet) return [];
    var data    = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    var headers = data[0];
    var result  = [];
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue;
      var obj = {};
      headers.forEach(function(h, j) {
        var val = row[j];
        if (val instanceof Date) val = val.toISOString();
        obj[h] = val;
      });
      obj.sheetsId = obj['id Sheets'] || '';
      result.push(obj);
    }
    return result;
  } catch(e) { return []; }
}

function saveUsuari(u) {
  if (u.sheetsId !== undefined) u['id Sheets'] = u.sheetsId;
  return saveRecord('', 'Usuaris', u);
}

function deleteUsuari(id) {
  return deleteRecord('', 'Usuaris', id);
}

// ──────────────────────────────────────────────────────────────
// NESE
// ──────────────────────────────────────────────────────────────

function getAllNese() {
  return getData('', '_nese');
}

function saveNese(rec) {
  return saveRecord('', '_nese', rec);
}

function deleteNese(id) {
  return deleteRecord('', '_nese', id);
}

// ──────────────────────────────────────────────────────────────
// CONFLICTES
// ──────────────────────────────────────────────────────────────

function getAllConflictes() {
  try {
    var conflictes = getData('', '_conflictes');
    var passos     = getData('', '_conflictePassos');
    conflictes.forEach(function(c) {
      c.passos = passos.filter(function(p){ return String(p.conflicteId) === String(c.id); });
    });
    return conflictes;
  } catch(e) { return []; }
}

function saveConflicte(rec) {
  return saveRecord('', '_conflictes', rec);
}

function deleteConflicte(id) {
  var res = deleteRecord('', '_conflictes', id);
  if (res.ok) {
    getData('', '_conflictePassos')
      .filter(function(p){ return String(p.conflicteId) === String(id); })
      .forEach(function(p){ deleteRecord('', '_conflictePassos', p.id); });
  }
  return res;
}

function saveConflictePas(rec) {
  return saveRecord('', '_conflictePassos', rec);
}

function deleteConflictePas(id) {
  return deleteRecord('', '_conflictePassos', id);
}

// ──────────────────────────────────────────────────────────────
// TASQUES
// ──────────────────────────────────────────────────────────────

function getTasques() {
  return getData('', '_tasques');
}

function saveTasca(rec) {
  return saveRecord('', '_tasques', rec);
}

function deleteTasca(id) {
  return deleteRecord('', '_tasques', id);
}

function getTasquesPendentsPerUsuari(userId, classe) {
  try {
    var tasques   = getTasques();
    var cursUsuari = classe ? (String(classe).charAt(0) === '1' ? '1r' : '2n') : '';
    return tasques.filter(function(t) {
      if (t.estat === 'completada') return false;
      var dest = String(t.destinataris || '');
      return dest === 'tots' || dest === cursUsuari || dest === userId;
    });
  } catch(e) { return []; }
}

// ──────────────────────────────────────────────────────────────
// CORREU TASQUES
// Columnes _tasques_correus: id, tascaId, dest, assumpte, cos, dataHora, estat, ts
// ──────────────────────────────────────────────────────────────

function enviarCorreuTasca(tascaId, dest, assumpte, cos) {
  try {
    var usuaris     = getUsuaris();
    var professors  = usuaris.filter(function(u){ return u.rol === 'professor'; });
    var destinataris = [];

    if (dest === 'tots') {
      destinataris = professors;
    } else if (dest === '1r' || dest === '2n') {
      destinataris = professors.filter(function(u) {
        return (String(u.classe || '').charAt(0) === '1' ? '1r' : '2n') === dest;
      });
    } else {
      destinataris = professors.filter(function(u){ return String(u.id) === String(dest); });
    }

    var enviats = 0;
    destinataris.forEach(function(u) {
      if (!u.email) return;
      try {
        MailApp.sendEmail({ to: u.email, subject: assumpte || 'CoachIEB - Nova tasca', htmlBody: cos || '<p>Tens una nova tasca pendent.</p>' });
        enviats++;
      } catch(e) { Logger.log('Error correu a ' + u.email + ': ' + e); }
    });
    return { ok: true, enviats: enviats };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

function programarCorreuTasca(tascaId, dest, assumpte, cos, dataHora) {
  try {
    var rec = { id: 'tc_' + Date.now(), tascaId: tascaId, dest: dest, assumpte: assumpte, cos: cos, dataHora: dataHora, estat: 'pendent', ts: Date.now() };
    saveRecord('', '_tasques_correus', rec);
    ScriptApp.newTrigger('_executarCorreuProgramat').timeBased().at(new Date(dataHora)).create();
    return { ok: true };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

function _executarCorreuProgramat() {
  var correus = getData('', '_tasques_correus');
  var now     = new Date();
  correus.forEach(function(c) {
    if (c.estat !== 'pendent') return;
    if (new Date(c.dataHora) <= now) {
      enviarCorreuTasca(c.tascaId, c.dest, c.assumpte, c.cos);
      c.estat = 'enviat';
      saveRecord('', '_tasques_correus', c);
    }
  });
}

// ──────────────────────────────────────────────────────────────
// DASHBOARD
// ──────────────────────────────────────────────────────────────

function getDashboard(sheetsId, classe) {
  try {
    var alumnes  = getData(sheetsId, classe + '_alumnes');
    var estades  = getData(sheetsId, classe + '_estades');
    var portatils = getData(sheetsId, classe + '_portatils');
    var allNese  = getAllNese();
    var allCf    = getAllConflictes();

    var neseActius = allNese.filter(function(n){
      return n.classe === classe && (n.estat === 'intervenció' || n.estat === 'actiu');
    }).length;

    var conflictesOberts = allCf.filter(function(c){
      return c.classe === classe && c.estat !== 'tancat' && c.estat !== 'resolt';
    }).length;

    var estadesEnCurs = estades.filter(function(e){
      return e['HA COMENZAT PRACTIQUES?'] === true || e['HA COMENZAT PRACTIQUES?'] === 'TRUE' || e['HA COMENZAT PRACTIQUES?'] === 'Si';
    }).length;

    var today = new Date();
    var portatilsRetard = portatils.filter(function(p){
      if (!p.dataRetorn) return false;
      return new Date(p.dataRetorn) < today;
    }).length;

    return {
      alumnes:           alumnes.length,
      estadesEnCurs:     estadesEnCurs,
      neseActius:        neseActius,
      conflictesOberts:  conflictesOberts,
      portatilsAssignats: portatils.length,
      portatilsRetard:   portatilsRetard
    };
  } catch(e) {
    Logger.log('getDashboard error: ' + e);
    return { alumnes:0, estadesEnCurs:0, neseActius:0, conflictesOberts:0, portatilsAssignats:0, portatilsRetard:0 };
  }
}

// ──────────────────────────────────────────────────────────────
// TAULER GLOBAL
// ──────────────────────────────────────────────────────────────

function getTaulerGlobal() {
  try {
    var usuaris  = getUsuaris();
    var allNese  = getAllNese();
    var allCf    = getAllConflictes();
    var result   = [];

    usuaris.filter(function(u){ return u.rol === 'professor'; }).forEach(function(prof) {
      if (!prof.sheetsId || !prof.classe) return;
      var alumnes = [];
      try { alumnes = getData(prof.sheetsId, prof.classe + '_alumnes'); } catch(e){}

      result.push({
        dept:             prof.depts || '',
        classe:           prof.classe,
        professorNom:     prof.nom || '',
        professorEmail:   prof.email || '',
        sheetsId:         prof.sheetsId,
        numAlumnes:       alumnes.length,
        neseActius:       allNese.filter(function(n){ return n.classe===prof.classe && (n.estat==='intervenció'||n.estat==='actiu'); }).length,
        conflictesOberts: allCf.filter(function(c){ return c.classe===prof.classe && c.estat!=='tancat'; }).length
      });
    });
    return result;
  } catch(e) { return []; }
}

// ──────────────────────────────────────────────────────────────
// SEED ADMIN (per inicialitzar fulls buits)
// ──────────────────────────────────────────────────────────────

function seedAdmin() {
  var ss = _adminSS();

  // _PAT_
  var patSheet = ss.getSheetByName('_PAT_') || ss.insertSheet('_PAT_');
  if (patSheet.getLastRow() === 0) {
    patSheet.appendRow(['id','PAT_1r','PAT_2n']);
    patSheet.appendRow(['urls','','']);
  }

  // _tasques
  var tqSheet = ss.getSheetByName('_tasques') || ss.insertSheet('_tasques');
  if (tqSheet.getLastRow() === 0) {
    tqSheet.appendRow(['id','titol','desc','data','destinataris','estat','ts']);
  }

  // _tasques_correus
  var tcSheet = ss.getSheetByName('_tasques_correus') || ss.insertSheet('_tasques_correus');
  if (tcSheet.getLastRow() === 0) {
    tcSheet.appendRow(['id','tascaId','dest','assumpte','cos','dataHora','estat','ts']);
  }

  // _nese
  var neseSheet = ss.getSheetByName('_nese') || ss.insertSheet('_nese');
  if (neseSheet.getLastRow() === 0) {
    neseSheet.appendRow(['id','alumneId','nomAlumne','dept','classe','tipus','data','desc','mesures','adaptacions','estat','eap','responsableExtern','notes','ts']);
  }

  // _conflictes
  var cfSheet = ss.getSheetByName('_conflictes') || ss.insertSheet('_conflictes');
  if (cfSheet.getLastRow() === 0) {
    cfSheet.appendRow(['id','titol','data','tipus','parts','desc','estat','dept','classe','responsableExtern','ts']);
  }

  // _conflictePassos
  var cpSheet = ss.getSheetByName('_conflictePassos') || ss.insertSheet('_conflictePassos');
  if (cpSheet.getLastRow() === 0) {
    cpSheet.appendRow(['id','conflicteId','data','descripcio','responsable','estat','ts']);
  }

  Logger.log('seedAdmin OK');
  return { ok: true };
}
