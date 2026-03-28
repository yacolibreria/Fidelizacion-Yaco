// ============================================================
//  YACO - Google Apps Script Backend
//  Pega este codigo completo en tu proyecto de Apps Script
// ============================================================

// REEMPLAZA con el ID de tu Google Sheet (lo encontras en la URL)
const SHEET_ID = "TU_ID_DE_GOOGLE_SHEET_AQUI";

// Contrasena del administrador
const ADMIN_PASS = "yaco2024admin";

// ------------------------------------------------------------
// HOJA DE CALCULO
// ------------------------------------------------------------
function getSheet(nombre) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(nombre);
  if (!sheet) {
    sheet = ss.insertSheet(nombre);
  }
  return sheet;
}

// ------------------------------------------------------------
// INICIALIZAR CABECERAS
// ------------------------------------------------------------
function inicializarHojas() {
  var clientes = getSheet("Clientes");
  if (clientes.getLastRow() === 0) {
    clientes.appendRow([
      "ID", "Nombre", "Telefono", "Email",
      "Puntos", "Canjes", "Nivel", "Codigo",
      "Password", "Fecha Registro"
    ]);
    clientes.getRange(1,1,1,10).setFontWeight("bold").setBackground("#1A5CB8").setFontColor("#ffffff");
  }

  var historial = getSheet("Historial");
  if (historial.getLastRow() === 0) {
    historial.appendRow(["ID Cliente","Telefono","Descripcion","Puntos","Fecha"]);
    historial.getRange(1,1,1,5).setFontWeight("bold").setBackground("#1A5CB8").setFontColor("#ffffff");
  }

  var referidos = getSheet("Referidos");
  if (referidos.getLastRow() === 0) {
    referidos.appendRow(["Quien Refirio","Tel Referidor","Nuevo Cliente","Tel Nuevo","Puntos Bonus","Fecha"]);
    referidos.getRange(1,1,1,6).setFontWeight("bold").setBackground("#1A5CB8").setFontColor("#ffffff");
  }
}

// ------------------------------------------------------------
// RESPUESTA JSON
// ------------------------------------------------------------
function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------
// ROUTER PRINCIPAL
// ------------------------------------------------------------
function doGet(e) {
  inicializarHojas();
  var action = e.parameter.action || "";

  try {
    if (action === "login")             return jsonResponse(login(e.parameter));
    if (action === "registro")          return jsonResponse(registro(e.parameter));
    if (action === "adminLogin")        return jsonResponse(adminLogin(e.parameter));
    if (action === "listarClientes")    return jsonResponse(listarClientes(e.parameter));
    if (action === "agregarPuntos")     return jsonResponse(agregarPuntos(e.parameter));
    if (action === "canjear")           return jsonResponse(canjearPremio(e.parameter));
    if (action === "agregarCliente")    return jsonResponse(agregarClienteAdmin(e.parameter));
    if (action === "registrarReferido") return jsonResponse(registrarReferido(e.parameter));
    return jsonResponse({ ok: false, error: "Accion no reconocida" });
  } catch(err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// ------------------------------------------------------------
// FUNCIONES DE APOYO
// ------------------------------------------------------------
function hashSimple(str) {
  var hash = 0;
  for (var i = 0; i < str.length; i++) {
    hash = ((hash << 5) - hash) + str.charCodeAt(i);
    hash = hash | 0;
  }
  return "h" + Math.abs(hash).toString(36);
}

function generarCodigo(tel) {
  return "YACO-" + tel.replace(/\D/g,"").slice(-4).toUpperCase();
}

function getTier(pts) {
  if (pts >= 400) return "Platino";
  if (pts >= 200) return "Oro";
  if (pts >= 100) return "Plata";
  return "Bronce";
}

function getMultiplicador(tier) {
  if (tier === "Platino") return 1.5;
  if (tier === "Oro")     return 1.25;
  return 1;
}

function getRefBonus(tier) {
  if (tier === "Platino") return 20;
  if (tier === "Oro")     return 15;
  return 10;
}

function buscarClientePorTel(tel) {
  var sheet = getSheet("Clientes");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim() === tel.trim()) {
      return { row: i + 1, data: data[i] };
    }
  }
  return null;
}

function getHistorialCliente(tel) {
  var sheet = getSheet("Historial");
  var data = sheet.getDataRange().getValues();
  var hist = [];
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][1]).trim() === tel.trim()) {
      hist.push({ desc: data[i][2], pts: data[i][3], fecha: data[i][4] });
      if (hist.length >= 15) break;
    }
  }
  return hist;
}

// ------------------------------------------------------------
// LOGIN CLIENTE
// ------------------------------------------------------------
function login(p) {
  var tel  = (p.tel  || "").trim();
  var pass = (p.pass || "").trim();
  if (!tel || !pass) return { ok: false, error: "Faltan datos" };

  var found = buscarClientePorTel(tel);
  if (!found) return { ok: false, error: "Telefono no registrado. Crea tu cuenta primero." };

  var stored = String(found.data[8]);
  if (stored !== hashSimple(pass)) return { ok: false, error: "Contrasena incorrecta." };

  var historial = getHistorialCliente(tel);

  return {
    ok: true,
    cliente: {
      id:        found.data[0],
      nombre:    found.data[1],
      tel:       found.data[2],
      email:     found.data[3],
      puntos:    found.data[4],
      canjes:    found.data[5],
      nivel:     found.data[6],
      codigo:    found.data[7],
      historial: historial
    }
  };
}

// ------------------------------------------------------------
// REGISTRO CLIENTE
// ------------------------------------------------------------
function registro(p) {
  var nombre = (p.nombre || "").trim();
  var tel    = (p.tel    || "").trim();
  var email  = (p.email  || "").trim();
  var pass   = (p.pass   || "").trim();

  if (!nombre || !tel || !pass) return { ok: false, error: "Faltan datos obligatorios." };
  if (pass.length < 6)          return { ok: false, error: "La contrasena debe tener al menos 6 caracteres." };
  if (buscarClientePorTel(tel)) return { ok: false, error: "Ese telefono ya tiene una cuenta." };

  var sheet  = getSheet("Clientes");
  var id     = "C" + Date.now();
  var codigo = generarCodigo(tel);
  var hashed = hashSimple(pass);
  var fecha  = new Date().toLocaleDateString("es-AR");

  sheet.appendRow([id, nombre, tel, email, 5, 0, "Bronce", codigo, hashed, fecha]);

  getSheet("Historial").appendRow([id, tel, "Bienvenida a Yaco - bonus inicial", 5, fecha]);

  return { ok: true };
}

// ------------------------------------------------------------
// LOGIN ADMIN
// ------------------------------------------------------------
function adminLogin(p) {
  if ((p.pass || "") === ADMIN_PASS) return { ok: true };
  return { ok: false, error: "Contrasena incorrecta." };
}

// ------------------------------------------------------------
// LISTAR CLIENTES (admin)
// ------------------------------------------------------------
function listarClientes(p) {
  if ((p.adminPass || "") !== ADMIN_PASS) return { ok: false, error: "No autorizado." };

  var sheet = getSheet("Clientes");
  var data  = sheet.getDataRange().getValues();
  var clientes = [];

  for (var i = 1; i < data.length; i++) {
    clientes.push({
      id:     data[i][0],
      nombre: data[i][1],
      tel:    data[i][2],
      email:  data[i][3],
      puntos: data[i][4],
      canjes: data[i][5],
      nivel:  data[i][6],
      codigo: data[i][7],
      fecha:  data[i][9]
    });
  }

  return { ok: true, clientes: clientes };
}

// ------------------------------------------------------------
// AGREGAR PUNTOS (admin)
// ------------------------------------------------------------
function agregarPuntos(p) {
  if ((p.adminPass || "") !== ADMIN_PASS) return { ok: false, error: "No autorizado." };

  var tel   = (p.tel || "").trim();
  var monto = parseInt(p.monto) || 0;
  if (!tel || monto <= 0) return { ok: false, error: "Datos invalidos." };

  var found = buscarClientePorTel(tel);
  if (!found) return { ok: false, error: "Cliente no encontrado." };

  var sheet    = getSheet("Clientes");
  var tier     = String(found.data[6]);
  var mult     = getMultiplicador(tier);
  var ptsBase  = Math.floor(monto / 10);
  var pts      = Math.round(ptsBase * mult);
  var nuevosPuntos = parseInt(found.data[4]) + pts;
  var nuevoNivel   = getTier(nuevosPuntos);

  sheet.getRange(found.row, 5).setValue(nuevosPuntos);
  sheet.getRange(found.row, 7).setValue(nuevoNivel);

  var fecha = new Date().toLocaleDateString("es-AR");
  var desc  = "Compra $" + monto + (mult > 1 ? " (x" + mult + " nivel " + tier + ")" : "");
  getSheet("Historial").appendRow([found.data[0], tel, desc, pts, fecha]);

  return { ok: true, ptsAgregados: pts, totalPuntos: nuevosPuntos, nivelActual: nuevoNivel };
}

// ------------------------------------------------------------
// CANJEAR PREMIO (admin)
// ------------------------------------------------------------
function canjearPremio(p) {
  if ((p.adminPass || "") !== ADMIN_PASS) return { ok: false, error: "No autorizado." };

  var tel    = (p.tel    || "").trim();
  var pts    = parseInt(p.pts) || 0;
  var premio = (p.premio || "Premio").trim();
  if (!tel || pts <= 0) return { ok: false, error: "Datos invalidos." };

  var found = buscarClientePorTel(tel);
  if (!found) return { ok: false, error: "Cliente no encontrado." };

  var actuales = parseInt(found.data[4]);
  if (actuales < pts) return { ok: false, error: "El cliente solo tiene " + actuales + " pts." };

  var sheet  = getSheet("Clientes");
  var nuevos = actuales - pts;
  var canjes = parseInt(found.data[5]) + 1;

  sheet.getRange(found.row, 5).setValue(nuevos);
  sheet.getRange(found.row, 6).setValue(canjes);
  sheet.getRange(found.row, 7).setValue(getTier(nuevos));

  var fecha = new Date().toLocaleDateString("es-AR");
  getSheet("Historial").appendRow([found.data[0], tel, "Canje: " + premio, -pts, fecha]);

  return { ok: true, ptsRestantes: nuevos };
}

// ------------------------------------------------------------
// AGREGAR CLIENTE (admin)
// ------------------------------------------------------------
function agregarClienteAdmin(p) {
  if ((p.adminPass || "") !== ADMIN_PASS) return { ok: false, error: "No autorizado." };

  var nombre = (p.nombre || "").trim();
  var tel    = (p.tel    || "").trim();
  var email  = (p.email  || "").trim();

  if (!nombre || !tel) return { ok: false, error: "Nombre y telefono son obligatorios." };
  if (buscarClientePorTel(tel)) return { ok: false, error: "Ya existe un cliente con ese telefono." };

  var sheet  = getSheet("Clientes");
  var id     = "C" + Date.now();
  var codigo = generarCodigo(tel);
  var fecha  = new Date().toLocaleDateString("es-AR");

  sheet.appendRow([id, nombre, tel, email, 0, 0, "Bronce", codigo, "", fecha]);

  return { ok: true, id: id, codigo: codigo };
}

// ------------------------------------------------------------
// REGISTRAR REFERIDO (admin)
// ------------------------------------------------------------
function registrarReferido(p) {
  if ((p.adminPass || "") !== ADMIN_PASS) return { ok: false, error: "No autorizado." };

  var telQuien = (p.telQuien || "").trim();
  var telNuevo = (p.telNuevo || "").trim();
  if (!telQuien || !telNuevo || telQuien === telNuevo) return { ok: false, error: "Datos invalidos." };

  var referidor = buscarClientePorTel(telQuien);
  var nuevo     = buscarClientePorTel(telNuevo);
  if (!referidor) return { ok: false, error: "Referidor no encontrado." };
  if (!nuevo)     return { ok: false, error: "Cliente nuevo no encontrado." };

  var sheet    = getSheet("Clientes");
  var tierRef  = String(referidor.data[6]);
  var bonusRef = getRefBonus(tierRef);
  var ptsRef   = parseInt(referidor.data[4]) + bonusRef;
  var ptsNuevo = parseInt(nuevo.data[4]) + 10;

  sheet.getRange(referidor.row, 5).setValue(ptsRef);
  sheet.getRange(referidor.row, 7).setValue(getTier(ptsRef));
  sheet.getRange(nuevo.row, 5).setValue(ptsNuevo);
  sheet.getRange(nuevo.row, 7).setValue(getTier(ptsNuevo));

  var fecha = new Date().toLocaleDateString("es-AR");
  var hist  = getSheet("Historial");
  hist.appendRow([referidor.data[0], telQuien, "Referido: " + nuevo.data[1],      bonusRef, fecha]);
  hist.appendRow([nuevo.data[0],     telNuevo, "Referido por: " + referidor.data[1], 10,    fecha]);

  getSheet("Referidos").appendRow([
    referidor.data[1], telQuien, nuevo.data[1], telNuevo, bonusRef, fecha
  ]);

  return { ok: true, bonusReferidor: bonusRef };
}
