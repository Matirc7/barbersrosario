// BARBERÍA v3 — backend en Google Apps Script.
// Pegar en: tu Google Sheet → Extensiones → Apps Script. Ejecutar setup() una vez.
// Cada barbero se identifica por su NOMBRE (no repetir nombres).

const TZ = "America/Argentina/Buenos_Aires";
const DIAS = ["dom", "lun", "mar", "mie", "jue", "vie", "sab"];

const HOJAS = {
  config: [
    ["clave", "valor"],
    ["nombre_barberia", "Barbería Demo"],
    ["whatsapp", "5493410000000"],
    ["direccion_barberia", "CAMBIAR: calle y número de la barbería"],
    ["ciudad", "Rosario, Santa Fe, Argentina"],
    ["precio_km", "400"], ["km_incluidos", "1"], ["minimo_domicilio", "2500"],
    ["ida_y_vuelta", "si"], ["radio_max_km", "15"],
    ["email_barberia", ""],        // recibe copia del aviso de cada turno
    ["sena", "0"],                  // monto de seña (0 = sin seña)
    ["mp_link", ""],                // link de pago de Mercado Pago
    ["cancelar_hs", "3"],           // horas mínimas antes para cancelar/reprogramar
    ["fidelidad_cada", "5"],        // cada N cortes, el siguiente es gratis (0 = sin fidelidad)
    ["instagram", ""], ["maps_link", ""]
  ],
  servicios: [
    ["nombre", "minutos", "precio"],
    ["Corte clásico", 30, 8000], ["Corte + barba", 60, 11000], ["Barba", 30, 5000],
    ["Corte niño", 30, 6500], ["Platinado", 90, 25000]
  ],
  // numero = camiseta (opcional). email = recibe aviso. foto/trabajo1..6 = links (Drive o https). carpeta = carpeta de Drive (opcional).
  barberos: [
    ["nombre", "numero", "especialidad", "bio", "domicilio", "email", "foto", "trabajo1", "trabajo2", "trabajo3", "trabajo4", "trabajo5", "trabajo6", "carpeta"],
    ["Nico", "10", "Degradé y fade", "Más de 8 años cortando. Especialista en fades prolijos.", "si", "", "", "", "", "", "", "", "", ""],
    ["Facu", "5", "Barba y navaja", "Barbero clásico: toalla caliente y navaja.", "no", "", "", "", "", "", "", "", "", ""],
    ["Lucho", "9", "Estilos modernos", "Cortes de tendencia y color.", "si", "", "", "", "", "", "", "", "", ""]
  ],
  horarios: [
    ["barbero", "dia", "desde", "hasta"],
    ["Nico", "lun", "10:00", "19:00"], ["Nico", "mar", "10:00", "19:00"], ["Nico", "mie", "10:00", "19:00"],
    ["Nico", "jue", "10:00", "19:00"], ["Nico", "vie", "10:00", "20:00"], ["Nico", "sab", "09:00", "15:00"],
    ["Facu", "mar", "12:00", "20:00"], ["Facu", "mie", "12:00", "20:00"], ["Facu", "jue", "12:00", "20:00"],
    ["Facu", "vie", "12:00", "20:00"], ["Facu", "sab", "09:00", "17:00"],
    ["Lucho", "lun", "14:00", "21:00"], ["Lucho", "mar", "14:00", "21:00"], ["Lucho", "jue", "14:00", "21:00"],
    ["Lucho", "vie", "14:00", "21:00"], ["Lucho", "sab", "10:00", "18:00"]
  ],
  bloqueos: [
    ["barbero", "desde", "hasta", "motivo"],
    ["todos", "2026-12-25", "2026-12-25", "Navidad"]
  ],
  promos: [
    ["dia", "descuento", "texto"],
    ["mar", "20", "Martes: 20% de descuento en todos los cortes"]
  ],
  ocupados: [
    ["barbero", "fecha", "hora", "minutos", "cliente", "telefono", "servicio", "domicilio", "direccion", "km", "precio", "codigo", "estado", "pago"]
  ]
};

const LEEME = [
  ["CÓMO USAR ESTE SHEET (no cambies los títulos de las columnas)"],
  [""],
  ["AGENDA: lo primero que hay que mirar. Muestra los turnos del día, ordenados por hora. Escribí otra fecha en la celda B2 para ver otro día."],
  ["barberos: un barbero por fila, con nombre único. email = recibe un aviso por cada turno. foto y trabajo1..6 = links de Drive o de internet."],
  ["servicios: nombre, duración en minutos y precio."],
  ["horarios: una fila por barbero y día."],
  ["bloqueos: vacaciones y feriados. barbero = todos o un nombre. desde/hasta con formato AAAA-MM-DD."],
  ["promos: día y descuento en %. Se aplica solo al precio del servicio."],
  ["ocupados: acá caen las reservas solas. Solo se editan estado (escribí cancelado para liberar un turno) y pago (pendiente / pagada)."],
  ["config: datos de la barbería, precios por km, seña, Mercado Pago, Instagram. Solo lo edita el dueño."],
  [""],
  ["PROTECCIONES: los títulos de las columnas, config y ocupados solo los edita el dueño. En el resto, Google avisa antes de cambiar algo."],
  ["Si algo se borra por error: Ctrl+Z, o Archivo → Historial de versiones. Además se hace un respaldo automático todos los días (se guardan 14)."],
  ["Menú Barbería: Recordatorios de mañana · Ordenar y proteger el Sheet · Hacer respaldo ahora."],
  ["Fechas y horas escribilas siempre como texto, por ejemplo 2026-12-25 y 10:30."]
];

// Ejecutar UNA vez: crea las pestañas con datos de ejemplo y pide los permisos.
function setup() {
  const ss = SpreadsheetApp.getActive();
  for (const n in HOJAS) {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.clear();
    s.getRange("A:Z").setNumberFormat("@");
    const d = HOJAS[n];
    s.getRange(1, 1, d.length, d[0].length).setValues(d.map(r => r.map(String)));
    s.setFrozenRows(1);
  }
  const l = ss.getSheetByName("LEEME") || ss.insertSheet("LEEME", 0);
  l.clear(); l.setColumnWidth(1, 900);
  l.getRange(1, 1, LEEME.length, 1).setValues(LEEME).setWrap(true);
  l.getRange("A1").setFontWeight("bold");
  DriveApp.getRootFolder(); Maps.newGeocoder(); MailApp.getRemainingDailyQuota(); // pide permisos
  ordenar();
  crearTrigger();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Barbería")
    .addItem("Recordatorios de mañana", "recordatorios")
    .addItem("Ordenar y proteger el Sheet", "ordenar")
    .addItem("Hacer respaldo ahora", "backup").addToUi();
}

// Arma la hoja "recordatorios" con un link de WhatsApp listo para cada cliente de mañana.
function recordatorios() {
  const ss = SpreadsheetApp.getActive();
  const mañana = Utilities.formatDate(new Date(Date.now() + 864e5), TZ, "yyyy-MM-dd");
  const s = ss.getSheetByName("recordatorios") || ss.insertSheet("recordatorios");
  s.clear();
  s.appendRow(["hora", "barbero", "cliente", "servicio", "whatsapp"]);
  leer("ocupados").filter(o => o.fecha == mañana && o.estado != "cancelado")
    .sort((a, b) => a.hora < b.hora ? -1 : 1).forEach(o => {
      let t = dig(o.telefono); if (t.length == 10) t = "549" + t;
      const msg = "Hola " + o.cliente + "! Te recordamos tu turno de mañana a las " + o.hora + " con " + o.barbero + " (" + o.servicio + "). Si no podés venir, avisanos.";
      s.appendRow([o.hora, o.barbero, o.cliente, o.servicio, '=HYPERLINK("https://wa.me/' + t + '?text=' + encodeURIComponent(msg) + '","Enviar WhatsApp")']);
    });
}

function leer(n) {
  const v = SpreadsheetApp.getActive().getSheetByName(n).getDataRange().getDisplayValues();
  const h = v.shift().map(x => x.toLowerCase());
  return v.filter(r => r[0] !== "").map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}
const config = () => Object.fromEntries(leer("config").map(r => [r.clave, r.valor]));
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const m = s => { const p = String(s).split(":"); return +p[0] * 60 + +p[1]; };
const dig = s => String(s || "").replace(/\D/g, "");
const hoy = () => Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
const cuando = o => new Date(o.fecha + "T" + o.hora + ":00-03:00").getTime();
const puede = (o, c) => cuando(o) - Date.now() >= +c.cancelar_hs * 36e5;
const bloq = (b, f) => leer("bloqueos").some(x => (x.barbero == "todos" || x.barbero == b) && x.desde <= f && f <= x.hasta);
const activos = () => leer("ocupados").filter(o => o.estado != "cancelado");

// Links de Drive → imagen visible. Carpeta de Drive → lista de fotos.
function img(u) {
  u = String(u || "").trim();
  const i = u.match(/\/d\/([\w-]+)|[?&]id=([\w-]+)/);
  return i && /drive\.google/.test(u) ? "https://drive.google.com/thumbnail?id=" + (i[1] || i[2]) + "&sz=w900" : u;
}
function trabajos(b) {
  const o = [];
  for (let i = 1; i <= 6; i++) { const u = img(b["trabajo" + i]); if (u) o.push(u); }
  return o.concat(fotos(b.carpeta)).slice(0, 12);
}
function fotos(c) {
  const i = String(c || "").match(/folders\/([\w-]+)|[?&]id=([\w-]+)/);
  if (!i) return [];
  try {
    const it = DriveApp.getFolderById(i[1] || i[2]).getFiles(), o = [];
    while (it.hasNext() && o.length < 12) {
      const f = it.next();
      if (f.getMimeType().indexOf("image/") == 0) o.push("https://drive.google.com/thumbnail?id=" + f.getId() + "&sz=w900");
    }
    return o;
  } catch (e) { return []; }
}

function distancia(dir, c) {
  try {
    const r = Maps.newDirectionFinder()
      .setOrigin(c.direccion_barberia + ", " + c.ciudad)
      .setDestination(String(dir).slice(0, 150) + ", " + c.ciudad)
      .setMode(Maps.DirectionFinder.Mode.DRIVING).getDirections();
    return r.routes && r.routes.length ? r.routes[0].legs[0].distance.value / 1000 : null;
  } catch (e) { return null; }
}
const costo = (km, c) => Math.max(+c.minimo_domicilio,
  Math.round(Math.max(0, km * (c.ida_y_vuelta == "si" ? 2 : 1) - +c.km_incluidos) * +c.precio_km / 100) * 100);

// Cortes ya hechos (turnos pasados, no cancelados) de un teléfono.
const cortes = tel => activos().filter(o => dig(o.telefono) == dig(tel) && o.fecha < hoy()).length;

function precioBase(sv, dia, tel, c) {
  const n = +c.fidelidad_cada;
  if (n > 0 && (cortes(tel) + 1) % n == 0) return 0;
  const p = leer("promos").find(x => x.dia == dia);
  return p ? Math.round(+sv.precio * (1 - +p.descuento / 100) / 50) * 50 : +sv.precio;
}

function avisar(asunto, cuerpo, bb, c) {
  try {
    const to = [bb && bb.email, c.email_barberia].filter(Boolean).join(",");
    if (to) MailApp.sendEmail(to, asunto, cuerpo);
  } catch (e) {}
}

function doGet(e) {
  const c = config(), p = (e && e.parameter) || {};
  if (p.dir) {
    const km = distancia(p.dir, c);
    if (km == null) return json({ error: "direccion" });
    if (km > +c.radio_max_km) return json({ error: "lejos" });
    return json({ ok: true, km: km, fee: costo(km, c) });
  }
  if (p.tel) return json({ n: cortes(p.tel) });
  const bar = leer("barberos").map(b => ({ nombre: b.nombre, numero: b.numero, especialidad: b.especialidad, bio: b.bio,
    domicilio: b.domicilio, foto: img(b.foto), trabajos: trabajos(b) }));
  const oc = activos().map(o => ({ barbero: o.barbero, fecha: o.fecha, hora: o.hora, minutos: o.minutos }));
  ["direccion_barberia", "email_barberia"].forEach(k => delete c[k]);
  return json({ config: c, servicios: leer("servicios"), barberos: bar, horarios: leer("horarios"),
    ocupados: oc, bloqueos: leer("bloqueos"), promos: leer("promos") });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = JSON.parse(e.postData.contents), c = config();
    return json(r.accion == "ver" || r.accion == "cancelar" ? gestionar(r, c) : reservar(r, c));
  } catch (x) {
    return json({ ok: false, error: "error" });
  } finally {
    lock.releaseLock();
  }
}

function buscar(cod) {
  const s = SpreadsheetApp.getActive().getSheetByName("ocupados"), v = s.getDataRange().getDisplayValues();
  const h = v[0].map(x => x.toLowerCase()), ic = h.indexOf("codigo"), ie = h.indexOf("estado");
  const k = String(cod || "").trim().toUpperCase();
  for (let i = 1; i < v.length; i++)
    if (k && v[i][ic] == k && v[i][ie] != "cancelado")
      return { s: s, row: i + 1, ie: ie + 1, o: Object.fromEntries(h.map((n, j) => [n, v[i][j]])) };
  return null;
}

function gestionar(r, c) {
  const f = buscar(r.codigo);
  if (!f) return { ok: false, error: "codigo" };
  const o = f.o;
  if (r.accion == "ver") return { ok: true, turno: { servicio: o.servicio, barbero: o.barbero, fecha: o.fecha, hora: o.hora,
    domicilio: o.domicilio, direccion: o.direccion, precio: o.precio, cliente: o.cliente, telefono: o.telefono } };
  if (!puede(o, c)) return { ok: false, error: "tarde" };
  f.s.getRange(f.row, f.ie).setValue("cancelado");
  const bb = leer("barberos").find(b => b.nombre == o.barbero);
  avisar("Turno cancelado: " + o.cliente, o.cliente + " canceló su turno de " + o.servicio + " (" + o.fecha + " " + o.hora + " con " + o.barbero + ").", bb, c);
  return { ok: true };
}

function reservar(r, c) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(r.fecha) || !/^\d{2}:\d{2}$/.test(r.hora) || dig(r.telefono).length < 8 || !String(r.cliente || "").trim())
    return { ok: false, error: "datos" };
  const sv = leer("servicios").find(x => x.nombre == r.servicio), bb = leer("barberos").find(b => b.nombre == r.barbero);
  if (!sv || !bb) return { ok: false, error: "datos" };
  const ini = m(r.hora), fin = ini + +sv.minutos, dia = DIAS[new Date(r.fecha + "T12:00:00Z").getUTCDay()];
  if (cuando(r) < Date.now()) return { ok: false, error: "datos" };
  if (!leer("horarios").some(h => h.barbero == r.barbero && h.dia == dia && m(h.desde) <= ini && fin <= m(h.hasta)) || bloq(r.barbero, r.fecha))
    return { ok: false, error: "ocupado" };
  let viejo = null;
  if (r.reprogramar) {
    viejo = buscar(r.reprogramar);
    if (!viejo || dig(viejo.o.telefono) != dig(r.telefono) || !puede(viejo.o, c)) return { ok: false, error: "datos" };
  }
  let km = "", tr = 0;
  if (r.domicilio == "si") {
    if (bb.domicilio != "si") return { ok: false, error: "datos" };
    const d = distancia(r.direccion, c);
    if (d == null || d > +c.radio_max_km) return { ok: false, error: "lejos" };
    km = d.toFixed(1); tr = costo(d, c);
  }
  const ex = r.reprogramar ? String(r.reprogramar).trim().toUpperCase() : "-";
  if (activos().some(o => o.codigo != ex && o.barbero == r.barbero && o.fecha == r.fecha && ini < m(o.hora) + +o.minutos && m(o.hora) < fin))
    return { ok: false, error: "ocupado" };
  const precio = precioBase(sv, dia, r.telefono, c) + tr;
  const codigo = Utilities.getUuid().replace(/-/g, "").slice(0, 6).toUpperCase();
  const fila = [r.barbero, r.fecha, r.hora, sv.minutos, r.cliente, r.telefono, sv.nombre, r.domicilio == "si" ? "si" : "no",
    r.domicilio == "si" ? r.direccion : "", km, precio, codigo, "", +c.sena > 0 ? "pendiente" : "-"];
  SpreadsheetApp.getActive().getSheetByName("ocupados").appendRow(fila.map(x => String(x).slice(0, 200)));
  if (viejo) viejo.s.getRange(viejo.row, viejo.ie).setValue("cancelado");
  avisar("Nuevo turno: " + r.cliente + " " + r.fecha + " " + r.hora,
    r.cliente + " (" + r.telefono + ") reservó " + sv.nombre + " con " + r.barbero + " el " + r.fecha + " a las " + r.hora +
    (r.domicilio == "si" ? ". A DOMICILIO: " + r.direccion + " (" + km + " km)" : "") + ". Total: $" + precio + ". Código: " + codigo, bb, c);
  return { ok: true, precio: precio, codigo: codigo };
}

// ===== ASPECTO Y PROTECCIÓN (no borra datos; se puede ejecutar cuando quieras) =====
const ORDEN = ["AGENDA", "LEEME", "barberos", "servicios", "horarios", "bloqueos", "promos", "ocupados", "config"];
const COLOR = { AGENDA: "#f0b323", LEEME: "#f0b323", barberos: "#2e7d32", servicios: "#2e7d32", horarios: "#2e7d32",
  bloqueos: "#2e7d32", promos: "#2e7d32", ocupados: "#1565c0", config: "#c62828" };
const ANCHO = { bio: 340, valor: 380, clave: 190, texto: 320, motivo: 200, direccion: 220, cliente: 150, servicio: 150,
  nombre: 160, especialidad: 170, foto: 170, carpeta: 170, email: 200 };
const NOTAS = {
  nombre: "Nombre único. No repetir.", numero: "Número de camiseta (opcional).", domicilio: "si / no: ¿atiende a domicilio?",
  email: "Recibe un aviso por cada turno.", foto: "Link de la foto de perfil (Drive o internet).",
  trabajo1: "Link de una foto de trabajo (Drive o internet).", carpeta: "Link de una carpeta de Drive con fotos (opcional).",
  minutos: "Duración del servicio, en minutos.", dia: "lun mar mie jue vie sab dom", barbero: "Nombre del barbero, o todos.",
  desde: "Hora (10:00) o fecha (AAAA-MM-DD) según la pestaña.", descuento: "Porcentaje. Ej: 20",
  estado: "Escribí cancelado para liberar el turno.", pago: "pendiente / pagada", codigo: "Código del turno (no tocar)."
};

function ordenar() { agenda(); embellecer(); proteger(); }

function embellecer() {
  const ss = SpreadsheetApp.getActive();
  for (const n in HOJAS) {
    const s = ss.getSheetByName(n); if (!s) continue;
    const cols = HOJAS[n][0], nc = cols.length, filas = s.getMaxRows();
    s.getBandings().forEach(b => b.remove());
    s.getRange(1, 1, filas, nc).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
    s.getRange(2, 1, filas - 1, nc).setVerticalAlignment("middle").setWrap(true);
    s.getRange(1, 1, 1, nc).setBackground("#111111").setFontColor("#f0b323").setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle")
      .setNotes([cols.map(k => NOTAS[k] || (/^trabajo/.test(k) ? NOTAS.trabajo1 : ""))]);
    s.setRowHeight(1, 34); s.setFrozenRows(1);
    cols.forEach((k, i) => s.setColumnWidth(i + 1, /^trabajo/.test(k) ? 170 : (ANCHO[k] || 110)));
    s.setTabColor(COLOR[n]);
  }
  const lista = (n, col, vals, estricto) => {
    const s = ss.getSheetByName(n), i = HOJAS[n][0].indexOf(col) + 1;
    s.getRange(2, i, 998, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(!estricto).build());
  };
  const nombres = leer("barberos").map(b => b.nombre);
  lista("barberos", "domicilio", ["si", "no"], true);
  lista("horarios", "dia", DIAS, true); lista("promos", "dia", DIAS, true);
  lista("horarios", "barbero", nombres, false); lista("bloqueos", "barbero", ["todos"].concat(nombres), false);
  lista("ocupados", "estado", ["cancelado"], true); lista("ocupados", "pago", ["-", "pendiente", "pagada"], true);
  const so = ss.getSheetByName("ocupados"), R = c => SpreadsheetApp.newConditionalFormatRule();
  so.setConditionalFormatRules([
    R().whenFormulaSatisfied('=$M2="cancelado"').setFontColor("#999999").setStrikethrough(true).setRanges([so.getRange("A2:N1000")]).build(),
    R().whenTextEqualTo("pendiente").setBackground("#fde8c8").setRanges([so.getRange("N2:N1000")]).build(),
    R().whenTextEqualTo("pagada").setBackground("#d6efd8").setRanges([so.getRange("N2:N1000")]).build()
  ]);
  ORDEN.forEach((n, i) => { const s = ss.getSheetByName(n); if (s) { ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); } });
  ss.setActiveSheet(ss.getSheetByName("AGENDA"));
}

// Panel simple con los turnos de un día (hoy por defecto).
function agenda() {
  const ss = SpreadsheetApp.getActive(), s = ss.getSheetByName("AGENDA") || ss.insertSheet("AGENDA");
  s.clear(); s.setTabColor(COLOR.AGENDA);
  s.getRange("A1").setValue("Agenda del día").setFontSize(20).setFontWeight("bold");
  s.getRange("A2").setValue("Día:").setFontWeight("bold");
  s.getRange("B2").setFormula("=TODAY()").setNumberFormat("yyyy-mm-dd").setBackground("#fff3cd").setFontWeight("bold");
  s.getRange("C2").setValue("← hoy. Escribí otra fecha (AAAA-MM-DD) para ver otro día.").setFontColor("#888888");
  s.getRange("E2").setFormula('=IF(A5="Sin turnos para este día",0,COUNTA(A5:A))&" turnos"').setFontWeight("bold");
  s.getRange("A4:G4").setValues([["Hora", "Barbero", "Cliente", "Servicio", "Domicilio", "Precio", "Pago"]])
    .setBackground("#111111").setFontColor("#f0b323").setFontWeight("bold").setHorizontalAlignment("center");
  s.getRange("A5").setFormula('=IFERROR(SORT(FILTER({ocupados!C2:C,ocupados!A2:A,ocupados!E2:E,ocupados!G2:G,ocupados!H2:H,ocupados!K2:K,ocupados!N2:N},ocupados!B2:B=TEXT(B2,"yyyy-mm-dd"),ocupados!M2:M<>"cancelado"),1,TRUE),"Sin turnos para este día")');
  [90, 130, 170, 160, 100, 100, 110].forEach((w, i) => s.setColumnWidth(i + 1, w));
  s.getRange("A5:G300").setVerticalAlignment("middle");
  s.setFrozenRows(4); s.setHiddenGridlines(true);
}

// Protecciones: títulos, config y ocupados solo para el dueño; el resto con aviso de Google.
function proteger() {
  const ss = SpreadsheetApp.getActive(), me = Session.getEffectiveUser();
  ss.getSheets().forEach(s => [].concat(s.getProtections(SpreadsheetApp.ProtectionType.SHEET), s.getProtections(SpreadsheetApp.ProtectionType.RANGE))
    .forEach(p => { if (String(p.getDescription()).indexOf("Barbería:") == 0) p.remove(); }));
  const solo = p => {
    p.addEditor(me);
    p.removeEditors(p.getEditors().filter(u => u.getEmail() != me.getEmail()));
    if (p.canDomainEdit()) p.setDomainEdit(false);
  };
  for (const n in HOJAS) {
    const s = ss.getSheetByName(n); if (!s) continue;
    if (n == "config" || n == "ocupados") {
      const p = s.protect().setDescription("Barbería: " + n + " (solo dueño)"); solo(p);
      if (n == "ocupados") p.setUnprotectedRanges([s.getRange("M2:N1000")]);
    } else {
      s.protect().setWarningOnly(true).setDescription("Barbería: datos de " + n);
      solo(s.getRange(1, 1, 1, HOJAS[n][0].length).protect().setDescription("Barbería: títulos de " + n));
    }
  }
  [["LEEME", null], ["AGENDA", "A4:G300"]].forEach(([n, r]) => {
    const s = ss.getSheetByName(n); if (!s) return;
    (r ? s.getRange(r).protect() : s.protect()).setWarningOnly(true).setDescription("Barbería: " + n);
  });
}

// Respaldo diario (se guardan 14 días).
function crearTrigger() {
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() == "backup"))
    ScriptApp.newTrigger("backup").timeBased().everyDays(1).atHour(3).create();
}
function backup() {
  const ss = SpreadsheetApp.getActive(), pre = "Respaldo " + ss.getName().replace(/'/g, "\\'");
  DriveApp.getFileById(ss.getId()).makeCopy("Respaldo " + ss.getName() + " " + hoy());
  const it = DriveApp.searchFiles("title contains '" + pre + "' and trashed = false"), lim = Date.now() - 14 * 864e5;
  while (it.hasNext()) { const f = it.next(); if (f.getDateCreated().getTime() < lim) f.setTrashed(true); }
}
