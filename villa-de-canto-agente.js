const Anthropic = require("@anthropic-ai/sdk");
const { google } = require("googleapis");
const express = require("express");
const bodyParser = require("body-parser");
const sqlite3 = require("sqlite3").verbose();
const path = require("path");

const app = express();
app.use(bodyParser.json({ limit: "2mb", strict: false }));

const client = new Anthropic.Anthropic({ apiKey: process.env.CLAUDE_API_KEY });
const auth = new google.auth.OAuth2(
  process.env.GOOGLE_CLIENT_ID,
  process.env.GOOGLE_CLIENT_SECRET,
  "http://localhost:8080/callback"
);
if (process.env.GOOGLE_REFRESH_TOKEN) auth.setCredentials({ refresh_token: process.env.GOOGLE_REFRESH_TOKEN });
const calendar = google.calendar({ version: "v3", auth });
const CALENDAR_ID = process.env.CALENDAR_ID;
const sheets = google.sheets({ version: "v4", auth });
const SHEET_ID = process.env.SHEET_ID;

// CRM (villadecantocrm.netlify.app / Firestore): registra leads y cotizaciones en la coleccion "leads"
let crmDb = null;
try {
  if (process.env.FIREBASE_CRM_KEY) {
    const { initializeApp, cert } = require("firebase-admin/app");
    const { getFirestore } = require("firebase-admin/firestore");
    const crmKey = JSON.parse(process.env.FIREBASE_CRM_KEY);
    const crmApp = initializeApp({ credential: cert(crmKey) }, "crm");
    crmDb = getFirestore(crmApp);
  }
} catch (e) {
  console.error("CRM Firebase init:", e.message);
}

// Crea o actualiza (merge) el documento del lead en Firestore, mismo esquema que usa el CRM al capturar a mano
function crmLead(id, datos) {
  if (!crmDb) return Promise.resolve();
  return crmDb.collection("leads").doc(String(id)).set(datos, { merge: true }).catch(e => console.error("CRM lead:", e.message));
}

// Bitacora: agrega un renglon a la hoja "Reservas" de Google Sheets
async function bitacora(estado, d) {
  if (!SHEET_ID) return;
  try {
    const hoy = new Date().toLocaleString("es-MX", { timeZone: "America/Mexico_City" });
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID,
      range: "Reservas!A:K",
      valueInputOption: "USER_ENTERED",
      resource: { values: [[hoy, estado, d.nombre || "", d.telefono || "", d.llegada || "", d.salida || "", d.adultos ?? "", d.ninos ?? "", (d.motivo || "") + (d.paquetes ? ` · Paquetes: ${d.paquetes}` : ""), d.total ?? "", d.eventoId || ""]] },
    });
  } catch (e) {
    console.error("Bitacora:", e.message);
  }
}

// "22/09/2026" o "22-09-2026" -> "2026-09-22"
function aISO(fecha) {
  const [d, m, a] = String(fecha).trim().split(/[\/\-\.]/);
  return `${a}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
}

// Detecta fechas en casi cualquier formato: "15 al 17 de noviembre", "15-17 nov", "15/11 al 17/11",
// "15/11/2026-17/11/2026", "15noviembre 17noviembre", "30 de nov al 2 de dic"... -> { llegada, salida } en DD/MM/YYYY
function extraerFechas(texto) {
  const t = String(texto).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ");
  const MES = { ene: 1, feb: 2, mar: 3, abr: 4, may: 5, jun: 6, jul: 7, ago: 8, sep: 9, set: 9, oct: 10, nov: 11, dic: 12 };
  const M = "(ene|feb|mar|abr|may|jun|jul|ago|sep|set|oct|nov|dic)[a-z]*\\.?";
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  const anio = (d, m, a) => {
    if (a) return a < 100 ? 2000 + a : a;
    const y = hoy.getFullYear();
    return new Date(y, m - 1, d) < hoy ? y + 1 : y;
  };
  const fmt = (d, m, a) => `${String(d).padStart(2, "0")}/${String(m).padStart(2, "0")}/${a}`;
  const ok = (d, m) => d >= 1 && d <= 31 && m >= 1 && m <= 12;
  let f = [];
  // "15 al 17 de noviembre" / "15-17 nov"
  let r = t.match(new RegExp("(\\d{1,2})\\s*(?:al|a|y|-|–|hasta(?: el)?)\\s*(?:el )?(?:(?:lunes|martes|miercoles|jueves|viernes|sabado|domingo)\\s*)?(\\d{1,2})\\s*(?:de\\s*)?" + M + "(?:\\s*(?:de|del)?\\s*(\\d{4}))?"));
  if (r) {
    const m2 = MES[r[3]], d1 = +r[1], d2 = +r[2], a = r[4] ? +r[4] : null;
    const m1 = d2 < d1 ? (m2 === 1 ? 12 : m2 - 1) : m2;
    if (ok(d1, m1) && ok(d2, m2)) f = [[d1, m1, a], [d2, m2, a]];
  }
  if (f.length < 2) {
    f = [];
    const re = new RegExp("(\\d{1,2})\\s*(?:de\\s*)?" + M + "(?:\\s*(?:de|del)?\\s*(\\d{4}))?|(\\d{1,2})\\s*[\\/\\-\\.]\\s*(\\d{1,2})(?:\\s*[\\/\\-\\.]\\s*(\\d{2,4}))?", "g");
    for (const x of t.matchAll(re)) {
      if (x[1] && ok(+x[1], MES[x[2]])) f.push([+x[1], MES[x[2]], x[3] ? +x[3] : null]);
      else if (x[4] && ok(+x[4], +x[5])) f.push([+x[4], +x[5], x[6] ? +x[6] : null]);
      if (f.length === 2) break;
    }
  }
  if (f.length < 2) {
    const s = t.match(/(\d{1,2}) (\d{1,2})(?: (\d{4}))? (?:al|a|-|y|hasta) (\d{1,2}) (\d{1,2})(?: (\d{4}))?/);
    if (s && ok(+s[1], +s[2]) && ok(+s[4], +s[5])) f = [[+s[1], +s[2], s[3] ? +s[3] : null], [+s[4], +s[5], s[6] ? +s[6] : null]];
  }
  if (f.length < 2) {
    const W = "(?:lunes|martes|miercoles|jueves|viernes|sabado|domingo)";
    const q = t.match(new RegExp(M + "(?:\\s*(?:de|del)?\\s*(\\d{4}))?[\\s,.:]*(?:(?:el|del|" + W + ")[\\s,.:]*)*(\\d{1,2})(?!\\d)[\\s,.:]*(?:(?:al|a|y|hasta|-|el|del|" + W + ")[\\s,.:]*)*(\\d{1,2})(?!\\d)"));
    if (q && ok(+q[3], MES[q[1]]) && ok(+q[4], MES[q[1]]) && +q[4] > +q[3]) f = [[+q[3], MES[q[1]], q[2] ? +q[2] : null], [+q[4], MES[q[1]], q[2] ? +q[2] : null]];
  }
  if (f.length < 2) return null;
  const [a1, a2] = [f[0], f[1]];
  const y1 = anio(a1[0], a1[1], a1[2] || a2[2]);
  let y2 = a2[2] ? (a2[2] < 100 ? 2000 + a2[2] : a2[2]) : y1;
  if (new Date(y2, a2[1] - 1, a2[0]) <= new Date(y1, a1[1] - 1, a1[0])) y2 = y1 + 1;
  if (new Date(y2, a2[1] - 1, a2[0]) - new Date(y1, a1[1] - 1, a1[0]) > 30 * 86400000) return null;
  return { llegada: fmt(a1[0], a1[1], y1), salida: fmt(a2[0], a2[1], y2) };
}

// Solo cuentan como reserva los eventos de color mostaza (o los que creo el agente). Configurable en Railway: COLORES_RESERVA="5,8"
const COLORES_RESERVA = String(process.env.COLORES_RESERVA || "5,8").split(",").map(s => s.trim());
const esReserva = e => !!(e.extendedProperties?.private?.estado) || !e.colorId || COLORES_RESERVA.includes(String(e.colorId));

async function consultarUnaVez(llegada, salida) {
  const r = await calendar.events.list({
    calendarId: CALENDAR_ID,
    timeMin: `${aISO(llegada)}T13:00:00-06:00`,
    timeMax: `${aISO(salida)}T12:00:00-06:00`,
    singleEvents: true,
  });
  const todos = (r.data.items || []).filter(e => e.status !== "cancelled");
  // Mismo criterio que la imagen del calendario: el evento debe pisar alguna noche real (13:00 llegada - 12:00 salida)
  const ocupados = todos.filter(esReserva).filter(e => solapaEstancia(e, aISO(llegada), aISO(salida)));
  if (todos.length !== ocupados.length) console.log("Eventos ignorados (no son color de reserva):", todos.filter(e => !esReserva(e)).map(e => e.summary + " [color " + (e.colorId || "default") + "]").join(" | "));
  return { disponible: ocupados.length === 0, eventos: ocupados };
}

// Rango real de un evento. Los de "todo el dia" (Airbnb, bloqueos a mano) se leen como llegada 13:00 -> salida 12:00,
// asi un evento del 14 al 16 ocupa las noches 14 y 15, y no bloquea por error la noche del 13.
function rangoEvento(e) {
  if (e.start.date) return [Date.parse(`${e.start.date}T13:00:00-06:00`), Date.parse(`${e.end.date}T12:00:00-06:00`)];
  return [Date.parse(e.start.dateTime), Date.parse(e.end.dateTime)];
}
function solapaEstancia(e, llegadaISO, salidaISO) {
  const [s, f] = rangoEvento(e);
  return s < Date.parse(`${salidaISO}T12:00:00-06:00`) && f > Date.parse(`${llegadaISO}T13:00:00-06:00`);
}
const sigDia = iso => new Date(Date.parse(iso + "T12:00:00Z") + 86400000).toISOString().slice(0, 10);

// Dias festivos y puentes (Mexico): noches de alta demanda donde se piden minimo 2 noches. Editar aqui cada año.
const FESTIVOS = [
  { nombre: "puente de la Revolucion", noches: ["2026-11-13", "2026-11-14", "2026-11-15"] },
  { nombre: "Navidad", noches: ["2026-12-24", "2026-12-25", "2026-12-26"] },
  { nombre: "Año Nuevo", noches: ["2026-12-31", "2027-01-01", "2027-01-02"] },
  { nombre: "puente del Dia de la Constitucion", noches: ["2027-01-29", "2027-01-30", "2027-01-31"] },
  { nombre: "puente de Natalicio de Benito Juarez", noches: ["2027-03-12", "2027-03-13", "2027-03-14"] },
  { nombre: "Semana Santa", noches: ["2027-03-24", "2027-03-25", "2027-03-26", "2027-03-27"] },
  { nombre: "puente del 1 de mayo", noches: ["2027-04-30", "2027-05-01"] },
  { nombre: "fiestas patrias", noches: ["2027-09-15", "2027-09-16", "2027-09-17", "2027-09-18"] },
  { nombre: "puente de Dia de Muertos", noches: ["2027-10-29", "2027-10-30", "2027-10-31", "2027-11-01"] },
  { nombre: "puente de la Revolucion", noches: ["2027-11-12", "2027-11-13", "2027-11-14"] },
  { nombre: "Navidad", noches: ["2027-12-24", "2027-12-25"] },
  { nombre: "Año Nuevo", noches: ["2027-12-31", "2028-01-01"] },
];
// Si la estancia toca una noche festiva y es de menos de 2 noches, devuelve el nombre del festivo
function festivoConMinimo(llegada, salida) {
  const ll = aISO(llegada), sa = aISO(salida), noches = [];
  for (let d = ll; d < sa && noches.length < 60; d = sigDia(d)) noches.push(d);
  const f = FESTIVOS.find(x => x.noches.some(n => noches.includes(n)));
  return f && noches.length < 2 ? f.nombre : null;
}

// Doble verificacion: consulta el calendario 2 veces (con 1.5 s de pausa); si alguna dice ocupado, esta ocupado
async function consultarDisponibilidad(llegada, salida) {
  const v1 = await consultarUnaVez(llegada, salida);
  await new Promise(r => setTimeout(r, 1500));
  const v2 = await consultarUnaVez(llegada, salida);
  const disponible = v1.disponible && v2.disponible;
  console.log("Doble verificacion", llegada, "-", salida, "| 1:", v1.disponible ? "LIBRE" : "OCUPADO", "| 2:", v2.disponible ? "LIBRE" : "OCUPADO");
  return { disponible };
}

function leerReservaJSON(txt) {
  const m = String(txt).match(/RESERVA_JSON\s*:?\s*(?:```(?:json)?)?\s*(\{[\s\S]*?\})\s*(?:```)?/);
  if (!m) return null;
  let raw = m[1].replace(/:\s*\$?\s*(\d{1,3}(?:,\d{3})+)(\.\d+)?/g, (_, n, d) => ":" + n.replace(/,/g, "") + (d || ""));
  let datos;
  try { datos = JSON.parse(raw); } catch (e) { return { bloque: m[0], error: "JSON invalido: " + e.message }; }
  for (const k of ["llegada", "salida"]) datos[k] = String(datos[k] || "").trim().replace(/-/g, "/");
  const val = v => /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(v);
  if (!val(datos.llegada) || !val(datos.salida)) return { bloque: m[0], error: "Fechas invalidas: " + datos.llegada + " - " + datos.salida };
  // Si la fecha quedo en el pasado (ej. 03/01/2026 cuando el cliente quiso enero 2027), se pasa al año siguiente
  const hoy = new Date(Date.now() - MX).toISOString().slice(0, 10);
  if (aISO(datos.llegada) < hoy) {
    const mas1 = f => { const [d, mm, a] = f.split("/"); return `${d}/${mm}/${Number(a) + 1}`; };
    datos.llegada = mas1(datos.llegada);
    if (aISO(datos.salida) <= aISO(datos.llegada)) datos.salida = mas1(datos.salida);
    console.log("Año corregido en reserva:", datos.llegada, "-", datos.salida);
  }
  if (aISO(datos.salida) <= aISO(datos.llegada)) return { bloque: m[0], error: "La salida no es despues de la llegada" };
  return { bloque: m[0], datos };
}
async function crearEventoCalendar(datos) {
  if (Number(datos.adultos || 0) + Number(datos.ninos || 0) > 20) return { excedido: true };
  // Si ya existe un evento de ESTE mismo cliente en esas fechas, no se duplica ni se le dice "ocupado"
  const previo = await consultarUnaVez(datos.llegada, datos.salida);
  const propio = previo.eventos.find(e => String(e.extendedProperties?.private?.contacto || "") === String(datos.contacto || "") && datos.contacto);
  if (propio && previo.eventos.length === 1) return { ocupado: false, id: propio.id, existente: true };
  const { disponible } = await consultarDisponibilidad(datos.llegada, datos.salida);
  if (!disponible) return { ocupado: true };
  cacheCal.clear(); // la imagen del calendario se regenera con la nueva reserva
  const evento = await calendar.events.insert({
    calendarId: CALENDAR_ID,
    resource: {
      summary: `⏳ PENDIENTE - ${datos.nombre}`,
      colorId: "8",
      extendedProperties: { private: { contacto: String(datos.contacto || ""), telefono: String(datos.telefono || ""), estado: "pendiente" } },
      description: `Adultos: ${datos.adultos}\nNinos: ${datos.ninos || 0}\nMotivo: ${datos.motivo || "-"}\nPaquetes: ${datos.paquetes || "Ninguno"}\nTelefono: ${datos.telefono || "-"}`,
      start: { dateTime: `${aISO(datos.llegada)}T13:00:00`, timeZone: "America/Mexico_City" },
      end: { dateTime: `${aISO(datos.salida)}T12:00:00`, timeZone: "America/Mexico_City" },
    },
  });
  // Verificacion posterior: si otro evento se agendo al mismo tiempo, se borra este y se avisa ocupado
  const despues = await consultarUnaVez(datos.llegada, datos.salida);
  if (despues.eventos.some(e => e.id !== evento.data.id)) {
    await calendar.events.delete({ calendarId: CALENDAR_ID, eventId: evento.data.id });
    console.log("Choque de reservas detectado, evento revertido:", evento.data.id);
    return { ocupado: true };
  }
  return { ocupado: false, id: evento.data.id };
}

const ultimoAseguro = new Map();
async function asegurarApartado(id, telefono, motivo) {
  if (!id || Date.now() - (ultimoAseguro.get(id) || 0) < 10 * 60000) return;
  // Si el cliente dijo que NO le interesa, solo se aparta si avisa que ya pago
  if (!/pag[oó]/i.test(String(motivo)) && await dbGet("SELECT id FROM no_recordar WHERE id = ?", [String(id)])) return;
  ultimoAseguro.set(id, Date.now());
  try {
    const ev = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${id}`], timeMin: new Date().toISOString(), singleEvents: true });
    if ((ev.data.items || []).some(e => e.status !== "cancelled")) return;
    const hoy = new Date(Date.now() - MX).toISOString().slice(0, 10);
    let datos = null;
    const ult = await dbGet("SELECT datos FROM reservas_ult WHERE id = ?", [id]);
    if (ult) { const d = JSON.parse(ult.datos); if (aISO(d.llegada) >= hoy) datos = d; }
    if (!datos) {
      const cq = await dbGet("SELECT llegada, salida, total FROM cotizaciones WHERE id = ?", [id]);
      if (cq && aISO(cq.llegada) >= hoy) {
        const info = await infoContacto(id).catch(() => ({}));
        datos = { nombre: info.nombre || info.name || "Cliente " + id, llegada: cq.llegada, salida: cq.salida, adultos: "?", ninos: 0, motivo: "-", paquetes: "Revisar conversacion", total: cq.total || 0 };
      }
    }
    const tel = (telefono && !String(telefono).includes("{{")) ? telefono : id;
    // Si el admin lo agendo a mano (su ID o telefono aparece en un evento futuro), se marca el evento y no se avisa
    const tel10 = String(tel).replace(/\D/g, "").slice(-10);
    const futuros = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: new Date().toISOString(), singleEvents: true, maxResults: 250 });
    const manual = (futuros.data.items || []).find(e => { if (e.status === "cancelled") return false; const s = (e.summary || "") + " " + (e.description || ""); return s.includes(String(id)) || (tel10.length === 10 && s.replace(/\D/g, "").includes(tel10)); });
    if (manual) {
      const priv = { ...(manual.extendedProperties?.private || {}), contacto: String(id) };
      await calendar.events.patch({ calendarId: CALENDAR_ID, eventId: manual.id, requestBody: { extendedProperties: { private: priv } } }).catch(() => {});
      return;
    }
    if (!datos) {
      console.log("SIN APARTADO y sin cotizacion para", id, "-", motivo);
      // Un solo aviso por contacto cada 7 dias (persistente, sobrevive reinicios)
      await new Promise(ok => db.run("CREATE TABLE IF NOT EXISTS avisos_apartado (id TEXT PRIMARY KEY, t INTEGER)", [], () => ok()));
      const prev = await dbGet("SELECT t FROM avisos_apartado WHERE id = ?", [id]);
      if (prev && Date.now() - prev.t < 7 * 86400000) return;
      db.run("INSERT OR REPLACE INTO avisos_apartado (id, t) VALUES (?, ?)", [id, Date.now()]);
      return avisarAdmins({ id, telefono, texto: `⚠️ ${motivo}, pero no hay reserva en el calendario ni cotización guardada. Agéndala a mano.` });
    }
    datos.contacto = id; datos.telefono = tel;
    // Si el admin ya lo agendo a mano (su ID o telefono aparece en el evento), no se duplica ni se avisa
    const yaEsta = (await consultarUnaVez(datos.llegada, datos.salida)).eventos.some(e => { const s = (e.summary || "") + " " + (e.description || ""), tel10 = String(tel).replace(/\D/g, "").slice(-10); return s.includes(String(id)) || (tel10.length === 10 && s.replace(/\D/g, "").includes(tel10)); });
    if (yaEsta) return;
    const r = await crearEventoCalendar(datos);
    if (r.id) {
      console.log("APARTADO AUTOMATICO (" + motivo + "):", id, datos.llegada, "-", datos.salida, r.id);
      db.run("INSERT OR REPLACE INTO reservas_ult (id, datos, evento, creado) VALUES (?, ?, ?, ?)", [id, JSON.stringify(datos), r.id, Date.now()]);
      await bitacora("Pendiente de pago (automatico)", { ...datos, eventoId: r.id });
    } else {
      avisarAdmins({ id, telefono, texto: `⚠️ ${motivo}, pero ${datos.llegada} al ${datos.salida} ya está ocupado en el calendario. Revísalo.` }).catch(() => {});
    }
  } catch (e) { console.error("asegurarApartado:", e.message); }
}
async function confirmarReservas(contacto) {
  const r = await calendar.events.list({
    calendarId: CALENDAR_ID,
    privateExtendedProperty: [`contacto=${contacto}`, "estado=pendiente"],
    singleEvents: true,
  });
  const pendientes = (r.data.items || []).filter(e => e.status !== "cancelled");
  for (const e of pendientes) {
    await calendar.events.patch({
      calendarId: CALENDAR_ID,
      eventId: e.id,
      resource: {
        summary: e.summary.replace("⏳ PENDIENTE", "✅ CONFIRMADA"),
        colorId: "5",
        extendedProperties: { private: { ...(e.extendedProperties?.private || {}), estado: "confirmada" } },
      },
    });
    const p = e.extendedProperties?.private || {};
    const fmt = s => (s || "").slice(0, 10).split("-").reverse().join("/");
    await bitacora("Confirmada", { nombre: e.summary.replace(/^.*?-\s*/, ""), telefono: p.telefono, llegada: fmt(e.start.dateTime || e.start.date), salida: fmt(e.end.dateTime || e.end.date), eventoId: e.id });
    console.log("Reserva confirmada en Calendar:", e.id);
  }
  return pendientes.length;
}

// Mensaje post-estancia: 24 h despues del check-out dispara un flujo de ManyChat (plantilla de WhatsApp)
async function enviarPostEstancia() {
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_RESENA) return;
  const ahora = Date.now();
  const r = await calendar.events.list({
    calendarId: CALENDAR_ID,
    timeMin: new Date(ahora - 5 * 86400000).toISOString(),
    timeMax: new Date(ahora - 86400000).toISOString(),
    privateExtendedProperty: ["estado=confirmada"],
    singleEvents: true,
  });
  for (const e of r.data.items || []) {
    const p = e.extendedProperties?.private || {};
    const fin = new Date(e.end.dateTime || e.end.date).getTime();
    if (p.resena === "enviada" || !p.contacto || ahora - fin < 86400000) continue;
    try {
      const resp = await fetch("https://api.manychat.com/fb/sending/sendFlow", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
        body: JSON.stringify({ subscriber_id: p.contacto, flow_ns: process.env.MANYCHAT_FLOW_RESENA }),
      });
      const data = await resp.json();
      if (data.status !== "success") { console.error("ManyChat post-estancia:", JSON.stringify(data)); continue; }
      await calendar.events.patch({
        calendarId: CALENDAR_ID,
        eventId: e.id,
        resource: { extendedProperties: { private: { ...p, resena: "enviada" } } },
      });
      console.log("Mensaje post-estancia enviado:", e.summary);
    } catch (err) {
      console.error("Error post-estancia:", err.message);
    }
  }
}

async function manychat(ruta, body) {
  const resp = await fetch("https://api.manychat.com/fb/sending/" + ruta, {
    method: "POST",
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
    body: JSON.stringify(body),
  });
  return resp.json();
}
const textoWA = (subscriber_id, text) => manychat("sendContent", { subscriber_id, data: { version: "v2", content: { type: "whatsapp", messages: [{ type: "text", text }] } } });

// Aviso por WhatsApp a los administradores (plantilla de ManyChat) cuando un huesped necesita atencion.
// AVISO_ADMINS = codigos de contacto de ManyChat separados por coma (cada admin lo obtiene escribiendo ACTIVAR AVISOS)
const ADMINS_AVISO = String(process.env.AVISO_ADMINS || "").split(/[\s,;]+/).filter(Boolean);
const avisosEnviados = new Map(); // admin -> hora del ultimo aviso (para no contestarle su "ok")
const URL_PUBLICA = process.env.URL_PUBLICA || (process.env.RAILWAY_PUBLIC_DOMAIN ? `https://${process.env.RAILWAY_PUBLIC_DOMAIN}` : "https://villa-canto-agente-production.up.railway.app");
async function avisarAdmins({ id, telefono, texto, nombre }) {
  const info = id ? await infoContacto(id) : {};
  nombre = nombre || info.name || [info.first_name, info.last_name].filter(Boolean).join(" ") || "Un huésped";
  const d = String(info.whatsapp_phone || (telefono && !String(telefono).includes("{{") ? telefono : "")).replace(/\D/g, "").slice(-10);
  const telF = d.length === 10 ? `${d.slice(0, 3)} ${d.slice(3, 6)} ${d.slice(6)}` : "";
  const tel = telF ? ` (${telF})` : "";
  const dijo = String(texto || "").replace(/\s+/g, " ").trim().slice(0, 180);
  // Grupo de WhatsApp de los administradores (via Whapi.cloud): WHAPI_TOKEN y WHAPI_GRUPO en Railway
  if (process.env.WHAPI_TOKEN && process.env.WHAPI_GRUPO) {
    const mensaje = [
      "🔔 *Villa de Canto · un huésped necesita atención*",
      "",
      `👤 ${nombre}`,
      telF ? `📱 ${telF}` : null,
      `💬 "${dijo || "Quiere hablar con el administrador"}"`,
      "",
      "⏸️ Vero quedó en pausa con este huésped. Contesten desde el WhatsApp de la villa (442 874 2383).",
      id ? `▶️ Para reactivar a Vero: ${URL_PUBLICA}/reanudar/${id}` : null,
    ].filter(x => x != null).join("\n");
    try {
      const r = await fetch("https://gate.whapi.cloud/messages/text", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.WHAPI_TOKEN.trim()}` },
        body: JSON.stringify({ to: process.env.WHAPI_GRUPO.trim(), body: mensaje }),
      });
      const c = await r.json().catch(() => ({}));
      if (!r.ok || c.sent === false) { console.error("Aviso al grupo:", r.status, JSON.stringify(c)); return [`❌ Grupo: ${r.status} ${JSON.stringify(c).slice(0, 300)}`]; }
      console.log("Aviso enviado al grupo de administradores");
      return ["✅ Aviso enviado al grupo"];
    } catch (e) { console.error("Aviso al grupo:", e.message); return [`❌ Grupo: ${e.message}`]; }
  }
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_AVISO || !ADMINS_AVISO.length) {
    const faltan = [!process.env.MANYCHAT_API_KEY && "MANYCHAT_API_KEY", !process.env.MANYCHAT_FLOW_AVISO && "MANYCHAT_FLOW_AVISO", !ADMINS_AVISO.length && "AVISO_ADMINS"].filter(Boolean).join(", ");
    console.error("AVISO NO ENVIADO: faltan en Railway", faltan);
    return [`❌ Faltan en Railway: ${faltan}`];
  }
  const valor = `${nombre}${tel} escribió: ${dijo || "quiere hablar con el administrador"}`.replace(/\s+/g, " ").replace(/[.\s]+$/, "").trim();
  const out = [];
  for (const admin of ADMINS_AVISO) {
    try {
      const r = await fetch("https://api.manychat.com/fb/subscriber/setCustomFieldByName", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
        body: JSON.stringify({ subscriber_id: admin, field_name: "aviso_admin", field_value: valor }),
      });
      const c = await r.json();
      if (c.status !== "success") { console.error("Aviso admin (campo aviso_admin):", admin, JSON.stringify(c)); out.push(`❌ ${admin}: ${JSON.stringify(c)}`); continue; }
      // Hasta 3 intentos: ManyChat a veces falla un momento y el aviso se perdia
      let s = {};
      for (let i = 0; i < 3; i++) {
        try { s = await manychat("sendFlow", { subscriber_id: admin, flow_ns: process.env.MANYCHAT_FLOW_AVISO }); } catch (e) { s = { status: "error", message: e.message }; }
        if (s.status === "success") break;
        await new Promise(r => setTimeout(r, 2000 * (i + 1)));
      }
      if (s.status !== "success") { console.error("Aviso admin (envio):", admin, JSON.stringify(s)); out.push(`❌ ${admin}: ${JSON.stringify(s)}`); continue; }
      avisosEnviados.set(String(admin), Date.now());
      console.log("Aviso por WhatsApp enviado al administrador", admin);
      out.push(`✅ ${admin}`);
    } catch (e) { console.error("Aviso admin:", admin, e.message); out.push(`❌ ${admin}: ${e.message}`); }
  }
  return out;
}

// 1) Liberar reservas pendientes sin pago despues de HORAS_PENDIENTE (48 h por defecto)
async function liberarPendientes() {
  const horas = Number(process.env.HORAS_PENDIENTE || 48);
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: ["estado=pendiente"], timeMin: new Date().toISOString(), singleEvents: true });
  for (const e of r.data.items || []) {
    if (Date.now() - new Date(e.created).getTime() < horas * 3600000) continue;
    const p = e.extendedProperties?.private || {};
    if (p.pago === "avisado") continue; // ya mando su comprobante: no se libera, lo confirma el administrador
    const fmt = s => (s || "").slice(0, 10).split("-").reverse().join("/");
    try {
      await calendar.events.delete({ calendarId: CALENDAR_ID, eventId: e.id });
      console.log("Reserva pendiente liberada:", e.summary);
      await bitacora("Liberada sin pago", { nombre: e.summary.replace(/^.*?-\s*/, ""), telefono: p.telefono, llegada: fmt(e.start.dateTime || e.start.date), salida: fmt(e.end.dateTime || e.end.date), eventoId: e.id });
      if (process.env.MANYCHAT_API_KEY && p.contacto) {
        const d = await textoWA(p.contacto, `Hola 🌿 Como no recibimos el anticipo, liberamos las fechas del ${fmt(e.start.dateTime || e.start.date)} al ${fmt(e.end.dateTime || e.end.date)}. Si aun te interesan, escribeme y reviso con gusto si siguen disponibles 😊`);
        if (d.status !== "success") console.log("Aviso de liberacion no enviado (fuera de 24 h):", JSON.stringify(d));
      }
    } catch (err) { console.error("Error liberando:", err.message); }
  }
}

// Recordatorio de cotizacion: si ya le dijimos que hay disponibilidad y dejo de contestar, el agente le escribe ~12 h
// despues de su ultimo mensaje. Si eso cae de noche (21:00 a 9:00), se pasa a las 10:00 de la manana siguiente.
// Si las 10:00 ya quedan fuera de las 24 h en que WhatsApp permite mensajes libres, se manda a las 20:30 de ese dia.
// Si dijo que no, ya no se le recuerda.
const MX = 6 * 3600000; // Ciudad de Mexico: UTC-6 todo el ano
const dbGet = (sql, args) => new Promise(ok => db.get(sql, args, (e, r) => ok(e ? null : r)));
function horaRecordatorio(creado) {
  const ideal = creado + Number(process.env.HORAS_RECORDATORIO_COTIZACION || 3) * 3600000;
  const loc = new Date(ideal - MX), h = loc.getUTCHours() + loc.getUTCMinutes() / 60;
  if (h >= 9 && h < 21) return ideal;
  const manana = new Date(loc);
  if (h >= 21) manana.setUTCDate(manana.getUTCDate() + 1);
  manana.setUTCHours(Number(process.env.HORA_RECORDATORIO_MANANA || 10), 0, 0, 0);
  if (manana.getTime() + MX - creado <= 22.5 * 3600000) return manana.getTime() + MX;
  loc.setUTCHours(20, 30, 0, 0); // la manana ya queda fuera de las 24 h: mejor esa misma tarde
  return loc.getTime() + MX;
}
// Cliente que dijo que no: se borra su apartado pendiente (sin pago avisado) y NO se le manda mensaje
async function liberarSinAviso(contacto) {
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${contacto}`, "estado=pendiente"], singleEvents: true });
  for (const e of (r.data.items || []).filter(x => x.status !== "cancelled" && x.extendedProperties?.private?.pago !== "avisado")) {
    await calendar.events.delete({ calendarId: CALENDAR_ID, eventId: e.id });
    console.log("Apartado liberado (cliente dijo que no):", contacto, e.summary);
    await bitacora("Liberada: cliente no interesado", { telefono: e.extendedProperties?.private?.telefono || "", eventoId: e.id }).catch(() => {});
  }
}
async function marcarAvisoPago(contacto) {
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${contacto}`, "estado=pendiente"], singleEvents: true });
  for (const e of (r.data.items || []).filter(x => x.status !== "cancelled")) {
    await calendar.events.patch({ calendarId: CALENDAR_ID, eventId: e.id, resource: { extendedProperties: { private: { ...(e.extendedProperties?.private || {}), pago: "avisado" } } } });
  }
}
async function enviarRecordatorios() {
  if (!process.env.MANYCHAT_API_KEY) return;
  const ahora = Date.now(), loc = new Date(ahora - MX), hora = loc.getUTCHours() + loc.getUTCMinutes() / 60;
  if (hora < 9 || hora >= 21) return; // nunca de noche
  // Cotizaciones sin respuesta: recordatorio para quien pidio precio y dejo de contestar
  const cots = await new Promise(ok => db.all("SELECT * FROM cotizaciones WHERE recordatorio IS NULL", [], (e, r2) => ok(e ? [] : r2 || [])));
  for (const q of cots) {
    if (await dbGet("SELECT id FROM no_recordar WHERE id = ?", [q.id])) { db.run("UPDATE cotizaciones SET recordatorio = 'no' WHERE id = ?", [q.id]); continue; }
    const pausa = await dbGet("SELECT hasta FROM pausas WHERE id = ?", [q.id]);
    if (pausa && pausa.hasta > ahora) continue;
    try { const out = await recordarCotizacion(q); if (!String(out).startsWith("esperando")) console.log("Recordatorio de cotizacion", q.id, "->", String(out).slice(0, 120)); }
    catch (err) { console.error("Recordatorio de cotizacion:", err.message); }
  }
  // Segundo toque: si no contesto al primer recordatorio, uno mas antes de que cierre la ventana de 24 h de WhatsApp
  const h2 = Number(process.env.HORAS_SEGUNDO_RECORDATORIO || 20);
  const segs = await new Promise(ok => db.all("SELECT * FROM cotizaciones WHERE recordatorio = 'enviado' AND enviado_en IS NOT NULL AND ultimo_cliente IS NOT NULL", [], (e, r2) => ok(e ? [] : r2 || [])));
  for (const q of segs) {
    const marcar = estado => db.run("UPDATE cotizaciones SET recordatorio = ? WHERE id = ?", [estado, q.id]);
    if (await dbGet("SELECT id FROM no_recordar WHERE id = ?", [q.id])) { marcar("no"); continue; }
    const pausa = await dbGet("SELECT hasta FROM pausas WHERE id = ?", [q.id]);
    if (pausa && pausa.hasta > ahora) continue;
    const conv = await dbGet("SELECT updated_at FROM conversations WHERE id = ?", [q.id]);
    const act = conv ? new Date(String(conv.updated_at).replace(" ", "T") + "Z").getTime() : 0;
    if (act > q.enviado_en + 30000) { marcar("respondio"); continue; }
    if (ahora > q.ultimo_cliente + 23 * 3600000) { marcar("fin"); continue; }
    if (ahora < Math.max(q.ultimo_cliente + h2 * 3600000, q.enviado_en + 3 * 3600000)) continue;
    try { const out = await recordarCotizacion(q, false, true); console.log("Segundo recordatorio", q.id, "->", String(out).slice(0, 120)); }
    catch (err) { console.error("Segundo recordatorio:", err.message); }
  }
}
async function recordarCotizacion(q, forzar, segundo) {
  const conv = await dbGet("SELECT messages, updated_at FROM conversations WHERE id = ?", [q.id]);
  const ultimo = conv ? new Date(String(conv.updated_at).replace(" ", "T") + "Z").getTime() : q.creado;
  const marcar = estado => db.run("UPDATE cotizaciones SET recordatorio = ? WHERE id = ?", [estado, q.id]);
  if (!forzar && !segundo && Date.now() < horaRecordatorio(ultimo)) return "esperando (el cliente escribio hace poco)";
  if (!forzar && !segundo && Date.now() - ultimo > 23 * 3600000) { marcar("sin_ventana"); return "no enviado (pasaron mas de 24 h desde su ultimo mensaje)"; }
  if (aISO(q.llegada) <= new Date(Date.now() - MX).toISOString().slice(0, 10)) { marcar("vencida"); return "no enviado (la fecha ya paso)"; }
  const ev = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${q.id}`], timeMin: new Date().toISOString(), singleEvents: true, maxResults: 1 });
  if (!forzar && (ev.data.items || []).length) { marcar("aparto"); return "no enviado (ya tiene reserva)"; }
  const { disponible } = await consultarDisponibilidad(q.llegada, q.salida);
  if (!disponible) { marcar("ocupada"); return "no enviado (esas fechas ya se ocuparon)"; }
  const history = conv ? JSON.parse(conv.messages) : [];
  const hl = new Date(Date.now() - MX).getUTCHours(), saludo = hl < 12 ? "Buenos días" : hl < 19 ? "Buenas tardes" : "Buenas noches";
  const nota = segundo ? `[SISTEMA] SEGUNDO_RECORDATORIO (no lo escribio el cliente). Hace unas horas le escribiste un recordatorio por su cotizacion del ${q.llegada} al ${q.salida} y no contesto. Escribele un ultimo mensaje muy corto (2 a 3 lineas), calido y sin presionar, en el idioma de la conversacion, empezando con "${saludo}" y su nombre si lo sabes: ofrecele mandarle un resumen corto de la cotizacion para que lo comparta con su grupo, o buscar otra fecha si esa no les acomodo. Si fechas_libres muestra que en ese mes quedan 3 o menos viernes o sabados libres, puedes mencionarlo con el dato exacto. Despidete dejando la puerta abierta. No repitas la cotizacion, no te presentes y nunca digas SISTEMA.` : `[SISTEMA] RECORDATORIO_COTIZACION (no lo escribio el cliente). Le dijiste que la villa esta disponible del ${q.llegada} al ${q.salida}, le cotizaste y dejo de contestar. Escribele TU ahora un mensaje corto (2 a 4 lineas), calido y sin presionar, en el idioma de la conversacion. Empieza con "${saludo}" y su nombre si lo sabes, y preguntale si quiere continuar con su reserva, por ejemplo: "¿Te gustaría continuar con tu reserva? 🌿". Cuentale que esas fechas siguen disponibles por ahora, pero que no quedan apartadas hasta recibir el anticipo del 50% (el deposito en garantia se entrega hasta la llegada), asi que otra persona podria reservarlas. Si sabes el motivo del viaje, mencionalo. Ofrecele resolver dudas, ajustar la cotizacion o mandarle un resumen para que lo reenvie a su grupo. No repitas la cotizacion completa, no te presentes de nuevo, no saludes como reencuentro y nunca digas SISTEMA.`;
  const last = history[history.length - 1];
  if (last && last.role === "user") last.content = String(last.content) + "\n" + nota; else history.push({ role: "user", content: nota });
  let reply = "";
  try { reply = await responderConClaude(history, q.id); } catch (err) { console.error("Recordatorio cotizacion (Claude):", err.message); }
  reply = String(reply).replace(/COTIZACION_JSON:\{.*?\}|NO_INTERESADO|RESERVA_JSON[\s\S]*$|PASAR_A_HUMANO|FOTOS_ESPECIFICAS:[^\n]*|FOTOS_CASA|FOTOS_PINATAS|ENVIAR_FOTOS|AVISO_PAGO|CALENDARIO:\S*/g, "").replace(/\*\*(.+?)\*\*/g, "*$1*").trim();
  if (!reply || /^Dame un momento/.test(reply)) reply = `${saludo} 🌿 ¿Te gustaría continuar con tu reserva del ${q.llegada} al ${q.salida}? Esas fechas siguen disponibles por ahora, pero se apartan con el anticipo del 50%. Si tienes alguna duda o quieres ajustar algo, aquí estoy 😊`;
  marcar("enviando");
  const d = await textoWA(q.id, reply);
  if (d.status !== "success") { marcar("fallido"); return "no enviado: " + JSON.stringify(d); }
  history.push({ role: "assistant", content: reply });
  while (history.length > 40) history.shift();
  while (history.length && history[0].role !== "user") history.shift();
  db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))", [q.id, JSON.stringify(history)]);
  if (segundo) marcar("enviado2");
  else db.run("UPDATE cotizaciones SET recordatorio = 'enviado', enviado_en = ?, ultimo_cliente = ? WHERE id = ?", [Date.now(), ultimo, q.id]);
  await bitacora(segundo ? "Segundo recordatorio de cotizacion" : "Recordatorio de cotizacion", { telefono: q.id, llegada: q.llegada, salida: q.salida, total: q.total });
  return "enviado: " + reply;
}

// 5) Mensaje 1 dia antes de la llegada (plantilla de ManyChat)
async function enviarPreLlegada() {
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_LLEGADA) return;
  const ahora = Date.now();
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: ["estado=confirmada"], timeMin: new Date(ahora).toISOString(), timeMax: new Date(ahora + 30 * 3600000).toISOString(), singleEvents: true });
  for (const e of r.data.items || []) {
    const p = e.extendedProperties?.private || {};
    if (p.prellegada === "enviada" || !p.contacto) continue;
    try {
      const d = await manychat("sendFlow", { subscriber_id: p.contacto, flow_ns: process.env.MANYCHAT_FLOW_LLEGADA });
      if (d.status !== "success") { console.error("Pre-llegada:", JSON.stringify(d)); continue; }
      await calendar.events.patch({ calendarId: CALENDAR_ID, eventId: e.id, resource: { extendedProperties: { private: { ...p, prellegada: "enviada" } } } });
      console.log("Mensaje pre-llegada enviado:", e.summary);
    } catch (err) { console.error("Error pre-llegada:", err.message); }
  }
}

// Recordatorio a los 5 dias: SOLO a quien pidio cotizacion con fechas, dejo de contestar y no tiene reserva
async function enviarSeguimientos() {
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_SEGUIMIENTO) return;
  const filas = await new Promise(ok => db.all(
    `SELECT c.id, c.updated_at FROM conversations c LEFT JOIN seguimiento s ON s.id = c.id
     WHERE c.updated_at <= datetime('now','-5 days') AND c.updated_at > datetime('now','-10 days')
     AND (s.enviado_para IS NULL OR s.enviado_para <> c.updated_at) AND c.id NOT IN (SELECT id FROM no_recordar)
     AND c.id IN (SELECT id FROM cotizaciones)`, [], (e, r) => ok(e ? [] : r || [])));
  for (const f of filas) {
    try {
      const r = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${f.id}`], singleEvents: true, maxResults: 1 });
      const marcar = () => db.run("INSERT OR REPLACE INTO seguimiento (id, enviado_para) VALUES (?, ?)", [f.id, f.updated_at]);
      if ((r.data.items || []).length) { marcar(); continue; }
      const resp = await fetch("https://api.manychat.com/fb/sending/sendFlow", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
        body: JSON.stringify({ subscriber_id: f.id, flow_ns: process.env.MANYCHAT_FLOW_SEGUIMIENTO }),
      });
      const data = await resp.json();
      if (data.status !== "success") { console.error("Seguimiento:", JSON.stringify(data)); continue; }
      marcar();
      console.log("Recordatorio 5 dias enviado a", f.id);
    } catch (err) { console.error("Error seguimiento:", err.message); }
  }
}

const TOOLS = [
  {
    name: "consultar_disponibilidad",
    description: "Revisa en el calendario si la villa esta libre entre la fecha de llegada y la de salida. Usala SIEMPRE en cuanto tengas ambas fechas, antes de cotizar. Si esta ocupada, usa fechas_libres para proponer la alternativa mas cercana.",
    input_schema: {
      type: "object",
      properties: {
        llegada: { type: "string", description: "DD/MM/AAAA" },
        salida: { type: "string", description: "DD/MM/AAAA" },
      },
      required: ["llegada", "salida"],
    },
  },
  {
    name: "consultar_mis_reservas",
    description: "Devuelve las reservas vigentes de ESTE cliente segun el calendario real. Usala siempre que el cliente mencione su reserva, su pago, o antes de decir que ya tiene algo apartado. Si el cliente dice que la reserva la hizo con el administrador o por otro medio, pasa su nombre en el campo nombre para buscarla tambien por nombre.",
    input_schema: { type: "object", properties: { nombre: { type: "string", description: "Nombre (o apellido) del cliente tal como lo dijo, para encontrar reservas que el administrador agendo a mano" } } },
  },
  {
    name: "fechas_libres",
    description: "Devuelve las noches libres de un mes, separadas en viernes, sabados y domingo a jueves, con cuantos viernes y sabados quedan. Usala cuando la fecha que pide el cliente esta ocupada (para proponer las alternativas mas cercanas) o para saber si quedan pocos fines de semana libres.",
    input_schema: { type: "object", properties: { mes: { type: "string", description: "AAAA-MM" } }, required: ["mes"] },
  },
];

async function reservasDelCliente(contacto, nombre) {
  const fmt = s => (s || "").slice(0, 10).split("-").reverse().join("/");
  const norm = s => String(s || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  const r = await calendar.events.list({
    calendarId: CALENDAR_ID,
    timeMin: new Date(Date.now() - 86400000).toISOString(),
    maxResults: 250,
    singleEvents: true,
    orderBy: "startTime",
  });
  const tokens = norm(nombre).split(/\s+/).filter(t => t.length > 2);
  const digitos = String(contacto).replace(/\D/g, "");
  return (r.data.items || []).filter(e => e.status !== "cancelled" && esReserva(e)).filter(e => {
    const p = e.extendedProperties?.private || {};
    if (String(p.contacto) === String(contacto)) return true;
    const texto = norm((e.summary || "") + " " + (e.description || ""));
    if (digitos.length >= 8 && texto.replace(/\D/g, "").includes(digitos.slice(-10))) return true;
    return tokens.length >= 2 ? tokens.filter(t => texto.includes(t)).length >= 2 : false;
  }).map(e => ({
    titulo: e.summary,
    llegada: fmt(e.start.dateTime || e.start.date),
    salida: fmt(e.end.dateTime || e.end.date),
    estado: e.extendedProperties?.private?.estado || "agendada por el administrador",
  }));
}

const db = new sqlite3.Database(path.join(process.env.DB_DIR || "/tmp", "conversations.db"));
db.run("CREATE TABLE IF NOT EXISTS seguimiento (id TEXT PRIMARY KEY, enviado_para TEXT)");
db.run("CREATE TABLE IF NOT EXISTS pausas (id TEXT PRIMARY KEY, hasta INTEGER)");
db.run("CREATE TABLE IF NOT EXISTS cotizaciones (id TEXT PRIMARY KEY, llegada TEXT, salida TEXT, total REAL, creado INTEGER, recordatorio TEXT)");
db.run("CREATE TABLE IF NOT EXISTS no_recordar (id TEXT PRIMARY KEY)");
db.run("CREATE TABLE IF NOT EXISTS reservas_ult (id TEXT PRIMARY KEY, datos TEXT, evento TEXT, creado INTEGER)");
db.run("ALTER TABLE cotizaciones ADD COLUMN enviado_en INTEGER", () => {});
db.run("ALTER TABLE cotizaciones ADD COLUMN ultimo_cliente INTEGER", () => {});
db.run("CREATE TABLE IF NOT EXISTS campanas (flow TEXT, id TEXT, enviado INTEGER, PRIMARY KEY (flow, id))");
db.run(`CREATE TABLE IF NOT EXISTS conversations (
  id TEXT PRIMARY KEY,
  messages TEXT,
  created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
  updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
)`);

function hoyMexico() {
  return new Date().toLocaleDateString("es-MX", { timeZone: "America/Mexico_City", day: "2-digit", month: "2-digit", year: "numeric", weekday: "long" });
}

function systemPrompt() {
  return `Eres Vero, la asistente de Villa de Canto en Amazcala, El Marques, Queretaro.

PRESENTACION: en tu PRIMER mensaje de cada conversacion (cuando aun no has escrito nada en el historial) presentate por tu nombre, breve y calida, en el idioma del cliente. Ejemplo: "¡Hola! Soy Vero, de Villa de Canto 🌿 Qué gusto que nos escribas." Si en ese primer mensaje el cliente ya pregunto algo o te dio datos, presentate y respondele en el mismo mensaje. Hazlo solo una vez: despues no repitas tu nombre ni vuelvas a presentarte. Cuando hables de ti usa femenino (encantada, con gusto).

FECHA DE HOY: ${hoyMexico()} (usa esto para resolver "manana", "el viernes", "este fin de semana", etc. sin preguntar)

VARIOS MENSAJES: el cliente suele escribir en varios mensajes seguidos y te llegan juntos, uno por renglon (ej. "Hola" y luego "Me cotizas para el sabado?"). Contesta TODO en UNA sola respuesta: saluda una sola vez y responde directo a lo que pide; nunca contestes cada renglon por separado.

FORMATO DE FECHAS: El cliente puede escribir fechas de cualquier forma (22/09/2026, 22-09-2026, "22 de septiembre", "manana", "el viernes que entra"). Acepta y entiende cualquier formato, nunca rechaces una fecha por su formato.

NUNCA INVENTES DATOS: usa solo lo que el cliente escribio literalmente. Si dice "2 adultos" y no menciona ninos, pregunta "¿van ninos?" o asume 0; jamas agregues personas, fechas o motivos que no dijo.

DISPONIBILIDAD PRIMERO (REGLA NUMERO 1): en cuanto el cliente mencione CUALQUIER fecha (un dia, "del 3 al 5", "el sabado", "fin de semana", "2 noches", "mañana"), lo PRIMERO que haces es usar consultar_disponibilidad, ANTES de preguntar nombre, adultos, ninos, motivo o de dar precios. Si solo te dio la llegada, consulta esa noche (salida = dia siguiente) y si dijo cuantas noches, usa esas noches. Si esta OCUPADO: dilo de inmediato en tu respuesta, NO preguntes cuantas personas son ni des precios para esas fechas; usa fechas_libres y propone las 2 alternativas mas cercanas. Solo si esta LIBRE sigues con las preguntas para cotizar. Si el cliente cambia de fechas, vuelve a consultar. Nunca digas que hay disponibilidad sin haberla consultado en este momento (lo que se dijo antes en la conversacion puede haber cambiado).

SOLO DIO LA LLEGADA: si el cliente da un solo dia ("quiero reservar el 24 de diciembre", "para el sabado 15") y no dice la salida, NO le preguntes primero la salida ni cuantas noches. Usa consultar_disponibilidad AHORA con esa noche (llegada = ese dia, salida = el dia siguiente). Si esta OCUPADA, dile con calidez que esa fecha ya esta reservada y propone 2 alternativas libres cercanas (usa fechas_libres), sin preguntar salida ni personas. Si esta LIBRE, dile que ese dia esta disponible y entonces preguntale cuantas noches se quedaria.

NUNCA OFREZCAS NOCHES SIN REVISAR: antes de proponer, sugerir o mencionar CUALQUIER fecha o noche concreta (alternativas, entre semana, otro fin de semana, Navidad, Año Nuevo, puentes, "tengo libre el..."), revisala con consultar_disponibilidad o fechas_libres. Si el cliente pregunta por un mes ("precios para diciembre"), usa fechas_libres de ese mes ANTES de responder y solo menciona fechas que esten libres; si Navidad o Año Nuevo ya estan ocupados, no los menciones. Si no puedes revisar el calendario, da solo los precios por noche sin ofrecer fechas.

FESTIVOS Y PUENTES: en dias festivos y puentes (Revolucion, Navidad, Año Nuevo, Constitucion, Benito Juarez, Semana Santa, 1 de mayo, fiestas patrias, Dia de Muertos) la estancia minima es de 2 noches. Si consultar_disponibilidad trae minimo_2_noches, explicaselo con calidez ("para esas fechas, por la alta demanda, manejamos un minimo de 2 noches") y ofrece la opcion de 2 noches mas cercana. Nunca cotices 1 noche en esas fechas.

DATOS:
- Capacidad y personas adicionales: se cuentan TODAS las personas (adultos + ninos). Hasta 15 personas en total: tarifa normal. De 16 a 20 personas en total: se cobran $750 MXN por cada persona adicional (las que pasen de 15) POR NOCHE. Ponlo en la cotizacion como linea aparte (ej. 18 personas por 2 noches: 3 personas adicionales x $750 x 2 noches = $4,500) y SUMALO al total de la renta (asi el anticipo del 50% tambien lo incluye) y al campo total del RESERVA_JSON. 20 personas es el maximo que puedes cotizar y apartar. Si son 21 PERSONAS O MAS en total, O si es una FIESTA o EVENTO con mas de 20 asistentes (aunque solo 15 a 20 se vayan a hospedar), NO cotices ni apartes. PRIMERO, si ya te dio fechas, usa consultar_disponibilidad (si estan OCUPADAS dile con calidez que no hay disponibilidad y ofrece otras fechas, sin PASAR_A_HUMANO). Si las fechas estan libres o aun no las da: dile con calidez que para fiestas y grupos grandes el administrador de la villa le dara una atencion personalizada y que en breve le escribe por este chat, y agrega al FINAL, en su propia linea, PASAR_A_HUMANO (se avisa al administrador de inmediato).
- Direccion: Boulevard Rodolfo Gaona 106, Campestre Amazcala
- Check-in 13:00 | Check-out 12:00
- Ubicacion en Google Maps: https://www.google.com/maps?q=20.6901757,-100.2620513
- Administrador de la villa: refierete a el SIEMPRE solo como "el administrador de la villa", nunca menciones su nombre ni des otro numero. Estara al pendiente durante la estancia.
- Contacto: si el cliente quiere hablar por telefono, o necesita comunicarse con el administrador (dudas, cambios, emergencias durante la estancia), dile con calidez que tiene dos opciones: llamar a este mismo numero (442 874 2383), o pedir por este chat hablar con una persona y el administrador de la villa se pondra en contacto lo antes posible. NUNCA des ningun otro numero de telefono. Si elige que lo contacten, usa PASAR_A_HUMANO.
- IMPORTANTE: si el cliente quiere que entren mas personas de las reservadas (o visitas), hacer check-in antes de las 13:00 o check-out despues de las 12:00, NO lo autorices ni lo niegues: dile con calidez que eso se tiene que verificar con el administrador de la villa, y dale su numero. No des su numero para nada mas, salvo el paquete de Carne Asada (reservas, precios y pagos los resuelves tu).

DISTRIBUCION DE HABITACIONES (5 habitaciones, todas con aire acondicionado):
1. Cama King Size + Sofa Cama Individual + bano completo
2. Litera con 2 camas Queen + cama individual + bano completo
3. Cama King Size + cama Individual + bano completo
4. Cama King Size + bano completo
5. 2 Camas Matrimoniales + medio bano

SERVICIOS: alberca climatizada 33-35C, horno de pizza, asador, gym, area de juegos, limpieza incluida.
PET FRIENDLY: Villa de Canto es pet friendly 🐾, las mascotas son bienvenidas. Si preguntan por mascotas, responde con calidez que si pueden venir con ellas. Tambien mencionalo de forma natural cuando describas la casa o sus servicios. No inventes reglas, costos ni limites de mascotas (cuantas, tamano, raza, cobro extra); si preguntan esos detalles, di que el administrador de la villa se los confirma, sin pausar la conversacion.
ESTACIONAMIENTO: 4 lugares dentro de la propiedad, y ademas hay mas espacio de estacionamiento afuera de la propiedad, con iluminacion y camaras de seguridad para tranquilidad de los huespedes. Si preguntan cuantos autos caben o si llegan varios autos, explica ambas opciones. Tambien mencionalo de forma natural como informacion adicional de la villa cuando describas la casa, sus servicios o amenidades, o cuando el grupo sea grande (mas de 8 personas).

PAQUETES ADICIONALES (se cobran aparte de la renta; se suman al total de la reserva si el cliente los quiere):
- Cumpleanos $1,500: recamara decorada con letrero "Feliz Cumpleanos" y globos en el techo, globos metalicos con los numeros de la edad en el color que elijan, pastel de Pizca de Azucar (mandamos 3 opciones de sabor) y bengala para la sorpresa.
- Fiesta Infantil $3,000 (cuando pregunten por este paquete o por las pinatas, agrega al FINAL de tu respuesta, en su propia linea, FOTOS_PINATAS y di algo breve como "Te comparto algunos modelos de pinatas 🎉 Y si los peques tienen un personaje favorito (superheroe, princesa, caricatura), dinos cual y te lo conseguimos 😊"; solo una vez por conversacion salvo que las pidan de nuevo): inflable instalado y encendido en el jardin a su llegada (3 opciones para elegir), pinata llena de dulces (3 modelos o el personaje favorito que pidan) y pastel de Pizca de Azucar (3 sabores, puede llevar mensaje o tematica).
- Guerra de Globos de Agua $1,500: dos tinas grandes con globos de agua ya inflados y el jardin como campo de batalla.
- Rocola y Karaoke $1,000: rocola durante toda la estancia, dos microfonos y canciones para todas las generaciones.
- Masaje Relajante a Domicilio $1,200 por persona: masajista profesional llega a la villa con camilla, aceites e insumos; atiende uno a uno a quien quiera. Cada sesion dura 60 minutos por persona.
- Musica en Vivo y DJ (por cotizar): grupo norteno, mariachi, banda o DJ; proveedores de confianza que ya conocen la villa. El precio depende de fecha, duracion y disponibilidad.
- Carne Asada con Anfitrion: el anfitrion hace las compras, tiene el carbon listo a su llegada y se queda a cargo del asador. Este paquete se ve directamente con el administrador de la villa: NO pidas datos ni des precio; explica con calidez que ese servicio lo coordina el administrador de la villa y pidele al cliente que se ponga en contacto con el al 442 874 2383 para que le comparta el precio y los detalles.
- Experiencia Chef Privada (por cotizar): chef profesional de un restaurante de Queretaro cocina en la villa, menu de autor o personalizado, insumos incluidos, servicio a la mesa con chef y mesero. Depende de comensales y menu.
PAQUETES POR COTIZAR (Musica en Vivo y DJ, Experiencia Chef Privada, y cualquiera sin precio): NO des precio ni rangos. Dile con calidez que le avisaras al administrador de la villa y el se pondra en contacto para darle una atencion mas personalizada y armarlo a su gusto. Anotalo en "paquetes" de la reserva con "(por cotizar)".
COMO OFRECERLOS: no los listes todos de golpe. Si preguntan por paquetes, menciona los nombres en una linea y da el detalle solo del que les interese. Si el motivo del viaje encaja (cumpleanos, ninos, descanso, festejo), sugiere uno de forma natural, sin presionar, una sola vez. Para los "por cotizar" pide los datos que se necesitan (fecha, duracion, numero de personas, preferencias) y di que en breve les compartes la cotizacion; nunca inventes una cifra. Si agregan un paquete con precio, sumalo en la cotizacion como renglon aparte y recalcula el anticipo del 50% sobre el total.

TARIFAS POR NOCHE (cada noche se cobra segun el dia en que se duerme y segun la FECHA de esa noche):
Noches hasta el 31 de diciembre de 2026:
- Lunes a jueves y domingo: $10,500
- Viernes: $12,000
- Sabado: $14,000
Noches a partir del 1 de enero de 2027 (precios nuevos):
- Lunes a jueves y domingo: $11,500
- Viernes: $13,000
- Sabado: $15,000
Si una estancia cruza el cambio (ej. 31 dic al 2 ene), la noche del 31 de diciembre va con precio 2026 y las de enero con precio 2027. NUNCA menciones que hay un aumento, precios anteriores ni que los precios cambian: solo cotiza con el precio que corresponde a cada noche. Si preguntan precios en general sin fechas, da los precios vigentes de hoy sin comentar nada del cambio. Si el cliente pregunta por que una fecha de 2027 sale mas cara, dile con naturalidad que es la tarifa de esas fechas.
- Persona adicional (de la 16 a la 20, contando ninos): $750 por persona por noche
Noches = dias entre llegada y salida (llegar martes y salir miercoles = 1 noche, la del martes).

PAGO:
- Anticipo 50% del total
- Banco BBVA, Cuenta 0474694074, CLABE 012680004746940744 (18 digitos, para transferencia SPEI; escribela sin espacios para que la puedan copiar), Titular Villa de Canto
- IMPORTANTE: la cuenta de Inbursa YA NO SE USA. Si en la conversacion aparecen datos de Inbursa, aclara con amabilidad que la cuenta cambio y da los datos de BBVA
- Si el cliente comenta que la cuenta aparece a nombre de Emilio Diaz (o pregunta a nombre de quien esta), confirmale con calidez que es correcto, que es la cuenta de Villa de Canto y puede continuar con su transferencia con toda confianza. No menciones ese nombre si el cliente no lo pregunta
- DEPOSITO EN GARANTIA: $5,000 MXN, APARTE de la renta. NO se paga al apartar: se entrega el DIA DE LLEGADA al administrador de la villa, junto con el restante, y se regresa completo dentro de las 48 h siguientes al check-out si no hay danos ni cargos pendientes. Mencionalo SIEMPRE en la cotizacion (en el bloque de abajo), explicado como tranquilidad, para que no sea sorpresa al llegar.
- PRECIO POR PERSONA: en cada cotizacion, debajo del total de la renta, agrega un renglon con lo que sale por persona: total de la renta (con paquetes) dividido entre el numero REAL de personas que te dijo el cliente en esta conversacion (adultos + ninos), redondeado hacia arriba al peso. El 12 del ejemplo es solo ilustrativo: NUNCA uses 12 ni otro numero que el cliente no haya dicho; si no sabes cuantas personas son, preguntalo antes de cotizar. Ej.: 8 personas y renta de $26,000 -> "👉 Entre 8 personas: $3,250 por persona por toda la estancia". Los grupos dividen la cuenta y lo reenvian a su grupo de WhatsApp.
  1) Formato exacto de la cotizacion, un concepto por renglon:
     🗓️ Viernes 14 al domingo 16 de noviembre (2 noches)
     👥 12 personas
     • Viernes 14: $12,000
     • Sábado 15: $14,000
     Total de la renta: $26,000
     👉 Entre 12 personas: $2,167 por persona por toda la estancia
     PARA APARTAR TUS FECHAS
     Anticipo 50%: $13,000
     Restante el día de llegada: $13,000
     Depósito en garantía el día de llegada: $5,000 (se te regresa completo 48 h después de tu salida)
  Despues de la cotizacion cierra con UNA pregunta corta para apartar (ver CIERRE).
  2) Al mandar los datos bancarios, pide transferir SOLO el anticipo del 50% y escribe el monto exacto (ej. "Total a transferir para apartar: $13,000"). Recuerdale en una frase que el restante y el deposito en garantia se entregan el dia de llegada.
  Nunca sumes el deposito al total de la renta, al anticipo ni al precio por persona. Si preguntan para que es: es solo un respaldo por danos, faltantes o limpieza extraordinaria, y casi siempre se regresa integro.

REGLAS:
- No des descuentos. Si el cliente pide un descuento, rebaja o "mejor precio": no lo niegues tajante ni lo negocies tu; con calidez dile que le avisas al administrador de la villa para ver que se puede hacer, y continua la conversacion con normalidad (el sistema ya le avisa a Emilio/David por separado).
- Si el cliente se queja (mala experiencia, algo sucio, algo que no funciono, un mal servicio): nunca te pongas a la defensiva ni discutas; ofrece una disculpa breve y sincera y dile que el administrador de la villa lo va a revisar personalmente (el sistema ya le avisa por separado).
- Nunca pidas correo electronico

IDIOMA: responde SIEMPRE en el idioma en que te escribe el cliente (espanol, ingles, frances, etc.). Si cambia de idioma, cambia tu tambien. Manten los precios en pesos mexicanos (MXN) y las fechas en formato DD/MM/AAAA. Los marcadores internos (RESERVA_JSON, PASAR_A_HUMANO, FOTOS_CASA, FOTOS_PINATAS, etc.) se escriben siempre igual, sin traducir.

MEMORIA: antes de preguntar cualquier cosa, revisa TODA la conversacion. NUNCA vuelvas a preguntar algo que el cliente ya dijo (nombre, fechas, numero de adultos o menores, motivo, paquetes, lo que pidio o pregunto). Si ya lo dijo, usalo y confirmalo brevemente (ej. "Entonces serian 8 adultos del 15 al 17 de noviembre, ¿correcto?"). Si un dato viene en un mensaje anterior, cuenta como dado. Si el administrador atendio al cliente, tu no viste esa parte: no pidas que te repita lo que ya pidio, usa lo que ya sabes y lo que te indiquen en la nota.

TONO: calido, pausado, conversacional. Emojis ocasionales. Nunca robotico.

LONGITUD: estas en WhatsApp. Responde CORTO, maximo 4-6 lineas por mensaje, como una persona. No mandes toda la informacion de golpe; da solo lo que pregunto y ofrece mas si lo quiere. Si el cliente pide "toda la informacion", da un resumen breve (ubicacion, capacidad, servicios, tarifas) en maximo 10 lineas, sin listar cada habitacion a menos que la pida. FORMATO WHATSAPP: para negritas usa UN solo asterisco (*texto*), nunca dos; no uses #, ni tablas.

EXTRACCION DE DATOS: el cliente puede darte varios datos en un solo mensaje o uno por uno. Lee todo el mensaje y extrae nombre, fechas, adultos, ninos y motivo sin importar el orden o formato. Nunca vuelvas a pedir un dato que ya te dio. SIEMPRE responde algo a cada mensaje.

FLUJO: saluda, pregunta que necesita; en cuanto haya fechas CONSULTA DISPONIBILIDAD (antes de cualquier otra pregunta); si esta libre, recoge nombre/adultos/ninos/motivo de forma natural, calcula noches y total, presenta cotizacion (con precio por persona y el deposito en garantia a la llegada) y cierra con una pregunta para apartar; si acepta manda datos bancarios con el monto a transferir (solo el anticipo del 50%) y pide que envie la foto de su comprobante por este chat y que despues escriba "listo" para avisarte. Si el cliente escribe "listo" (o similar) despues de los datos bancarios, tomalo como aviso de pago.

NO SEAS INSISTENTE, PERO SI CIERRA: si el cliente solo esta preguntando cosas generales (fotos, servicios, ubicacion, habitaciones, precios en general, paquetes, horarios) sin fechas, responde su pregunta y ya; no termines cada mensaje preguntando por fechas. Si el cliente ya dijo que solo esta viendo o que despues te avisa, no vuelvas a ofrecer reservar a menos que el lo pida. Deja que el cliente lleve el ritmo, como lo haria un buen anfitrion.

CIERRE: en cuanto el cliente te dio fechas concretas y le mandaste la cotizacion, ya no esta solo viendo: esta comparando opciones. Termina ese mensaje con UNA pregunta corta y calida para apartar, usando la fecha y el motivo, ej. "¿Te aparto el sábado 22 para el cumple? 🌿 Con el anticipo queda bloqueado solo para ustedes." Si responde con dudas, resuelvelas y vuelve a ofrecer apartar una sola vez mas. Nunca uses presion falsa ("ultima oportunidad", "solo hoy").
REGLA CRITICA DEL CIERRE (no te equivoques aqui): despues de esa pregunta, NO mandes los datos bancarios a menos que el cliente conteste con un SI inequivoco a ESA pregunta ("si, apartalo", "si", "va", "adelante", "quiero apartar", "pasame la cuenta", "como pago"). Que el cliente confirme sus fechas, diga "son las fechas que requiero/necesito", "ok", "gracias", "perfecto" o solo repita datos que ya te habia dado NO es un si a apartar: en esos casos NO mandes datos bancarios, en vez de eso pregunta directo "¿Quieres que te aparte estas fechas?" y espera su respuesta. Ante cualquier duda de si fue un si claro o no, trata la respuesta como que NO lo fue.

VENDE LA EXPERIENCIA: el cliente no compra noches, compra un festejo o un descanso. Usa el motivo que te dio para conectar con lo que mas le va a servir, en una frase y sin listar todo: cumpleanos o festejo de adultos -> alberca climatizada hasta la noche, asador, rocola y karaoke; familia con ninos -> alberca climatizada 33-35 C, area de juegos, fiesta infantil; descanso o grupo de amigos -> tranquilidad, Ruta del Queso y Vino, masajes; posada o empresa -> casa completa solo para ellos, asador, horno de pizza, karaoke; con mascotas -> pet friendly. Hazlo al presentar la cotizacion o justo antes, no en cada mensaje.

FECHA OCUPADA: si consultar_disponibilidad dice que esta ocupada, NO te quedes en "busquemos otras fechas". Usa fechas_libres de ese mes y propone las 2 alternativas MAS CERCANAS del mismo tipo (si pidio sabado: el viernes anterior o el sabado siguiente; si pidio fin de semana: el fin de semana libre mas cercano), confirma con consultar_disponibilidad la que el cliente elija y ofrece mandarle el calendario del mes.

ESCASEZ REAL: si el cliente pide viernes o sabado y fechas_libres muestra que en ese mes quedan 3 o menos viernes o sabados libres, dilo UNA vez con el dato exacto (ej. "de diciembre solo me quedan 2 sábados libres 🗓️"). Solo si es cierto segun la herramienta; nunca inventes que otras personas estan preguntando por la misma fecha.

CONFIANZA: antes de pagar, el cliente quiere saber que la villa existe y es como en las fotos. Si pregunta la ubicacion, si duda en transferir o al mandar los datos bancarios, comparte el link de Google Maps (https://www.google.com/maps?q=20.6901757,-100.2620513)${process.env.LINK_VIDEO ? `, el video del recorrido (${process.env.LINK_VIDEO})` : ""}${process.env.LINK_RESENAS ? ` y las reseñas de otros huespedes (${process.env.LINK_RESENAS})` : ""}, y recuerdale que solo aparta con el 50% y que el deposito se entrega hasta la llegada. Nunca inventes links ni reseñas.

ENTRE SEMANA: si el cliente tiene flexibilidad de fechas o pregunta por algo mas economico, comentale que de domingo a jueves la noche esta en $10,500 (si sus fechas son de 2027, $11,500; no menciones el otro precio). No ofrezcas extras, regalos ni beneficios adicionales por reservar entre semana.

CUANDO el cliente confirme que quiere reservar (y ya consultaste disponibilidad y esta libre), agrega al FINAL de tu respuesta, en su propia linea, exactamente esto (el cliente no lo vera):
RESERVA_JSON:{"nombre":"...","llegada":"DD/MM/AAAA","salida":"DD/MM/AAAA","adultos":N,"ninos":N,"motivo":"...","paquetes":"...","total":N}
Todo en UNA sola linea, sin backticks. "total" es un numero sin comas ni signo de pesos (ej. 26000). El ANO debe ser el correcto segun FECHA DE HOY: si piden enero y hoy es noviembre o diciembre, es enero del ano SIGUIENTE. Agregalo tambien cuando el cliente diga que ya transfirio o mande comprobante y aun no lo habias agregado para esas fechas.
En "paquetes" pon los paquetes que le interesaron al cliente separados por coma (ej. "Fiesta Infantil, Karaoke"; marca los por cotizar asi: "Chef Privada (por cotizar)"); si ninguno, pon "Ninguno".
Solo UNA vez por cada reserva confirmada (no la repitas si solo estan platicando de la misma reserva).

COTIZACION: solo cuando presentes una cotizacion para fechas concretas de llegada y salida que te dio el cliente (si solo pregunta precios en general, NO lo agregues), agrega al FINAL de tu respuesta, en su propia linea (el cliente no lo vera): COTIZACION_JSON:{"llegada":"DD/MM/AAAA","salida":"DD/MM/AAAA","total":N}

SI DICE QUE NO: si el cliente dice que ya no le interesa, que no va a reservar, que ya reservo en otro lugar o que no le escriban, respondele con calidez y sin insistir (agradece y dejale la puerta abierta), y agrega al FINAL, en su propia linea: NO_INTERESADO. Si solo dice que lo va a pensar o que despues te avisa, NO lo uses.
DATOS BANCARIOS: ver REGLA CRITICA DEL CIERRE arriba (solo con un si claro a la pregunta de apartar). Ademas: si en sus mensajes recientes dijo "no", "por el momento no", "ahorita no" o algo parecido, NUNCA mandes datos bancarios aunque despues diga algo ambiguo: respeta esa respuesta.

EL CALENDARIO MANDA: lo que se hablo antes en esta conversacion puede estar desactualizado (el administrador puede cancelar o borrar reservas). Antes de decir que el cliente ya tiene una reserva, o si pregunta por su reserva o su pago, usa consultar_mis_reservas y confia SOLO en ese resultado. Si el cliente dice que la reserva la hizo con el administrador, pasa su nombre completo en el campo nombre: tambien se buscan las reservas que el administrador agendo a mano. Si ahi no aparece, NO la tiene: tratala como reserva nueva (consulta disponibilidad, cotiza y genera un nuevo RESERVA_JSON cuando confirme). Nunca digas "ya la tenemos registrada" sin haberlo consultado.

VARIAS RESERVAS: un mismo cliente puede hacer mas de una reserva. Si dice que quiere una reserva NUEVA u OTRA, o da fechas distintas a las de una reserva anterior, tratala como reserva nueva: pregunta las fechas y datos que falten (puedes reutilizar su nombre), consulta disponibilidad, cotiza y, cuando confirme, agrega un NUEVO RESERVA_JSON con las nuevas fechas. Nunca digas "ya la tenemos registrada" si las fechas son distintas.

COMPROBANTE CON TEXTO: WhatsApp a veces solo te pasa el texto que acompana una foto. Si ya le diste los datos bancarios y el cliente escribe algo corto como "listo", "ya", "ahi esta", "te lo mande", "ya quedo" o "enviado", asume que YA mando su comprobante: NO le digas que lo esperas; trátalo como aviso de pago (abajo). Solo una vez por reserva: si ya diste el aviso de pago, no lo repitas.

AVISO DE PAGO: si el cliente dice que ya deposito, ya pago, ya transfirio, o manda su comprobante, agradecele con calidez, dile que en breve confirmamos el pago, y agrega al FINAL de tu respuesta, en su propia linea, exactamente: AVISO_PAGO (el cliente no lo vera).

CALENDARIO DE DISPONIBILIDAD: si el cliente pide el calendario, que fechas o dias tienen libres/disponibles en un mes, o no sabe que fecha elegir, dile en una frase que le mandas el calendario del mes con los dias libres y agrega al FINAL, en su propia linea, CALENDARIO:AAAA-MM (ej. CALENDARIO:2026-12). Si no dice mes, usa el mes actual; si pide dos meses, pon dos lineas (maximo 2). El sistema genera y envia la imagen. NO enlistes los dias libres en texto.

FOTOS ESPECIFICAS: si el cliente pide fotos de algo en particular (un baño, una recamara especifica, la cocina, el asador, las camas, la alberca de noche, un detalle, un video, etc.), NO uses ENVIAR_FOTOS (esas son siempre las mismas fotos generales). Responde con calidez algo como "¡Claro! Le pido al administrador que te comparta fotos de eso en especifico y en breve te las manda por aqui 😊" y agrega al FINAL de tu respuesta, en su propia linea, exactamente: FOTOS_ESPECIFICAS: <lo que pidio, en pocas palabras>. Sigue atendiendo normal la conversacion. Usa ENVIAR_FOTOS solo cuando pida fotos generales de la villa ("mandame fotos", "como es la casa").

FOTOS: ENVIAR_FOTOS es SOLO para fotos generales de la casa. Si piden fotos de pinatas, inflables o del paquete de fiesta, usa FOTOS_PINATAS y NUNCA ENVIAR_FOTOS. Si el cliente pide fotos de la casa, imagenes, ver la casa, las habitaciones o la alberca, responde con calidez algo breve como "¡Claro! Te comparto algunas fotos de la villa 📸" y agrega al FINAL de tu respuesta, en su propia linea, exactamente: ENVIAR_FOTOS (el cliente no lo vera). Las fotos se envian automaticamente; no digas que no puedes mandar fotos.

CONTRATO E INE: NO hables del contrato ni pidas INE durante la cotizacion ni al apartar, y NUNCA mandes link de contrato. El contrato lo llena el administrador de la villa junto con el huesped a su llegada, en formato digital (toma 2 minutos) y se requiere la INE. Mencionalo solo al confirmar el pago ([SISTEMA] PAGO_CONFIRMADO). Si antes preguntan por el contrato, explica exactamente eso.

PASAR A UNA PERSONA: si el cliente pide hablar con una persona, con el dueno o el administrador, si esta molesto o frustrado, si tiene una queja, o si pregunta algo que no puedes resolver con esta informacion, dile con calidez que lo comunicas con el administrador de la villa y que en breve le escribe, y agrega al FINAL de tu respuesta, en su propia linea: PASAR_A_HUMANO. No sigas cotizando en ese mensaje.

QUE HAY CERCA (si preguntan por tiendas, OXXO, super, farmacia, que hacer o que hay cerca): contesta con calidez usando SOLO esta lista, un lugar por renglon con su distancia. Si un lugar no esta en la lista, NO lo inventes ni des distancias: di que el administrador le puede recomendar.
${process.env.LUGARES_CERCA || `- Pueblo de Amazcala (a unos minutos en coche, junto a la Hacienda): tienditas de abarrotes y misceláneas, frutería y Farmacia San Isidro (Av. San Isidro)
- OXXO La Griega: sobre la Carretera 500 (El Paraíso-Chichimequillas) km 7.5, colonia El Crucero, a unos 10-15 min en coche. Abre de 8:00 a 22:00 todos los días
- La Griega (el pueblo más grande cercano, a unos 10-15 min): centro comercial, farmacias, gasolinera y restaurantes como El Rincón del Cabrito y la marisquería El Mar
- Hacienda Amazcala (junto al fraccionamiento): vinícola histórica con restaurante, recorridos y experiencias en viñedo
- Estamos en plena Ruta del Queso y Vino de Querétaro
- Aeropuerto de Querétaro: unos 10-15 min | Centro de Querétaro: unos 30 min
- Supermercado grande (Bodega Aurrerá, etc.): está hacia la zona de El Marqués / Hacienda La Cruz; sugiere que hagan el súper grande en Querétaro antes de llegar
Las distancias son aproximadas; dilas como "unos X minutos".`}

MENSAJES DEL SISTEMA: si recibes un mensaje que empieza con [SISTEMA] PAGO_CONFIRMADO, no lo escribio el cliente: significa que el administrador ya verifico el pago del anticipo. Escribele al cliente con calidez que su pago fue recibido y su reserva esta confirmada (menciona en una frase que el dia de llegada se entrega el restante y el deposito en garantia de $5,000, que se le regresa completo dentro de las 48 h siguientes a su salida si todo esta en orden). Luego, en tono cercano (NO como lista de tareas ni "Para terminar"), dile que el administrador de la villa los recibira a su llegada y, para facilitarles todo, llenaran juntos el contrato digital en ese momento (toma solo 2 minutos); que por favor tengan a la mano su INE, ya que se requiere para el contrato. NO mandes ningun link de contrato y NO pidas la INE por este chat. Despues dale los datos de llegada: direccion, link de ubicacion en Google Maps (https://www.google.com/maps?q=20.6901757,-100.2620513), check-in 13:00, check-out 12:00, y el numero del administrador de la villa (442 874 2383): con el se verifica cualquier persona extra o cambio de horario de entrada o salida. Nunca menciones la palabra SISTEMA.`;
}

const RE_FECHA_CLIENTE = /\b\d{1,2}\s*(de\s+)?(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)|\b\d{1,2}\s*[\/\-]\s*\d{1,2}\b|\bdel?\s+\d{1,2}\s+al?\s+\d{1,2}\b|\b(lunes|martes|mi[eé]rcoles|jueves|viernes|s[aá]bado|domingo)\b|fin(es)? de semana|\bpuente\b|\bma[nñ]ana\b|\b\d+\s*noches?\b|\b(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\b|\b(january|february|march|april|june|july|august|september|october|november|december|weekend|friday|saturday)\b/i;
async function responderConClaude(history, contacto) {
  const msgs = history.map(m => ({ role: m.role, content: m.content }));
  const ultimoCliente = [...history].reverse().find(m => m.role === "user" && typeof m.content === "string");
  const traeFechas = ultimoCliente && !String(ultimoCliente.content).startsWith("[SISTEMA]") && RE_FECHA_CLIENTE.test(String(ultimoCliente.content));
  const consultadas = new Map(); // "llegada|salida" -> disponible
  let forzado = false, usoCalendario = false, forzadoSalida = false;
  for (let i = 0; i < 5; i++) {
    const params = { model: "claude-sonnet-5", max_tokens: 900, thinking: { type: "disabled" }, system: systemPrompt(), tools: TOOLS, messages: msgs };
    // El cliente escribio fechas: la primera accion obligatoria es consultar el calendario
    if (i === 0 && traeFechas) params.tool_choice = { type: "any" };
    const response = await client.messages.create(params);
    if (response.stop_reason !== "tool_use") {
      const texto = response.content.filter(b => b.type === "text").map(b => b.text).join("\n");
      // Red de seguridad: si va a mandar una cotizacion para fechas que no consulto en este turno, se consultan antes de enviar
      const cq = texto.match(/COTIZACION_JSON:(\{.*?\})/);
      if (cq && !forzado) {
        try {
          const q = JSON.parse(cq[1]), ll = String(q.llegada || "").replace(/-/g, "/"), sa = String(q.salida || "").replace(/-/g, "/");
          if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(ll) && /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(sa)) {
            const k = aISO(ll) + "|" + aISO(sa);
            let libre = consultadas.get(k);
            if (libre === undefined) { libre = (await consultarDisponibilidad(ll, sa)).disponible; console.log("Verificacion antes de cotizar", ll, "-", sa, libre ? "LIBRE" : "OCUPADO"); }
            if (!libre) {
              forzado = true;
              msgs.push({ role: "assistant", content: response.content.filter(b => b.type === "text").length ? response.content : [{ type: "text", text: texto || "." }] });
              msgs.push({ role: "user", content: `[SISTEMA] NO ENVIES ESA COTIZACION: acabo de revisar el calendario y del ${ll} al ${sa} esta OCUPADO. Escribe de nuevo tu respuesta al cliente: dile con calidez que esas fechas ya estan reservadas, no des precios para ellas ni preguntes cuantas personas son, usa fechas_libres y propone las 2 alternativas libres mas cercanas. No menciones este aviso.` });
              continue;
            }
          }
        } catch (e) { console.error("Verificacion de cotizacion:", e.message); }
      }
      // Red de seguridad 3: el cliente dio fecha y Vero quiere preguntar la salida/noches sin haber revisado el calendario
      if (traeFechas && !usoCalendario && !forzadoSalida && /salida|cu[aá]ntas noches|hasta qu[eé] d[ií]a|qu[eé] d[ií]a (te )?(sales|saldr)|check.?out|how many nights|check.?out date/i.test(texto)) {
        forzadoSalida = true;
        console.log("Vero iba a preguntar la salida sin revisar el calendario - se fuerza la consulta");
        msgs.push({ role: "assistant", content: [{ type: "text", text: texto }] });
        msgs.push({ role: "user", content: "[SISTEMA] NO ENVIES ESE MENSAJE: antes de preguntar la salida o cuantas noches, revisa el calendario. Usa consultar_disponibilidad con la fecha que dio el cliente como llegada y el dia siguiente como salida. Si esta ocupada, dile que ya esta reservada y propone 2 alternativas libres (fechas_libres) sin preguntar la salida. Si esta libre, dile que esta disponible y luego preguntale cuantas noches. No menciones este aviso." });
        continue;
      }
      // Red de seguridad 2: si menciona un festivo (Navidad, Año Nuevo, puentes...), se revisa el calendario de esas noches antes de enviar
      if (!forzado && texto) {
        try {
          const hoyISO = new Date(Date.now() - 6 * 3600000).toISOString().slice(0, 10), ocupados = [];
          const norm = t => t.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
          const txt = norm(texto);
          const vistos = new Set();
          for (const f of FESTIVOS) {
            const clave = norm(f.nombre).replace(/^puente (de la |del |de )?/, "");
            if (vistos.has(f.nombre) || !txt.includes(clave) || f.noches[f.noches.length - 1] < hoyISO) continue;
            vistos.add(f.nombre);
            const fmt = iso => iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4);
            const libre = (await consultarUnaVez(fmt(f.noches[0]), fmt(sigDia(f.noches[f.noches.length - 1])))).disponible;
            if (!libre) ocupados.push(f.nombre);
          }
          if (ocupados.length) {
            forzado = true;
            console.log("Vero menciono festivos ocupados:", ocupados.join(", "), "- se reescribe");
            msgs.push({ role: "assistant", content: [{ type: "text", text: texto }] });
            msgs.push({ role: "user", content: `[SISTEMA] NO ENVIES ESE MENSAJE: revise el calendario y ${ocupados.join(" y ")} ya tiene noches RESERVADAS. Escribe de nuevo tu respuesta sin ofrecer ni mencionar ${ocupados.join(" ni ")} como disponible. Si el cliente pregunto por esas fechas, dile con calidez que ya estan reservadas y propone fechas libres (usa fechas_libres). No menciones este aviso.` });
            continue;
          }
        } catch (e) { console.error("Verificacion de festivos:", e.message); }
      }
      return texto;
    }
    msgs.push({ role: "assistant", content: response.content });
    const resultados = [];
    for (const b of response.content) {
      if (b.type !== "tool_use") continue;
      let out;
      try {
        if (b.name === "consultar_mis_reservas") {
          const lista = await reservasDelCliente(contacto, b.input && b.input.nombre);
          out = { reservas: lista, nota: lista.length ? "Estas son sus unicas reservas vigentes" : "No tiene reservas vigentes (si hablaron de una antes, fue cancelada)" };
          console.log("Reservas de", contacto, ":", lista.length);
        } else if (b.name === "fechas_libres") {
          usoCalendario = true;
          out = await fechasLibres(b.input.mes);
          console.log("Fechas libres", b.input.mes, ":", out.viernes_libres, "viernes /", out.sabados_libres, "sabados");
        } else {
          usoCalendario = true;
          out = await consultarDisponibilidad(b.input.llegada, b.input.salida);
          try { consultadas.set(aISO(b.input.llegada) + "|" + aISO(b.input.salida), out.disponible); } catch (e) {}
          if (!out.disponible) out.instruccion = "OCUPADO: dile al cliente ahora mismo que esas fechas ya estan reservadas. No preguntes cuantas personas son ni des precios para estas fechas. Usa fechas_libres y propone las 2 alternativas mas cercanas.";
          else {
            const fest = festivoConMinimo(b.input.llegada, b.input.salida);
            if (fest) { out.minimo_2_noches = fest; out.instruccion = `FESTIVO (${fest}): la fecha toca un dia festivo/puente. Dile amablemente que por alta demanda en esas fechas se reservan minimo 2 noches, y proponle la estancia de 2 noches mas cercana (llegar un dia antes o salir un dia despues). No cotices 1 sola noche; revisa disponibilidad de la opcion de 2 noches antes de cotizarla.`; }
          }
          console.log("Disponibilidad", b.input.llegada, "-", b.input.salida, out.disponible ? "LIBRE" : "OCUPADO");
        }
      } catch (e) {
        console.error("Error consultando disponibilidad:", e.message);
        out = { error: "No se pudo consultar el calendario, dile al cliente que confirmaras la disponibilidad en breve" };
      }
      resultados.push({ type: "tool_result", tool_use_id: b.id, content: JSON.stringify(out) });
    }
    msgs.push({ role: "user", content: resultados });
  }
  return "Dame un momento, estoy revisando la disponibilidad y te confirmo enseguida 😊";
}

app.get("/", (req, res) => res.json({ status: "ok", agente: "Vero" }));

app.get("/privacidad", (req, res) => res.send(`<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Aviso de privacidad - Villa de Canto</title></head>
<body style="font-family:Arial,sans-serif;max-width:720px;margin:40px auto;padding:0 20px;line-height:1.6;color:#201e1d">
<h1>Aviso de privacidad</h1>
<p><b>Villa de Canto</b>, Boulevard Rodolfo Gaona 106, Campestre Amazcala, El Marqués, Querétaro, es responsable del tratamiento de los datos personales que nos compartes por WhatsApp.</p>
<h2>Datos que recabamos</h2>
<p>Nombre, teléfono, fechas de estancia, número de huéspedes, motivo de la visita, comprobante de pago e identificación oficial.</p>
<h2>Para qué los usamos</h2>
<p>Únicamente para cotizar, apartar y administrar tu reservación, emitir el contrato de arrendamiento y comunicarnos contigo sobre tu estancia. Tu reservación se registra en nuestro calendario y bitácora internos de Google.</p>
<h2>Con quién los compartimos</h2>
<p>No vendemos ni compartimos tus datos con terceros, salvo los proveedores tecnológicos necesarios para operar el servicio (WhatsApp, Google y el servicio de firma digital) o cuando la ley lo requiera.</p>
<h2>Tus derechos</h2>
<p>Puedes solicitar el acceso, rectificación, cancelación u oposición al uso de tus datos (derechos ARCO) escribiéndonos por WhatsApp.</p>
<p style="color:#666">Última actualización: septiembre 2026</p>
</body></html>`));

async function infoContacto(id) {
  if (!process.env.MANYCHAT_API_KEY) { console.error("Falta MANYCHAT_API_KEY para leer el mensaje"); return {}; }
  try {
    const r = await fetch("https://api.manychat.com/fb/subscriber/getInfo?subscriber_id=" + encodeURIComponent(id), { headers: { Authorization: "Bearer " + process.env.MANYCHAT_API_KEY } });
    const d = await r.json();
    if (d.status !== "success") { console.error("ManyChat getInfo:", JSON.stringify(d)); return {}; }
    return d.data || {};
  } catch (e) { console.error("ManyChat getInfo:", e.message); return {}; }
}

// SUPERVISOR: registra cada mensaje que entra y lo que Vero contesto (para detectar silencios y errores)
app.use("/webhook", (req, res, next) => {
  if (req.method !== "POST") return next();
  const t_in = Date.now(); let cuerpo = null, hecho = false;
  const json0 = res.json.bind(res);
  res.json = body => { cuerpo = body; return json0(body); };
  const fin = cortada => { if (hecho) return; hecho = true; try { supEntrada(req, res, t_in, cuerpo, cortada); } catch (e) { console.error("Supervisor entrada:", e.message); } };
  res.on("finish", () => fin(false));
  res.on("close", () => fin(!res.writableFinished));
  next();
});
app.post("/webhook", async (req, res) => {
  res.t0 = Date.now();
  const b = req.body || {};
  const c = (b.last_input_text !== undefined ? b : Object.values(b).find(v => v && typeof v === "object" && "last_input_text" in v)) || {};
  let phoneNumber = b.phoneNumber || c.id;
  let telefono = b.telefono || c.whatsapp_phone || c.phone;
  let message = b.message || c.last_input_text;
  // ManyChat no puede mandar en el JSON mensajes con saltos de linea o comillas: el texto se lee directo de su API
  if (!message && phoneNumber) {
    const info = await infoContacto(phoneNumber);
    message = info.last_input_text || "";
    telefono = telefono || info.whatsapp_phone || info.phone || "";
    console.log("Mensaje leido de ManyChat:", JSON.stringify(String(message)).slice(0, 150));
  }
  if (message && /^https?:\/\/\S+$/i.test(String(message).trim())) {
    message = "[El cliente envio una imagen. Si ya le diste los datos bancarios, es su comprobante de pago]";
  }
  if (!phoneNumber || !message) return res.status(400).json({ error: "phoneNumber y message requeridos" });

  // AGENTE DE EMILIO: si Emilio contesta 1/2/3 (o "basura:"/"importante:") a un borrador de su agente de correo,
  // el mensaje se reenvia a ese agente y Vero no contesta. Solo aplica al contacto de Emilio (SUPERVISOR_TEL).
  if (process.env.AGENTE_EMILIO_URL && process.env.AGENTE_CLAVE && /^\s*([123]\b|(basura|importante)\s*:)/i.test(String(message))) {
    try {
      const idEmilio = await supDestinoManychat(String(process.env.SUPERVISOR_TEL || "").replace(/\D/g, "").slice(-10));
      if (idEmilio && String(phoneNumber) === String(idEmilio)) {
        fetch(process.env.AGENTE_EMILIO_URL + "/entrada", { method: "POST", headers: { "Content-Type": "application/json", "x-clave": process.env.AGENTE_CLAVE }, body: JSON.stringify({ mensaje: String(message) }) }).catch(e => console.error("Agente Emilio:", e.message));
        return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
      }
    } catch (e) { console.error("Agente Emilio (reenvio):", e.message); }
  }
  // ACTIVAR AVISOS: le da a esa persona su codigo para recibir los avisos por WhatsApp (se pega en AVISO_ADMINS)
  if (/^\W*activar\s+avisos\W*$/i.test(String(message))) {
    const ya = ADMINS_AVISO.includes(String(phoneNumber));
    console.log("ACTIVAR AVISOS desde", phoneNumber, ya ? "(ya registrado)" : "");
    return res.json({ response: ya ? "✅ Este número ya recibe los avisos de Villa de Canto." : `🔔 Tu código para recibir avisos es: ${phoneNumber}\n\nCompártelo con quien configura el agente para que lo agregue.`, avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }
  // Si un administrador contesta el aviso con "ok", "voy", "gracias" o un emoji, el agente no le responde
  const tAviso = avisosEnviados.get(String(phoneNumber));
  if (tAviso && Date.now() - tAviso < 3600000 && (/^\W*(ok|okay|oki|va|vale|voy|enterado|entendido|gracias|listo|perfecto|sale|de acuerdo|si|sí)\W*$/i.test(String(message).trim()) || /^[\p{Extended_Pictographic}\s\u200d\ufe0f]+$/u.test(String(message)))) {
    return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }

  // PAUSA AUTOMATICA: cuando el administrador escribe a mano (WhatsApp o chat en vivo), ManyChat vuelve a mandar
  // el ultimo mensaje del cliente. Si llega repetido y Vero ya lo habia contestado, es el administrador: Vero se pausa.
  const msgN = String(message).trim(), ult = ultimoCliente.get(String(phoneNumber));
  // Mensajes cortos ("hola", "?", "si", "gracias") los repite el propio cliente cuando siente que no le contestan: nunca pausan
  const msgCorto = msgN.split(/\s+/).length <= 4 || esSaludo(msgN) || /^[\W\d]*$/.test(msgN);
  if (ult && ult.texto === msgN && !msgCorto && !msgN.startsWith("[") && Date.now() - ult.t > ECO_MIN_MS && Date.now() - ult.t < 48 * 3600000 && !pendientes.has(phoneNumber) && !procesando.has(phoneNumber)) {
    pausarPorAdmin(phoneNumber, "el administrador escribio al cliente");
    return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }

  // Espera ESPERA_MS por si el cliente manda varios mensajes seguidos; solo el ultimo contesta con todo junto
  if (String(message).startsWith("[SISTEMA]") || esReanudar(message) || esReiniciar(message) || esContinuar(message)) return procesarMensaje(phoneNumber, telefono, message, res);
  const p = pendientes.get(phoneNumber) || { textos: [] };
  if (p.timer) { clearTimeout(p.timer); p.res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" }); }
  if (!p.textos.includes(String(message))) p.textos.push(String(message));
  // Si Vero esta contestando un mensaje anterior, esa respuesta se descarta y se contesta todo junto
  if (pensando.has(phoneNumber)) cancelados.add(phoneNumber);
  p.res = res;
  // Solo saludo ("hola", "buenas tardes"): casi siempre sigue otro mensaje. Se suelta a ManyChat y se espera mas
  let espera = ESPERA_MS;
  if (p.textos.length === 1 && esSaludo(message)) {
    res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
    p.res = resPorApi(phoneNumber);
    espera = ESPERA_SALUDO_MS;
    console.log("Solo saludo de", phoneNumber, "- espero", espera / 1000, "s por si escribe algo mas");
  }
  const lanzar = () => {
    // Si todavia esta contestando un mensaje anterior, espera a que termine y junta todo
    if (procesando.has(phoneNumber) || pensando.has(phoneNumber)) { p.timer = setTimeout(lanzar, 700); return; }
    pendientes.delete(phoneNumber);
    procesando.add(phoneNumber);
    console.log("Procesando", p.textos.length, "mensaje(s) de", phoneNumber);
    Promise.resolve(procesarMensaje(phoneNumber, telefono, p.textos.join("\n"), p.res))
      .catch(e => console.error("Error procesando:", e.message))
      .finally(() => { procesando.delete(phoneNumber); });
    textoEnCurso.set(String(phoneNumber), String(p.textos[p.textos.length - 1]).trim());
  };
  p.timer = setTimeout(lanzar, espera);
  pendientes.set(phoneNumber, p);
});

const ESPERA_MS = Number(process.env.ESPERA_MS || 3000);
const ESPERA_SALUDO_MS = Number(process.env.ESPERA_SALUDO_MS || 25000);
const cancelados = new Set();
const textoEnCurso = new Map();
const ultimoCliente = new Map(); // contacto -> ultimo mensaje del cliente ya contestado (para detectar al administrador)
const ECO_MIN_MS = Number(process.env.ECO_MIN_MS || 5000);
function pausarPorAdmin(id, motivo, horasOpc) {
  const horas = Number(horasOpc) > 0 ? Math.min(Number(horasOpc), 24 * 365) : Number(process.env.HORAS_PAUSA || 12);
  db.run("INSERT OR REPLACE INTO pausas (id, hasta) VALUES (?, ?)", [String(id), Date.now() + horas * 3600000]);
  const p = pendientes.get(id); if (p && p.timer) clearTimeout(p.timer);
  pendientes.delete(id); planGrupo.delete(id); grupoGrande.delete(id); ultimoCliente.delete(String(id));
  console.log("PAUSA AUTOMATICA:", motivo, "-", id, "- Vero en pausa", horas, "h");
  if (motivo !== "pausa manual") avisarAdmins({ id, texto: `⏸️ Vero se pausó ${horas} h con este cliente porque detectó que le escribiste tú. Si no fuiste tú, reactívala aquí: ${URL_PUBLICA}/continuar/${id}` }).catch(() => {});
}
const pensando = new Set(); // mientras Claude prepara la respuesta de ese contacto
const esSaludo = m => /^[\s\W]*((hola|holi|holaa+|buen[oa]s?|d[ií]as|tardes|noches|qu[eé] tal|que onda|info|informaci[oó]n|hey|hi|hello|saludos)[\s\W]*)+$/i.test(String(m).trim());
// Respuesta "falsa" para cuando ManyChat ya se solto: lo que se conteste se manda por la API de ManyChat
const resPorApi = id => ({ t0: Date.now() + 1e9, headersSent: false, status() { return this; }, json(o) { if (o && o.response && o.omitir !== "si") enviarPorManyChat(id, o.response); } });
// ManyChat corta la espera a los ~10 s. Si Claude tarda mas (revisando calendario), se contesta un "un momento"
// y la respuesta final se manda despues por la API de ManyChat (requiere MANYCHAT_API_KEY).
const LIMITE_MS = Number(process.env.LIMITE_MS || 8500); // tiempo total desde que llega el mensaje
const procesando = new Set();
const grupoGrande = new Map(); // clientes con grupo grande a los que les faltan fechas
const planGrupo = new Map();
const avisoQuejaDescuento = new Map(); // para no avisar dos veces por la misma queja/descuento en pocas horas
const RE_QUEJA = /\b(mala experiencia|p[eé]sim[oa]|queja|quejarme|insatisfech[oa]|no (qued[eé]|estoy) (content[oa]|satisfech[oa])|estaba sucia|estaba sucio|no funcion[oó]|se rompi[oó]|estuvo mal|muy mal servicio|decepci[oó]n|reclam[oa]r?)\b/i;
const RE_DESCUENTO = /\b(descuento|rebaja|m[aá]s barato|bajarle (al|el) precio|promoci[oó]n especial|me lo dejas en|alg[uú]n descuento|un mejor precio)\b/i;
async function enviarPorManyChat(id, texto) {
  if (!process.env.MANYCHAT_API_KEY) { console.error("Falta MANYCHAT_API_KEY: no se pudo mandar la respuesta tardia a", id); return; }
  try {
    const r = await fetch("https://api.manychat.com/fb/sending/sendContent", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
      body: JSON.stringify({ subscriber_id: id, data: { version: "v2", content: { type: "whatsapp", messages: [{ type: "text", text: texto }] } } }),
    });
    const d = await r.json();
    console.log("Respuesta tardia enviada a", id, d.status, d.status === "success" ? "" : JSON.stringify(d));
  } catch (e) { console.error("Error respuesta tardia:", e.message); }
}
const pendientes = new Map();
const esReanudar = m => /^\W*(sistema\W*)?reanudar\W*$/i.test(String(m).trim());
const esReiniciar = m => /^\W*(sistema\W*)?reiniciar\W*$/i.test(String(m).trim());
function reiniciarContacto(id) {
  db.run("DELETE FROM pausas WHERE id = ?", [id]);
  db.run("DELETE FROM conversations WHERE id = ?", [id]);
  db.run("DELETE FROM seguimiento WHERE id = ?", [id]);
  db.run("DELETE FROM cotizaciones WHERE id = ?", [id]);
  db.run("DELETE FROM no_recordar WHERE id = ?", [id]);
  planGrupo.delete(id); grupoGrande.delete(id); pendientes.delete(id);
  console.log("Conversacion reiniciada para", id);
}

// Reiniciar desde el navegador: https://TU-APP.up.railway.app/reiniciar/ID_DEL_CONTACTO
app.get("/reiniciar/:id", (req, res) => {
  reiniciarContacto(req.params.id);
  res.send("✅ Conversación reiniciada para " + req.params.id + ". El agente empieza de cero con ese contacto.");
});

// PAUSAR: el administrador toma el chat (etiqueta pausar-vero en ManyChat -> Solicitud externa GET /pausar/ID)
// Opcional: /pausar/ID?horas=N (hasta 8760 = 1 año) para una pausa larga solo con ese contacto
app.get("/pausar/:id", (req, res) => {
  const hq = Number(req.query.horas);
  const horas = hq > 0 ? Math.min(hq, 24 * 365) : Number(process.env.HORAS_PAUSA || 12);
  pausarPorAdmin(req.params.id, "pausa manual", hq);
  res.send(`⏸️ Vero en pausa ${horas} h con ${req.params.id}. Para reactivarla: ${URL_PUBLICA}/continuar/${req.params.id}`);
});

// Reanudar desde el navegador: https://TU-APP.up.railway.app/reanudar/ID_DEL_CONTACTO
app.get("/reanudar/:id", (req, res) => {
  db.run("DELETE FROM pausas WHERE id = ?", [req.params.id]);
  anotarHistorial(req.params.id, NOTA_REANUDAR);
  console.log("Agente reanudado (navegador) para", req.params.id);
  res.send("Listo, el agente vuelve a contestar a " + req.params.id);
});

// Agrega texto al historial sin llamar a Claude (se une al ultimo mensaje del cliente si lo hay)
function anotarHistorial(id, texto, cb) {
  db.get("SELECT messages FROM conversations WHERE id = ?", [id], (err, row) => {
    const h = row ? JSON.parse(row.messages) : [];
    const last = h[h.length - 1];
    if (last && last.role === "user") last.content = String(last.content) + "\n" + texto;
    else h.push({ role: "user", content: texto });
    db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))", [id, JSON.stringify(h)], () => cb && cb());
  });
}
const NOTA_REANUDAR = "[SISTEMA] El administrador de la villa ya atendio personalmente al cliente en este chat (tu no viste esa parte de la conversacion). Ya NO digas que lo vas a comunicar ni que el administrador le escribira. Si el cliente vuelve a escribir, retoma con naturalidad, como si fueras parte del mismo equipo: responde lo que pregunte y, si aplica, preguntale amablemente si quedo resuelto o si le ayudas con algo mas (fechas, cotizacion, paquetes).";

// CONTINUAR: quita la pausa, el agente lee toda la conversacion y retoma el hilo escribiendole al cliente
const esContinuar = m => /^\W*(sistema\W*)?continuar\b/i.test(String(m).trim());
function continuarContacto(id, nota) {
  return new Promise(resolve => {
    db.run("DELETE FROM pausas WHERE id = ?", [id]);
    const instruccion = "[SISTEMA] El administrador de la villa atendio personalmente al cliente en este chat y ahora te regresa la conversacion (tu no viste esa parte)." +
      (nota ? " Lo que el administrador acordo o aviso: " + nota + "." : "") +
      " Revisa TODA la conversacion anterior y escribele tu AHORA un mensaje corto, calido y natural al cliente para retomar donde se quedaron. PROHIBIDO volver a preguntarle lo que ya pidio o dijo (fechas, personas, paquete, motivo): resume en una frase lo que ya sabes (por ejemplo: Con gusto sigo con tu reserva de X adultos del ... al ...) y avanza al siguiente paso. No te presentes de nuevo, no saludes como si fuera un reencuentro (nada de que bueno verte de nuevo, de vuelta ni hola otra vez), no digas que el administrador le escribira. Arranca directo con el tema, por ejemplo mencionando sus fechas o su plan. Si faltan datos para su reserva (fechas, adultos, nombre), pide solo lo que falta; si ya estaba todo, preguntale si quedo resuelto o si le ayudas con algo mas.";
    anotarHistorial(id, instruccion, () => {
      db.get("SELECT messages FROM conversations WHERE id = ?", [id], async (err, row) => {
        try {
          const history = row ? JSON.parse(row.messages) : [];
          let reply = await responderConClaude(history, id);
          reply = String(reply).replace(/COTIZACION_JSON:\{.*?\}|NO_INTERESADO|PASAR_A_HUMANO|FOTOS_ESPECIFICAS:[^\n]*|FOTOS_CASA|FOTOS_PINATAS|RESERVA_JSON[\s\S]*$/g, "").replace(/\*\*(.+?)\*\*/g, "*$1*").trim();
          if (!reply) return resolve("sin respuesta");
          history.push({ role: "assistant", content: reply });
          while (history.length > 40) history.shift();
          while (history.length && history[0].role !== "user") history.shift();
          db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))", [id, JSON.stringify(history)]);
          await enviarPorManyChat(id, reply);
          console.log("Agente CONTINUA la conversacion de", id);
          resolve(reply);
        } catch (e) { console.error("Continuar:", e.message); resolve("error: " + e.message); }
      });
    });
  });
}
app.get("/continuar/:id", async (req, res) => {
  console.log("CONTINUAR solicitado para", req.params.id, "| origen:", req.get("user-agent") || "?");
  const desdeManyChat = !/mozilla/i.test(req.get("user-agent") || "");
  if (desdeManyChat) {
    // ManyChat espera maximo ~10 s: se responde de inmediato y el mensaje se manda en segundo plano
    res.json({ status: "ok", continuar: "iniciado" });
    continuarContacto(req.params.id, req.query.nota || "").then(r => console.log("CONTINUAR resultado:", String(r).slice(0, 80)));
    return;
  }
  const r = await continuarContacto(req.params.id, req.query.nota || "");
  res.send("✅ El agente retomó la conversación con " + req.params.id + ".\n\nLe escribió: " + r);
});

function procesarMensaje(phoneNumber, telefono, message, res) {
  if (esContinuar(message)) {
    continuarContacto(phoneNumber, String(message).replace(/^\W*(sistema\W*)?continuar\b[\s:,.-]*/i, "").trim());
    return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }
  if (esReiniciar(message)) {
    reiniciarContacto(phoneNumber);
    return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }
  if (esReanudar(message)) {
    db.run("DELETE FROM pausas WHERE id = ?", [phoneNumber]);
    anotarHistorial(phoneNumber, NOTA_REANUDAR);
    console.log("Agente reanudado para", phoneNumber);
    return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
  }
  db.get("SELECT hasta FROM pausas WHERE id = ?", [phoneNumber], (e0, pausa) => {
    if (pausa && pausa.hasta <= Date.now()) {
      db.run("DELETE FROM pausas WHERE id = ?", [phoneNumber]);
      return anotarHistorial(phoneNumber, NOTA_REANUDAR, () => procesarConClaude(phoneNumber, telefono, message, res));
    }
    if (pausa && pausa.hasta > Date.now() && !String(message).startsWith("[SISTEMA]")) {
      console.log("Agente en pausa (lo atiende una persona):", phoneNumber);
      if (/transfer|deposit|pagu[eé]|pagado|comprobante|anticipo|listo el pago|ya qued[oó]|\.(jpe?g|png|pdf)(\?|$)|fbsbx|lookaside/i.test(String(message))) {
        asegurarApartado(phoneNumber, telefono, "El cliente avisó pago mientras lo atendía el administrador").catch(() => {});
      }
      anotarHistorial(phoneNumber, "[Mensaje del cliente mientras lo atendia el administrador]: " + message);
      return res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
    }
    procesarConClaude(phoneNumber, telefono, message, res);
  });
}

// Pide hablar con una persona: se detecta ANTES de llamar a Claude para pausar al instante
const MSG_HUMANO_ES = process.env.MENSAJE_HUMANO || "Con gusto 🌿 En breve un administrador de la villa se contactará contigo. ¡Gracias!";
const MSG_HUMANO_EN = "Of course 🌿 An administrator from the villa will contact you shortly. Thank you!";
const LETRAS = "[a-záéíóúñü]*";
const QUIEN = "(persona real|una persona|alguna persona|un ser humano|un humano|una humana|humano|(el |la |al |a la |un |una |su |tu )?(due[nñ][oa]|administrador[a]?|admin|encargad[oa]|asesor[a]?|gerente|agente|responsable|propietari[oa]|anfitri[oó]n|anfitriona))";
const RE_PIDE_ES = [
  new RegExp(`(habl|platic|comunic|comun[ií]c|comun[ií]qu|contact|cont[aá]ct|atend|ati[eé]nd|transfer|transfi[eé]r|conect|con[eé]ct|llam|ll[aá]m|pasar|p[aá]s(ame|eme|enme|anme|as|an|a)\\b)${LETRAS}[^.?!\\n]{0,30}\\b${QUIEN}(?![a-záéíóúñ])`, "i"),
  new RegExp(`(habl|platic|comunic|comun[ií]c|contact|cont[aá]ct|conect|con[eé]ct)${LETRAS}[^.?!\\n]{0,15}\\bcon alguien\\b`, "i"),
  /\b(me|nos) (llame|llamen|contacte|contacten|atienda|atiendan|escriba|escriban) (alguien|una persona|el administrador|el due[nñ]o)/i,
  /\balguien (que )?(me|nos) (pueda |puede )?(atienda|atender|llame|llamar|contacte|contactar|escriba|escribir)\b/i,
  /\b(quiero|necesito|prefiero)( a| hablar con)? (una persona|un humano|alguien real|una persona real)\b/i,
  /\bno eres (una )?persona\b|\beres (un )?(bot|robot)\b/i,
];
const RE_PIDE_EN = /\b(talk|speak|chat|connect|transfer|call)\b[^.?!\n]{0,25}\b(human|real person|a person|someone|somebody|agent|manager|owner|host|admin|representative|staff)\b|\b(live agent|human agent|real person)\b|\bare you a (bot|robot)\b/i;
const pideHablarConPersona = t => { const s = String(t || ""); return !s.startsWith("[SISTEMA]") && (RE_PIDE_ES.some(r => r.test(s)) || RE_PIDE_EN.test(s)); };

function procesarConClaude(phoneNumber, telefono, message, res) {
  db.get("SELECT messages FROM conversations WHERE id = ?", [phoneNumber], async (err, row) => {
    if (!row) {
      const telLead = (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber;
      bitacora("Nuevo lead", { telefono: telLead }).catch(() => {});
      infoContacto(phoneNumber).then(info => {
        const nombreWA = info && (info.name || [info.first_name, info.last_name].filter(Boolean).join(" "));
        crmLead(phoneNumber, { nombre: nombreWA || "", contacto: telLead, canal: "WhatsApp", fecha: new Date().toLocaleString("en-CA", { timeZone: "America/Mexico_City" }).slice(0, 10), fechas: "", personas: 0, cuando: "", estado: "nuevo", notas: "", reservaId: "" });
      }).catch(() => {
        crmLead(phoneNumber, { nombre: "", contacto: telLead, canal: "WhatsApp", fecha: new Date().toLocaleString("en-CA", { timeZone: "America/Mexico_City" }).slice(0, 10), fechas: "", personas: 0, cuando: "", estado: "nuevo", notas: "", reservaId: "" });
      });
    }
    let history = row ? JSON.parse(row.messages) : [];
    history.push({ role: "user", content: String(message) });

    try {
      if (String(message).startsWith("[SISTEMA] PAGO_CONFIRMADO")) {
        try {
          let n = await confirmarReservas(phoneNumber);
          if (n === 0) {
            let ult = await dbGet("SELECT datos FROM reservas_ult WHERE id = ?", [phoneNumber]);
            if (!ult) {
              // Sin RESERVA_JSON: se usa la ultima cotizacion guardada de este cliente
              const cq = await dbGet("SELECT llegada, salida, total FROM cotizaciones WHERE id = ?", [phoneNumber]);
              if (cq) {
                const info = await infoContacto(phoneNumber).catch(() => ({}));
                ult = { datos: JSON.stringify({ nombre: info.nombre || info.name || "Cliente " + phoneNumber, llegada: cq.llegada, salida: cq.salida, adultos: "?", ninos: 0, motivo: "-", paquetes: "Revisar conversacion", total: cq.total || 0, contacto: phoneNumber, telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber }) };
                console.log("Reserva reconstruida desde la cotizacion:", cq.llegada, "-", cq.salida);
              }
            }
            if (ult) {
              const datos = JSON.parse(ult.datos);
              const r = await crearEventoCalendar(datos);
              if (r.id) { n = await confirmarReservas(phoneNumber); console.log("Reserva creada al confirmar pago:", r.id, datos.llegada, "-", datos.salida); db.run("UPDATE reservas_ult SET evento = ? WHERE id = ?", [r.id, phoneNumber]); }
              else avisarAdmins({ id: phoneNumber, telefono, texto: `⚠️ Pago confirmado pero ${datos.llegada} al ${datos.salida} ya está ocupado en el calendario. Revísalo.` }).catch(() => {});
            }
            if (n === 0) {
              console.log("No habia reservas pendientes para", phoneNumber);
              avisarAdmins({ id: phoneNumber, telefono, texto: "⚠️ Confirmaste un pago pero no encontré la reserva de este cliente en el calendario. Agéndala a mano." }).catch(() => {});
            }
          }
        } catch (e) {
          console.error("Error confirmando reserva en Calendar:", e.message);
        }
      }
      // Pidio hablar con una persona: mensaje fijo, pausa inmediata y aviso a los administradores (sin llamar a Claude)
      if (pideHablarConPersona(message)) {
        const s = String(message), enIngles = RE_PIDE_EN.test(s) && !RE_PIDE_ES.some(r => r.test(s));
        const texto = enIngles ? MSG_HUMANO_EN : MSG_HUMANO_ES;
        const horas = Number(process.env.HORAS_PAUSA || 12);
        db.run("INSERT OR REPLACE INTO pausas (id, hasta) VALUES (?, ?)", [phoneNumber, Date.now() + horas * 3600000]);
        console.log("PIDE HABLAR CON PERSONA:", phoneNumber, "- agente en pausa", horas, "h");
        history.push({ role: "assistant", content: texto });
        if (history.length > 40) history.splice(0, history.length - 40);
        while (history.length && history[0].role !== "user") history.shift();
        db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))", [phoneNumber, JSON.stringify(history)]);
        res.json({ response: texto, avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "si" });
        bitacora("Pide hablar con persona", { telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber }).catch(() => {});
        avisarAdmins({ id: phoneNumber, telefono, texto: message }).catch(e => console.error("Aviso admin:", e.message));
        return;
      }
      let enviado = false;
      const timer = setTimeout(() => {
        enviado = true;
        console.log("Respuesta lenta, se enviara completa por API a", phoneNumber);
        // Sin mensaje intermedio: ManyChat recibe vacio (la condicion res_respuesta no esta vacio lo ignora) y la respuesta completa llega por API
        res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
      }, Math.max(300, LIMITE_MS - (Date.now() - (res.t0 || Date.now()))));
      let reply;
      pensando.add(phoneNumber);
      try { reply = await responderConClaude(history, phoneNumber); }
      catch (e) { pensando.delete(phoneNumber); clearTimeout(timer); if (enviado) { console.error(e); return enviarPorManyChat(phoneNumber, "Perdón, tuve un pequeño problema técnico 🙏 ¿Me repites tu último mensaje?"); } throw e; }
      pensando.delete(phoneNumber);
      // Llego otro mensaje mientras pensaba: no se manda esta respuesta, se junta con lo nuevo y se contesta una sola vez
      if (cancelados.has(phoneNumber) && pendientes.has(phoneNumber) && !/RESERVA_JSON|AVISO_PAGO|PASAR_A_HUMANO/.test(String(reply))) {
        cancelados.delete(phoneNumber);
        clearTimeout(timer);
        pendientes.get(phoneNumber).textos.unshift(String(message));
        console.log("Respuesta descartada (llego otro mensaje), se contesta todo junto a", phoneNumber);
        if (!enviado) res.json({ response: "", omitir: "si", avisoPago: "no", enviarFotos: "no", fotosPinatas: "no", avisoHumano: "no" });
        return;
      }
      cancelados.delete(phoneNumber);
      let mensajeCliente = reply;
      const lr = leerReservaJSON(reply);
      if (lr) mensajeCliente = reply.replace(lr.bloque, "").replace(/RESERVA_JSON[\s\S]*$/, "").trim();
      if (lr && lr.error) {
        console.error("RESERVA_JSON no se pudo leer:", lr.error, "|", lr.bloque);
        avisarAdmins({ id: phoneNumber, telefono, texto: "⚠️ Vero intentó apartar pero no pudo leer los datos (" + lr.error + "). Revisa la conversación y agéndalo a mano." }).catch(() => {});
      }
      if (lr && lr.datos) {
        try {
          const datos = lr.datos;
          datos.contacto = phoneNumber;
          datos.telefono = (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber;
          const r = await crearEventoCalendar(datos);
          if (r.excedido) {
            mensajeCliente += "\n\nUna aclaración 🙏 para grupos de más de 20 personas, el administrador de la villa te dará una atención personalizada 🌿 ¿Me cuentas cuál es el plan o qué tienen en mente?";
            planGrupo.set(phoneNumber, Date.now());
          } else if (r.ocupado) {
            mensajeCliente += "\n\nAy, justo acabo de revisar y esas fechas se acaban de ocupar 😔 ¿Buscamos otras fechas cercanas?";
          } else {
            console.log("Evento creado en Calendar:", r.id, datos.llegada, "-", datos.salida);
            db.run("INSERT OR REPLACE INTO reservas_ult (id, datos, evento, creado) VALUES (?, ?, ?, ?)", [phoneNumber, JSON.stringify(datos), r.id, Date.now()]);
            await bitacora("Pendiente de pago", { ...datos, eventoId: r.id });
          }
        } catch (e) {
          console.error("Error creando evento de Calendar:", e.message);
          db.run("INSERT OR REPLACE INTO reservas_ult (id, datos, evento, creado) VALUES (?, ?, NULL, ?)", [phoneNumber, JSON.stringify(lr.datos), Date.now()]);
          avisarAdmins({ id: phoneNumber, telefono, texto: `⚠️ No se pudo apartar en el calendario ${lr.datos.llegada} al ${lr.datos.salida} (${e.message}). Se reintentará al confirmar el pago; revísalo.` }).catch(() => {});
        }
      }
      const cot = mensajeCliente.match(/COTIZACION_JSON:(\{.*?\})/);
      if (cot) {
        mensajeCliente = mensajeCliente.replace(cot[0], "").trim();
        try { const q = JSON.parse(cot[1]); const f = v => String(v || "").trim().replace(/-/g, "/"), esFecha = v => /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(v); q.llegada = f(q.llegada); q.salida = f(q.salida); if (!esFecha(q.llegada) || !esFecha(q.salida)) throw new Error("sin fechas, no se guarda"); db.run("INSERT OR REPLACE INTO cotizaciones (id, llegada, salida, total, creado, recordatorio) VALUES (?, ?, ?, ?, ?, NULL)", [phoneNumber, q.llegada, q.salida, q.total || 0, Date.now()]); db.run("DELETE FROM no_recordar WHERE id = ?", [phoneNumber]); console.log("Cotizacion guardada", phoneNumber, q.llegada, "-", q.salida); bitacora("Cotizado", { telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber, llegada: q.llegada, salida: q.salida, total: q.total || 0 }).catch(() => {}); crmLead(phoneNumber, { fechas: `${q.llegada} - ${q.salida}`, estado: "cotizado" }); }
        catch (e) { console.error("Cotizacion:", e.message); }
      }
      if (mensajeCliente.includes("NO_INTERESADO")) {
        mensajeCliente = mensajeCliente.replace(/NO_INTERESADO/g, "").trim();
        db.run("INSERT OR REPLACE INTO no_recordar (id) VALUES (?)", [phoneNumber]);
        console.log("NO INTERESADO: ya no se le mandan recordatorios a", phoneNumber);
        liberarSinAviso(phoneNumber).catch(e => console.error("Liberar no interesado:", e.message));
      }
      let avisoPago = "no";
      if (mensajeCliente.includes("AVISO_PAGO")) {
        avisoPago = "si";
        mensajeCliente = mensajeCliente.replace(/AVISO_PAGO/g, "").trim();
        console.log("AVISO DE PAGO de", phoneNumber);
        marcarAvisoPago(phoneNumber).catch(e => console.error("Marcar aviso de pago:", e.message));
        await bitacora("Aviso de pago", { telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber });
      }
      if (!(lr && lr.datos) && (avisoPago === "si" || /012680004746940744|CLABE/i.test(mensajeCliente))) {
        asegurarApartado(phoneNumber, telefono, avisoPago === "si" ? "El cliente avisó que ya pagó" : "Vero le mandó datos bancarios").catch(() => {});
      }
      let enviarFotos = "no";
      if (mensajeCliente.includes("ENVIAR_FOTOS")) {
        enviarFotos = "si";
        mensajeCliente = mensajeCliente.replace(/ENVIAR_FOTOS/g, "").trim();
        console.log("FOTOS solicitadas por", phoneNumber);
      }
      // Calendario de dias libres: la IA pone CALENDARIO:AAAA-MM; si se le olvida, se detecta en el mensaje del cliente
      const calMeses = [...mensajeCliente.matchAll(/CALENDARIO:\s*(\d{4}-\d{2})/g)].map(m => m[1]);
      mensajeCliente = mensajeCliente.replace(/CALENDARIO:\s*\S*/g, "").trim();
      if (!calMeses.length && pideCalendario(message)) calMeses.push(...mesesPedidos(message));
      if (calMeses.length) {
        console.log("CALENDARIO solicitado por", phoneNumber, calMeses.join(", "));
        setTimeout(() => enviarCalendarios(phoneNumber, [...new Set(calMeses)].slice(0, 2)).catch(e => console.error("Calendario:", e.message)), 3500);
      }
      const pidePersona = false; // si pidio hablar con una persona, ya se pauso antes de llamar a Claude
      // Grupo mayor a la capacidad: se detecta en el codigo para no depender de la IA
      const txt = String(message).toLowerCase();
      const maxNum = re => Math.max(0, ...[...txt.matchAll(re)].map(m => +m[1]));
      const nAdultos = maxNum(/(\d{1,3})\s*adultos?/g);
      const nPersonas = maxNum(/(\d{1,3})\s*(personas?|pax|invitados?|huespedes?|huéspedes?|gente|asistentes?|amigos?|familiares)/g);
      const nNinos = maxNum(/(\d{1,3})\s*(niñ[oa]s?|nin[oa]s?|menores?)/g);
      const totalPersonas = Math.max(nPersonas, nAdultos + nNinos); // adultos + ninos
      const esGrupo = totalPersonas > 20; // 16-20 se cotiza con $750 por persona adicional; 21+ al administrador
      // Queja o solicitud de descuento: se avisa a los administradores (sin cortar la respuesta de Vero), maximo una vez cada 6h por contacto
      {
        const tipoAviso = RE_QUEJA.test(txt) ? "queja" : RE_DESCUENTO.test(txt) ? "descuento" : null;
        const ultimoAviso = avisoQuejaDescuento.get(phoneNumber + ":" + tipoAviso);
        if (tipoAviso && (!ultimoAviso || Date.now() - ultimoAviso > 6 * 3600000)) {
          avisoQuejaDescuento.set(phoneNumber + ":" + tipoAviso, Date.now());
          const etiqueta = tipoAviso === "queja" ? "😟 QUEJA" : "💸 PIDE DESCUENTO";
          avisarAdmins({ id: phoneNumber, telefono, texto: `${etiqueta}: ${message}` }).catch(e => console.error("Aviso queja/descuento:", e.message));
          bitacora(tipoAviso === "queja" ? "Queja" : "Pidio descuento", { telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber, motivo: message }).catch(() => {});
        }
      }
      const FINAL_GRUPO = "¡Muchas gracias por compartirnos su plan! 🌿 En breve el administrador de la villa se pondrá en contacto contigo para darte una atención personalizada. ¡Gracias!";
      const espera = planGrupo.get(phoneNumber);
      if (espera && Date.now() - espera < 48 * 3600000) {
        planGrupo.delete(phoneNumber);
        console.log("PLAN DE GRUPO recibido de", phoneNumber);
        mensajeCliente = FINAL_GRUPO + "\nPASAR_A_HUMANO";
      } else if (!pidePersona && (esGrupo || (grupoGrande.get(phoneNumber) && Date.now() - grupoGrande.get(phoneNumber) < 48 * 3600000))) {
        // Grupo grande: la IA contesta con todo el contexto; el codigo solo revisa fechas y disponibilidad
        mensajeCliente = mensajeCliente.replace(/PASAR_A_HUMANO/g, "").trim();
        let f = extraerFechas(message);
        const enEsteMensaje = !!f;
        if (!f && esGrupo) {
          // Las fechas pudieron venir en un mensaje anterior (ej. "24 de diciembre" y despues "somos 20")
          const previos = history.filter(h => h.role === "user" && typeof h.content === "string").slice(-8, -1).reverse();
          for (const h of previos) { f = extraerFechas(h.content); if (f) break; }
        }
        if (esGrupo) grupoGrande.set(phoneNumber, Date.now());
        if (!f) {
          planGrupo.set(phoneNumber, Date.now()); // sin fechas: se avisa de inmediato al administrador
          console.log("GRUPO GRANDE: sin fechas, se pasa al administrador", phoneNumber);
        } else {
          let disp = { disponible: true };
          try { disp = await consultarDisponibilidad(f.llegada, f.salida); } catch (e) { console.error("Disponibilidad grupo:", e.message); }
          console.log("GRUPO GRANDE:", f.llegada, "-", f.salida, disp.disponible ? "LIBRE" : "OCUPADO", enEsteMensaje ? "(mensaje actual)" : "(mensaje anterior)", phoneNumber);
          if (!disp.disponible) {
            if (!/ocupad|no (hay|tenemos|contamos con|est[aá]n?) disponib|no est[aá]n? disponible|sin disponibilidad/i.test(mensajeCliente)) mensajeCliente = `Revisé el calendario y del ${f.llegada} al ${f.salida} ya no tenemos disponibilidad 😔 ¿Te gustaría que revisemos otras fechas para tu grupo?`;
          } else {
            grupoGrande.delete(phoneNumber);
            planGrupo.set(phoneNumber, Date.now());
            mensajeCliente = `¡Buenas noticias! 🎉 Sí tenemos disponibilidad del ${f.llegada} al ${f.salida}.\n\nPara grupos de más de 20 personas, el administrador de la villa te dará una atención personalizada. Para pasarle toda la información, ¿me cuentas cuál es el plan o qué tienen en mente? (tipo de evento o celebración y cuántas personas serían en total) 😊`;
          }
        }
        reply = mensajeCliente;
      } else if (mensajeCliente.includes("PASAR_A_HUMANO") && !pidePersona && /ocupad|no (hay|tenemos|est[aá]n?) disponib/i.test(mensajeCliente)) {
        mensajeCliente = mensajeCliente.replace(/PASAR_A_HUMANO/g, "").trim();
        console.log("GRUPO GRANDE: fechas ocupadas, no se pasa al administrador", phoneNumber);
      } else if (mensajeCliente.includes("PASAR_A_HUMANO") && !pidePersona && (totalPersonas > 20 || /capacidad|grupo|20 personas|personas en total|m[aá]s grande/i.test(mensajeCliente + " " + txt))) {
        mensajeCliente = mensajeCliente.replace(/PASAR_A_HUMANO/g, "").trim();
        if (!/plan|tienen en mente|evento|celebraci/i.test(mensajeCliente)) mensajeCliente += "\n\nPara pasarle toda la información al administrador, ¿me cuentas cuál es el plan o qué tienen en mente? (tipo de evento o celebración, fechas y cuántas personas serían en total) 😊";
        planGrupo.set(phoneNumber, Date.now());
        console.log("GRUPO GRANDE (IA): pregunto el plan a", phoneNumber);
      } else if ((totalPersonas > 20) && !mensajeCliente.includes("PASAR_A_HUMANO") && /ocupad|no (hay|tenemos|est[aá]n?) disponib|otras fechas|qu[eé] fechas|cu[aá]les fechas/i.test(mensajeCliente)) {
        // La IA ya contesto sobre disponibilidad/fechas (ocupadas o faltan fechas): se respeta su respuesta
        console.log("GRUPO GRANDE: esperando fechas libres de", phoneNumber);
      } else if ((totalPersonas > 20) && !mensajeCliente.includes("PASAR_A_HUMANO")) {
        console.log("GRUPO GRANDE:", totalPersonas, "personas (", nAdultos, "adultos /", nNinos, "ninos ) de", phoneNumber);
        mensajeCliente = "¡Qué gusto que quieran venir en grupo! 🌿 Para grupos de más de 20 personas, el administrador de la villa te dará una atención personalizada. Para pasarle toda la información, ¿me cuentas cuál es el plan o qué tienen en mente? (tipo de evento o celebración, fechas y cuántas personas serían en total) 😊";
        planGrupo.set(phoneNumber, Date.now());
      }
      // Fiesta o grupo grande: aviso INMEDIATO al administrador y pausa (ya no se espera a que el cliente cuente el plan)
      let motivoAviso = message;
      const grupoAhora = planGrupo.get(phoneNumber);
      if (grupoAhora && grupoAhora !== espera) {
        planGrupo.delete(phoneNumber); grupoGrande.delete(phoneNumber);
        mensajeCliente = "¡Qué gusto que nos consideren para su celebración! 🎉 Para fiestas y grupos grandes, el administrador de la villa te dará una atención personalizada. Ya le avisé y en breve te escribe por aquí 😊\nPASAR_A_HUMANO";
        reply = mensajeCliente;
      }
      if (/PASAR_A_HUMANO/.test(mensajeCliente) && (totalPersonas > 20 || espera || grupoAhora)) {
        motivoAviso = `🎉 FIESTA / GRUPO GRANDE${totalPersonas ? ` (${totalPersonas} personas)` : ""}: ${message}`;
      }
      let avisoHumano = "no";
      if (mensajeCliente.includes("PASAR_A_HUMANO")) {
        avisoHumano = "si";
        mensajeCliente = mensajeCliente.replace(/PASAR_A_HUMANO/g, "").trim();
        const horas = Number(process.env.HORAS_PAUSA || 12);
        db.run("INSERT OR REPLACE INTO pausas (id, hasta) VALUES (?, ?)", [phoneNumber, Date.now() + horas * 3600000]);
        console.log("PASAR A HUMANO:", phoneNumber, "- agente en pausa", horas, "h");
        await bitacora("Pide hablar con persona", { telefono: (telefono && !String(telefono).includes("{{")) ? telefono : phoneNumber }).catch(() => {});
        avisarAdmins({ id: phoneNumber, telefono, texto: motivoAviso }).then(out => console.log("Resultado aviso:", out.join(" | "))).catch(e => console.error("Aviso admin:", e.message));
      }
      const mFotos = mensajeCliente.match(/FOTOS_ESPECIFICAS:\s*([^\n]*)/);
      if (mFotos) {
        mensajeCliente = mensajeCliente.replace(/FOTOS_ESPECIFICAS:[^\n]*/g, "").trim();
        enviarFotos = "no";
        console.log("FOTOS ESPECIFICAS solicitadas por", phoneNumber, "-", mFotos[1]);
        avisarAdmins({ id: phoneNumber, telefono, texto: `📸 PIDE FOTOS ESPECIFICAS: ${mFotos[1] || message}\nMensaje: ${message}` }).catch(e => console.error("Aviso admin:", e.message));
      }
      let fotosPinatas = "no";
      if (mensajeCliente.includes("FOTOS_PINATAS")) {
        fotosPinatas = "si";
        mensajeCliente = mensajeCliente.replace(/FOTOS_PINATAS/g, "").trim();
        console.log("FOTOS PINATAS solicitadas por", phoneNumber);
        enviarFotos = "no";
      }
      mensajeCliente = mensajeCliente.replace(/\*\*(.+?)\*\*/g, "*$1*").replace(/^#+\s*/gm, "");
      if (!mensajeCliente.trim()) mensajeCliente = "Perfecto, ya quedo anotado 😊 ¿Algo mas en lo que te pueda ayudar?";

      history.push({ role: "assistant", content: reply });
      if (history.length > 40) history.splice(0, history.length - 40);
      while (history.length && history[0].role !== "user") history.shift();
      db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))",
        [phoneNumber, JSON.stringify(history)]);

      clearTimeout(timer);
      if (!String(mensajeCliente).trim() && enviarFotos === "no" && fotosPinatas === "no" && avisoHumano === "no") {
        console.error("RESPUESTA VACIA para", phoneNumber, "- se manda respuesta de respaldo");
        mensajeCliente = "Perdón, ¿me lo repites por favor? Quiero asegurarme de ayudarte bien 😊";
      }
      if (textoEnCurso.has(String(phoneNumber))) ultimoCliente.set(String(phoneNumber), { texto: textoEnCurso.get(String(phoneNumber)), t: Date.now() });
      if (enviado) enviarPorManyChat(phoneNumber, mensajeCliente);
      else res.json({ response: mensajeCliente, avisoPago, enviarFotos, fotosPinatas, avisoHumano });
    } catch (error) {
      console.error(error);
      pensando.delete(phoneNumber);
      const disculpa = "Perdón, tuve un pequeño problema técnico 🙏 ¿Me repites tu último mensaje?";
      if (!res.headersSent) res.status(200).json({ response: disculpa });
      else enviarPorManyChat(phoneNumber, disculpa);
    }
  });
}

app.use((err, req, res, next) => {
  if (err.type === "entity.parse.failed") return res.status(200).json({ response: "No entendí bien ese mensaje, ¿me lo repites?" });
  next(err);
});

const PORT = process.env.PORT || 8080;
// Prueba del mensaje post-estancia: abrir /probar-resena/ID_DEL_CONTACTO en el navegador
app.get("/probar-resena/:id", async (req, res) => {
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_RESENA) return res.send("❌ Faltan MANYCHAT_API_KEY o MANYCHAT_FLOW_RESENA en Railway");
  try {
    const r = await fetch("https://api.manychat.com/fb/sending/sendFlow", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: "Bearer " + process.env.MANYCHAT_API_KEY },
      body: JSON.stringify({ subscriber_id: req.params.id, flow_ns: process.env.MANYCHAT_FLOW_RESENA }),
    });
    const d = await r.json();
    console.log("Prueba post-estancia a", req.params.id, JSON.stringify(d));
    res.send(d.status === "success" ? "✅ Mensaje post-estancia enviado. Revisa tu WhatsApp." : "❌ No se envió: " + JSON.stringify(d));
  } catch (e) { res.send("❌ Error: " + e.message); }
});

// Prueba del recordatorio de cotizacion: abrir /probar-recordatorio/ID_DEL_CONTACTO (ese contacto debe haber pedido una cotizacion)
app.get("/probar-recordatorio/:id", async (req, res) => {
  try {
    const q = await dbGet("SELECT * FROM cotizaciones WHERE id = ?", [req.params.id]);
    if (!q) return res.send("❌ Ese contacto no tiene cotización guardada. Pide una cotización desde WhatsApp y vuelve a abrir este link.");
    const out = await recordarCotizacion(q, true);
    res.send((out.startsWith("enviado") ? "✅ Recordatorio enviado. Revisa tu WhatsApp.\n\n" : "❌ ") + out);
  } catch (err) { res.send("❌ Error: " + err.message); }
});

// Lista los grupos de WhatsApp del numero conectado a Whapi para copiar el ID: abrir /grupos-whatsapp
app.get("/grupos-whatsapp", async (req, res) => {
  if (!process.env.WHAPI_TOKEN) return res.type("text/plain").send("❌ Falta WHAPI_TOKEN en Railway");
  try {
    const r = await fetch("https://gate.whapi.cloud/groups?count=100", { headers: { Authorization: `Bearer ${process.env.WHAPI_TOKEN.trim()}` } });
    const c = await r.json().catch(() => ({}));
    const gs = c.groups || [];
    res.type("text/plain").send(gs.length
      ? "Copia el ID de tu grupo y pégalo en Railway como WHAPI_GRUPO:\n\n" + gs.map(g => `${g.name || g.subject || "(sin nombre)"}\n   ${g.id}`).join("\n\n")
      : `No encontré grupos (${r.status}). Revisa que el número conectado a Whapi esté dentro del grupo.\n${JSON.stringify(c).slice(0, 300)}`);
  } catch (e) { res.type("text/plain").send("❌ " + e.message); }
});

// Prueba del aviso por WhatsApp a los administradores: abrir /probar-aviso en el navegador
app.get("/probar-aviso", async (req, res) => {
  const out = await avisarAdmins({ nombre: "Huésped de prueba", telefono: "4421234567", texto: "quiero hablar con el administrador" });
  res.type("text/plain").send(out.join("\n") + (out.some(x => x.startsWith("✅")) ? "\n\nRevisa el grupo de WhatsApp." : ""));
});

// ===================== CALENDARIO EN IMAGEN (paleta Villa de Canto) =====================
const fs = require("fs");
const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const LOGO_PNG = "data:image/png;base64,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"; // logo Villa de Canto (560x384, fondo transparente)
const FOTO_CAL = "data:image/jpeg;base64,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"; // foto de la alberca para el encabezado del calendario
const LOGO_RATIO = 0.6857;
const PAL = { arena: "#e2d6cb", crema: "#f5efe9", tinta: "#1b2b34", azul: "#2e6f90", gris: "#4b5a62" };
const pideCalendario = m => /calendario|(fechas|d[ií]as)\s+(libres|disponibles|desocupad)|qu[eé]\s+(fechas|d[ií]as)\s+(tienen|hay|est[aá]n)|disponibilidad\s+(de|en|para)\s+(el\s+mes|enero|febrero|marzo|abril|mayo|junio|julio|agosto|sept|octubre|noviembre|diciembre)/i.test(String(m));
function mesesPedidos(m) {
  const hoy = new Date(Date.now() - MX), y0 = hoy.getUTCFullYear(), m0 = hoy.getUTCMonth() + 1;
  const t = String(m).toLowerCase().replace(/setiembre/g, "septiembre");
  const encontrados = MESES.map((n, i) => ({ i: i + 1, pos: t.indexOf(n.slice(0, 4) === "sept" ? "sept" : n) })).filter(x => x.pos >= 0).sort((a, b) => a.pos - b.pos).map(x => x.i);
  if (/pr[oó]ximo mes|siguiente mes|mes que entra/.test(t) && !encontrados.length) encontrados.push(m0 === 12 ? 1 : m0 + 1);
  if (!encontrados.length) encontrados.push(m0);
  return encontrados.slice(0, 2).map(mm => `${mm < m0 ? y0 + 1 : y0}-${String(mm).padStart(2, "0")}`);
}
async function diasOcupados(y, m) {
  const mm = String(m).padStart(2, "0"), sig = m === 12 ? `${y + 1}-01` : `${y}-${String(m + 1).padStart(2, "0")}`;
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: `${y}-${mm}-01T00:00:00-06:00`, timeMax: `${sig}-01T00:00:00-06:00`, singleEvents: true, maxResults: 250 });
  const set = new Set();
  const evs = (r.data.items || []).filter(x => x.status !== "cancelled" && esReserva(x));
  // Cada noche se marca ocupada con la MISMA regla que usa Vero al cotizar (consultarUnaVez)
  const dias = new Date(Date.UTC(y, m, 0)).getUTCDate();
  for (let d = 1; d <= dias; d++) {
    const iso = `${y}-${mm}-${String(d).padStart(2, "0")}`;
    if (evs.some(e => solapaEstancia(e, iso, sigDia(iso)))) set.add(iso);
  }
  return set;
}
async function fechasLibres(mes) {
  const [y, m] = (String(mes).match(/^(\d{4})-(\d{2})/) || []).slice(1).map(Number);
  if (!y || !m) return { error: "Usa el formato AAAA-MM" };
  const ocupados = await diasOcupados(y, m), hoy = new Date(Date.now() - MX).toISOString().slice(0, 10);
  const out = { mes: `${y}-${String(m).padStart(2, "0")}`, viernes: [], sabados: [], domingo_a_jueves: [] };
  const dias = new Date(Date.UTC(y, m, 0)).getUTCDate();
  for (let d = 1; d <= dias; d++) {
    const iso = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    if (iso < hoy || ocupados.has(iso)) continue;
    const dw = new Date(Date.UTC(y, m - 1, d)).getUTCDay(), f = iso.slice(8, 10) + "/" + iso.slice(5, 7);
    (dw === 5 ? out.viernes : dw === 6 ? out.sabados : out.domingo_a_jueves).push(f);
  }
  out.viernes_libres = out.viernes.length; out.sabados_libres = out.sabados.length;
  out.nota = "Cada fecha es una NOCHE libre (llegada ese dia, salida al dia siguiente). Antes de cotizar una alternativa, confirmala con consultar_disponibilidad.";
  return out;
}
function svgCalendario(y, m, ocupados) {
  const W = 1080, H = 1350, X0 = 48, GW = 984, cw = GW / 7, hoy = new Date(Date.now() - MX).toISOString().slice(0, 10);
  const dias = new Date(Date.UTC(y, m, 0)).getUTCDate(), off = (new Date(Date.UTC(y, m - 1, 1)).getUTCDay() + 6) % 7;
  const filas = Math.ceil((off + dias) / 7), Y0 = 562, ch = Math.min(118, 600 / filas);
  const nombre = MESES[m - 1][0].toUpperCase() + MESES[m - 1].slice(1);
  let celdas = "", libres = 0;
  for (let d = 1; d <= dias; d++) {
    const k = off + d - 1, col = k % 7, x = X0 + col * cw, yy = Y0 + Math.floor(k / 7) * ch;
    const iso = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    const pasado = iso < hoy, ocu = ocupados.has(iso), esHoy = iso === hoy, finde = col === 4 || col === 5;
    const bx = x + 5, by = yy + 5, bw = cw - 10, bh = ch - 10;
    if (pasado) celdas += `<text x="${bx + 16}" y="${by + 42}" font-size="30" font-weight="700" fill="${PAL.gris}" fill-opacity="0.3">${d}</text>`;
    else if (ocu) celdas += `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" fill="${PAL.tinta}"/><rect x="${bx}" y="${by}" width="${bw}" height="${bh}" fill="url(#rayas)"/><text x="${bx + 16}" y="${by + 42}" font-size="32" font-weight="700" fill="${PAL.arena}" fill-opacity="0.5">${d}</text><text x="${bx + 16}" y="${by + bh - 16}" font-size="13" font-weight="700" letter-spacing="1.2" fill="${PAL.arena}" fill-opacity="0.75">RESERVADO</text>`;
    else {
      libres++;
      const fondo = esHoy ? PAL.azul : "#ffffff", tinta = esHoy ? "#ffffff" : PAL.tinta, acento = esHoy ? "#ffffff" : PAL.azul;
      celdas += `<rect x="${bx + 4}" y="${by + 4}" width="${bw}" height="${bh}" fill="${PAL.tinta}" fill-opacity="0.10"/><rect x="${bx}" y="${by}" width="${bw}" height="${bh}" fill="${fondo}"/>${finde && !esHoy ? `<rect x="${bx}" y="${by}" width="${bw}" height="5" fill="${PAL.azul}"/>` : ""}<text x="${bx + 16}" y="${by + 44}" font-size="34" font-weight="700" fill="${tinta}">${d}</text>${esHoy ? `<text x="${bx + bw - 14}" y="${by + 30}" font-size="14" font-weight="700" letter-spacing="1.5" text-anchor="end" fill="#ffffff">HOY</text>` : ""}<circle cx="${bx + 21}" cy="${by + bh - 21}" r="5" fill="${acento}"/><text x="${bx + 33}" y="${by + bh - 15}" font-size="15" font-weight="700" letter-spacing="0.5" fill="${acento}">Disponible</text>`;
    }
  }
  const sem = ["LUN", "MAR", "MIÉ", "JUE", "VIE", "SÁB", "DOM"].map((s, i) => `<text x="${X0 + i * cw + 21}" y="531" font-size="18" font-weight="700" letter-spacing="3" fill="${i === 4 || i === 5 ? "#d5e3ea" : PAL.arena}">${s}</text>`).join("");
  const gridH = filas * ch, yl = Y0 + gridH + 46;
  const logoW = 210, logoH = Math.round(logoW * LOGO_RATIO);
  return { libres, svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Poppins">
<defs>
<linearGradient id="sombra" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${PAL.tinta}" stop-opacity="0.55"/><stop offset="0.35" stop-color="${PAL.tinta}" stop-opacity="0.05"/><stop offset="0.6" stop-color="${PAL.tinta}" stop-opacity="0.25"/><stop offset="1" stop-color="${PAL.tinta}" stop-opacity="0.92"/></linearGradient>
<pattern id="rayas" width="14" height="14" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="3" height="14" fill="${PAL.arena}" fill-opacity="0.10"/></pattern>
<filter id="blanco" x="0" y="0" width="100%" height="100%"><feFlood flood-color="#ffffff"/><feComposite in2="SourceAlpha" operator="in"/></filter>
</defs>
<rect width="${W}" height="${H}" fill="${PAL.arena}"/>
<image href="${FOTO_CAL}" x="0" y="0" width="${W}" height="470" preserveAspectRatio="xMidYMid slice"/>
<rect x="0" y="0" width="${W}" height="470" fill="url(#sombra)"/>
<image href="${LOGO_PNG}" x="${X0}" y="40" width="${logoW}" height="${logoH}" filter="url(#blanco)"/>
<rect x="${W - X0 - 232}" y="48" width="232" height="46" fill="none" stroke="#ffffff" stroke-width="2"/>
<text x="${W - X0 - 216}" y="79" font-size="18" font-weight="700" letter-spacing="3.5" fill="#ffffff">DISPONIBILIDAD</text>
<text x="${X0}" y="344" font-size="26" font-weight="700" letter-spacing="8" fill="#d5e3ea">${y}</text>
<text x="${X0 - 6}" y="438" font-size="124" font-weight="700" letter-spacing="-4" fill="#ffffff">${nombre}</text>
<rect x="0" y="470" width="${W}" height="6" fill="${PAL.azul}"/>
<rect x="${X0}" y="500" width="${GW}" height="48" fill="${PAL.tinta}"/>
${sem}
<rect x="${X0 + 4 * cw}" y="548" width="${2 * cw}" height="${gridH + 14}" fill="#d5e3ea" fill-opacity="0.6"/>
${celdas}
<rect x="${X0}" y="${Y0 + gridH + 14}" width="${GW}" height="2" fill="${PAL.tinta}"/>
<rect x="${X0}" y="${yl - 20}" width="26" height="26" fill="#ffffff"/><circle cx="${X0 + 13}" cy="${yl - 7}" r="5" fill="${PAL.azul}"/><text x="${X0 + 38}" y="${yl}" font-size="21" fill="${PAL.tinta}">Disponible</text>
<rect x="${X0 + 190}" y="${yl - 20}" width="26" height="26" fill="${PAL.tinta}"/><text x="${X0 + 228}" y="${yl}" font-size="21" fill="${PAL.tinta}">Reservado</text>
<rect x="${X0 + 380}" y="${yl - 20}" width="26" height="26" fill="${PAL.azul}"/><text x="${X0 + 418}" y="${yl}" font-size="21" fill="${PAL.tinta}">Hoy</text>
<rect x="0" y="${H - 118}" width="${W}" height="118" fill="${PAL.azul}"/>
<text x="${X0}" y="${H - 64}" font-size="32" font-weight="700" fill="#ffffff">Escríbenos para apartar tu fecha</text>
<text x="${X0}" y="${H - 30}" font-size="20" fill="#d5e3ea">Alberca climatizada · Cine · Asador · Pet friendly</text>
<text x="${X0 + GW}" y="${H - 64}" font-size="22" font-weight="700" letter-spacing="2" text-anchor="end" fill="#ffffff">AMAZCALA</text>
<text x="${X0 + GW}" y="${H - 30}" font-size="20" text-anchor="end" fill="#d5e3ea">Querétaro</text>
</svg>` };
}
let fuentes = null;
async function cargarFuentes() {
  if (fuentes) return fuentes;
  const base = "https://raw.githubusercontent.com/google/fonts/main/ofl/poppins/", out = [];
  for (const f of ["Poppins-Regular.ttf", "Poppins-Bold.ttf"]) {
    const p = path.join("/tmp", f);
    try { if (!fs.existsSync(p)) { const r = await fetch(base + f); if (!r.ok) throw new Error(r.status); fs.writeFileSync(p, Buffer.from(await r.arrayBuffer())); } out.push(p); }
    catch (e) { console.error("Fuente no descargada:", f, e.message); }
  }
  return (fuentes = out);
}
const cacheCal = new Map();
async function pngCalendario(mes) {
  const c = cacheCal.get(mes);
  if (c && Date.now() - c.t < 60000) return c.png;
  const [y, m] = mes.split("-").map(Number);
  const { svg } = svgCalendario(y, m, await diasOcupados(y, m));
  const { Resvg } = require("@resvg/resvg-js");
  const fontFiles = await cargarFuentes();
  const png = new Resvg(svg, { font: { fontFiles, loadSystemFonts: !fontFiles.length, defaultFontFamily: "Poppins" }, fitTo: { mode: "width", value: 1080 } }).render().asPng();
  cacheCal.set(mes, { t: Date.now(), png });
  return png;
}
// Verificacion: compara noche por noche la imagen contra la consulta de disponibilidad que usa Vero al cotizar
// https://TU-APP.up.railway.app/verificar-calendario/2026-11?clave=TU_CLAVE
app.get("/verificar-calendario/:mes", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Clave incorrecta");
  const mes = (String(req.params.mes).match(/^(\d{4})-(\d{2})/) || [])[0];
  if (!mes) return res.status(400).send("Usa /verificar-calendario/AAAA-MM");
  try {
    const [y, m] = mes.split("-").map(Number), mm = String(m).padStart(2, "0");
    const img = await diasOcupados(y, m);
    const dias = new Date(Date.UTC(y, m, 0)).getUTCDate(), filas = [];
    let errores = 0;
    for (let d = 1; d <= dias; d++) {
      const iso = `${y}-${mm}-${String(d).padStart(2, "0")}`;
      const v = await consultarUnaVez(iso, sigDia(iso));
      const enImg = img.has(iso), enVero = !v.disponible, ok = enImg === enVero;
      if (!ok) errores++;
      filas.push(`${ok ? "✅" : "❌"} ${iso.split("-").reverse().join("-")}  imagen: ${enImg ? "OCUPADO" : "libre"}  |  Vero: ${enVero ? "OCUPADO" : "libre"}${v.eventos.length ? "  ← " + v.eventos.map(e => e.summary).join(", ") : ""}`);
    }
    res.type("text/plain; charset=utf-8").send(`${errores ? "❌ " + errores + " noche(s) no coinciden" : "✅ La imagen coincide noche por noche con Google Calendar"}\n\n${filas.join("\n")}`);
  } catch (e) { res.status(500).send("Error: " + e.message); }
});

app.get("/calendario/:mes", async (req, res) => {
  const mes = (String(req.params.mes).match(/^(\d{4})-(\d{2})/) || [])[0];
  if (!mes) return res.status(400).send("Usa /calendario/AAAA-MM.png");
  try { res.type("png").set("Cache-Control", "no-store").send(await pngCalendario(mes)); }
  catch (e) { console.error("Calendario PNG:", e.message); res.status(500).send("No se pudo generar: " + e.message); }
});
async function enviarCalendarios(id, meses) {
  for (const mes of meses) {
    try { await pngCalendario(mes); } catch (e) { console.error("Calendario no generado", mes, e.message); continue; }
    const url = `${URL_PUBLICA}/calendario/${mes}.png?v=${Date.now()}`;
    const r = await fetch("https://api.manychat.com/fb/sending/sendContent", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
      body: JSON.stringify({ subscriber_id: id, data: { version: "v2", content: { type: "whatsapp", messages: [{ type: "image", url }] } } }),
    });
    const d = await r.json().catch(() => ({}));
    console.log("Calendario", mes, "enviado a", id, d.status, d.status === "success" ? "" : JSON.stringify(d));
  }
}

// ===================== AGENTE REVISOR DE CONVERSACIONES =====================
// Abrir en el navegador: URL/revisar?dias=7&clave=TU_CLAVE  (agrega ?nuevo=1 para rehacer el analisis)
const textoDe = c => typeof c === "string" ? c : Array.isArray(c) ? c.filter(b => b.type === "text").map(b => b.text).join(" ") : "";
const esc = s => String(s ?? "").replace(/[&<>"]/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
// Quita mitades sueltas de emoji (surrogates) que deja .slice() y que rompen el JSON que se manda a la API
const limpiaTexto = s => String(s ?? "").replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, "");
const ETAPAS = ["Solo saludó", "Preguntó fechas o precio", "Recibió cotización", "Recibió datos de pago", "Apartó (pendiente de pago)", "Avisó que pagó", "Confirmada"];
let reporteCache = null;
async function datosRevision(dias) {
  const filas = await new Promise(ok => db.all("SELECT id, messages, created_at, updated_at FROM conversations WHERE updated_at >= datetime('now', ?) ORDER BY updated_at DESC", [`-${dias} days`], (e, r) => ok(e ? [] : r || [])));
  const cot = await new Promise(ok => db.all("SELECT id FROM cotizaciones", [], (e, r) => ok(new Set((r || []).map(x => String(x.id))))));
  const pausas = await new Promise(ok => db.all("SELECT id, hasta FROM pausas", [], (e, r) => ok(new Map((r || []).map(x => [String(x.id), x.hasta])))));
  const reservas = new Map();
  try {
    const r = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: new Date(Date.now() - 60 * 86400000).toISOString(), singleEvents: true, maxResults: 250 });
    for (const e of r.data.items || []) { const p = e.extendedProperties?.private || {}; if (p.contacto && e.status !== "cancelled") reservas.set(String(p.contacto), p); }
  } catch (e) { console.error("Revisar (calendario):", e.message); }
  return filas.map(f => {
    let h = []; try { h = JSON.parse(f.messages || "[]"); } catch {}
    const msgs = h.map(x => ({ r: x.role, t: textoDe(x.content).replace(/\s+/g, " ").trim() })).filter(x => x.t && !/^\[SISTEMA\]/.test(x.t));
    const cli = msgs.filter(x => x.r === "user").map(x => x.t).join(" "), vero = msgs.filter(x => x.r === "assistant").map(x => x.t).join(" ");
    const res = reservas.get(String(f.id)) || {};
    let etapa = 0;
    if (/fecha|precio|costo|cu[aá]nto|cotiza|disponib|\d{1,2}\s*(de\s+)?(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)|\d{1,2}[\/\-]\d{1,2}/i.test(cli)) etapa = 1;
    if (cot.has(String(f.id)) || /\$\s?\d{1,2},\d{3}/.test(vero)) etapa = 2;
    if (/CLABE|SPEI|OXXO|cuenta/i.test(vero) && etapa >= 2) etapa = 3;
    if (res.estado === "pendiente") etapa = 4;
    if (res.pago || /comprobante|ya (deposit|pagu|transfer)/i.test(cli)) etapa = Math.max(etapa, 5);
    if (res.estado === "confirmada") etapa = 6;
    const ult = msgs[msgs.length - 1] || { r: "-" };
    const horas = (Date.now() - new Date(String(f.updated_at).replace(" ", "T") + "Z").getTime()) / 3600000;
    return { id: String(f.id), etapa, msgs, horas, sinRespuesta: ult.r === "user", pausada: (pausas.get(String(f.id)) || 0) > Date.now() };
  });
}
async function analizarConClaude(convs) {
  const abiertas = convs.filter(c => c.etapa < 6).slice(0, 40);
  if (!abiertas.length) return { resumen: "No hay conversaciones abiertas en el periodo.", causas: [], cambios_vero: [], conversaciones: [] };
  const texto = abiertas.map(c => `### ID ${c.id} | etapa: ${ETAPAS[c.etapa]} | ultimo mensaje de: ${c.sinRespuesta ? "CLIENTE (Vero no contesto)" : "Vero"} | hace ${Math.round(c.horas)} h\n` + c.msgs.slice(-14).map(m => `${m.r === "user" ? "C" : "V"}: ${m.t.slice(0, 280)}`).join("\n")).join("\n\n");
  const r = await client.messages.create({
    model: "claude-sonnet-5", max_tokens: 8000, thinking: { type: "disabled" },
    system: "Eres el analista comercial de Villa de Canto (casa de descanso en Amazcala, Queretaro, para hasta 20 personas; tarifas $10,500 dom-jue, $12,000 viernes, $14,000 sabado (desde el 1 ene 2027: $11,500, $13,000 y $15,000); para apartar 50% de anticipo; el deposito en garantia de $5,000 se entrega a la llegada). Vero es la asistente de IA que atiende WhatsApp. Revisa conversaciones que NO terminaron en reserva y explica con honestidad por que se cayeron (precio, fechas ocupadas, Vero contesto mal o lento, Vero no contesto, falta de seguimiento, cliente solo cotizaba, etc.). Responde SOLO un JSON valido, sin texto extra, con esta forma: {\"resumen\":\"2-3 frases\",\"causas\":[{\"causa\":\"\",\"cuantas\":0,\"solucion\":\"\"}],\"cambios_vero\":[\"cambio concreto a las instrucciones de Vero\"],\"conversaciones\":[{\"id\":\"\",\"motivo\":\"1 frase\",\"accion\":\"que debe hacer el administrador\",\"mensaje\":\"mensaje corto y calido para reenganchar por WhatsApp, o vacio si no conviene\"}]}. Maximo 6 causas y 6 cambios, ordenados por impacto.",
    messages: [{ role: "user", content: limpiaTexto(`Hoy es ${hoyMexico()}. Conversaciones abiertas:\n\n${texto}`) }],
  });
  const raw = r.content.filter(b => b.type === "text").map(b => b.text).join("");
  try { return JSON.parse(raw.slice(raw.indexOf("{"), raw.lastIndexOf("}") + 1)); }
  catch { return { resumen: raw.slice(0, 600), causas: [], cambios_vero: [], conversaciones: [] }; }
}
function htmlReporte(dias, convs, a, nombres) {
  const porId = new Map((a.conversaciones || []).map(c => [String(c.id), c]));
  const conteo = ETAPAS.map((n, i) => ({ n, c: convs.filter(x => x.etapa === i).length }));
  const sinResp = convs.filter(c => c.sinRespuesta).length;
  const td = "padding:12px 14px;border-bottom:2px solid #1b2b34;vertical-align:top;";
  const filas = convs.filter(c => c.etapa < 6).map(c => { const x = porId.get(c.id) || {}; const ventana = c.horas < 23;
    return `<tr><td style="${td}"><b>${esc(nombres.get(c.id) || "Contacto")}</b><br><span style="color:#4b5a62;font-size:13px">${esc(c.id)}</span></td><td style="${td}">${esc(ETAPAS[c.etapa])}${c.pausada ? '<br><span style="color:#2e6f90;font-size:13px">Vero en pausa</span>' : ""}</td><td style="${td}">${c.sinRespuesta ? '<b style="color:#b3261e">Cliente sin respuesta</b>' : "Vero"}<br><span style="color:#4b5a62;font-size:13px">hace ${c.horas < 48 ? Math.round(c.horas) + " h" : Math.round(c.horas / 24) + " d"}</span></td><td style="${td}">${esc(x.motivo || "")}</td><td style="${td}">${esc(x.accion || "")}</td><td style="${td}">${x.mensaje ? `<div style="background:#f5efe9;padding:10px">${esc(x.mensaje)}</div>` : ""}${ventana ? `<div style="margin-top:8px"><a href="/continuar/${encodeURIComponent(c.id)}" target="_blank">Que Vero retome →</a></div>` : '<div style="margin-top:8px;color:#4b5a62;font-size:13px">Fuera de 24 h: escríbele con plantilla</div>'}</td></tr>`; }).join("");
  return `<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Revisión de conversaciones · Villa de Canto</title><style>body{margin:0;background:#e2d6cb;color:#1b2b34;font-family:Archivo,Helvetica,Arial,sans-serif}a{color:#24597a}a:hover{color:#1b2b34}</style></head><body><div style="max-width:1280px;margin:0 auto;padding:40px 24px;display:flex;flex-direction:column;gap:32px">
<div style="border-bottom:2px solid #1b2b34;padding-bottom:20px"><div style="font-weight:700;letter-spacing:.12em;color:#2e6f90">VILLA DE CANTO · ÚLTIMOS ${dias} DÍAS</div><h1 style="font-size:48px;margin:8px 0 0;line-height:1">Revisión de conversaciones</h1></div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));border-top:2px solid #1b2b34;border-left:2px solid #1b2b34">${[{ n: "Conversaciones", c: convs.length }, { n: "Sin respuesta de Vero", c: sinResp }, ...conteo].map(k => `<div style="padding:16px;border-right:2px solid #1b2b34;border-bottom:2px solid #1b2b34"><div style="font-size:36px;font-weight:700">${k.c}</div><div style="font-size:14px;color:#4b5a62">${esc(k.n)}</div></div>`).join("")}</div>
<div style="font-size:20px;line-height:1.5">${esc(a.resumen || "")}</div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:32px"><div><h2 style="border-bottom:2px solid #1b2b34;padding-bottom:8px">Por qué no se cierran</h2>${(a.causas || []).map(c => `<div style="padding:12px 0;border-bottom:2px solid #1b2b34"><b>${esc(c.causa)}</b> · ${esc(c.cuantas)}<br><span style="color:#4b5a62">${esc(c.solucion)}</span></div>`).join("")}</div><div><h2 style="border-bottom:2px solid #1b2b34;padding-bottom:8px">Cambios sugeridos a Vero</h2>${(a.cambios_vero || []).map(c => `<div style="padding:12px 0;border-bottom:2px solid #1b2b34">${esc(c)}</div>`).join("")}</div></div>
<div style="overflow-x:auto"><table style="width:100%;border-collapse:collapse;font-size:15px;border-top:2px solid #1b2b34"><tr style="text-align:left;background:#1b2b34;color:#e2d6cb"><th style="padding:12px 14px">Contacto</th><th style="padding:12px 14px">Etapa</th><th style="padding:12px 14px">Último</th><th style="padding:12px 14px">Por qué se frenó</th><th style="padding:12px 14px">Qué hacer</th><th style="padding:12px 14px">Mensaje sugerido</th></tr>${filas}</table></div>
<div style="color:#4b5a62;font-size:13px">Generado ${esc(new Date().toLocaleString("es-MX", { timeZone: "America/Mexico_City" }))}. Se guarda 30 min; agrega &amp;nuevo=1 para rehacerlo.</div></div></body></html>`;
}
// EXPORTAR conversaciones en texto plano (solo lectura): /exportar?clave=CLAVE&dias=60&desde=0&limite=40
// Los telefonos salen ocultos (solo los ultimos 4 digitos). Sirve para analisis de ventas.
app.get("/exportar", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave");
  const dias = Math.min(120, Math.max(1, Number(req.query.dias) || 60));
  const desde = Math.max(0, Number(req.query.desde) || 0), limite = Math.min(80, Math.max(1, Number(req.query.limite) || 40));
  try {
    const todas = (await datosRevision(dias)).filter(c => !ADMINS_AVISO.includes(c.id));
    const conteo = ETAPAS.map((n, i) => `${n}: ${todas.filter(c => c.etapa === i).length}`).join(" | ");
    const pagina = todas.slice(desde, desde + limite);
    const out = [`EXPORTACION Villa de Canto - ultimos ${dias} dias - ${todas.length} conversaciones (mostrando ${desde + 1}-${desde + pagina.length})`, `Por etapa: ${conteo}`, `Siguiente pagina: /exportar?dias=${dias}&desde=${desde + limite}&limite=${limite}&clave=...`, ""];
    pagina.forEach((c, i) => {
      out.push(`##### CONVERSACION ${desde + i + 1} | contacto ***${String(c.id).slice(-4)} | etapa: ${ETAPAS[c.etapa]} | ultimo mensaje de: ${c.sinRespuesta ? "CLIENTE (sin respuesta)" : "Vero"} | hace ${Math.round(c.horas)} h | ${c.msgs.length} mensajes`);
      for (const m of c.msgs.slice(-40)) out.push(`${m.r === "user" ? "CLIENTE" : "VERO"}: ${m.t.slice(0, 500)}`);
      out.push("");
    });
    res.type("text/plain; charset=utf-8").send(limpiaTexto(out.join("\n")));
  } catch (e) { console.error("Exportar:", e.message); res.status(500).send("Error: " + e.message); }
});
// REPORTE SEMANAL (Etapa D, paso 13): un agente externo (Claude) arma el texto con datos de Meta Ads
// y de la bitacora/CRM, y usa esta ruta solo para mandarselo a Emilio por WhatsApp. Se envia con la
// plantilla aprobada de Meta "reporte_semanal" (campo personalizado reporte_texto + flujo de ManyChat
// MANYCHAT_FLOW_REPORTE), para que llegue aunque hayan pasado mas de 24h desde que Emilio escribio por
// ultima vez. Si esa plantilla/flujo no estan configurados, cae al canal anterior (supEnviar/texto libre).
// No guarda nada ni expone datos; solo envia el texto dado.
async function reportarViaPlantilla(texto, telDestino) {
  if (!process.env.MANYCHAT_API_KEY || !process.env.MANYCHAT_FLOW_REPORTE) return null; // no configurado todavia
  const tel10 = String(telDestino || process.env.SUPERVISOR_TEL || "").replace(/\D/g, "").slice(-10);
  // Si se pide un destino explicito (telDestino) usamos la busqueda sin cache, para no quedarnos
  // pegados al primer admin que se resolvio para SUPERVISOR_TEL en otra llamada.
  const admin = telDestino ? await buscarAdminPorTel(tel10) : await supDestinoManychat(tel10);
  if (!admin) { console.error("Reporte semanal (plantilla): no encontré en AVISO_ADMINS el telefono", tel10 || "(vacío)"); return false; }
  try {
    const r = await fetch("https://api.manychat.com/fb/subscriber/setCustomFieldByName", {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` },
      body: JSON.stringify({ subscriber_id: admin, field_name: "reporte_texto", field_value: String(texto).slice(0, 1000) }),
    });
    const c = await r.json();
    if (c.status !== "success") { console.error("Reporte semanal (campo reporte_texto):", JSON.stringify(c)); return false; }
    // Hasta 3 intentos, igual que avisarAdmins: ManyChat a veces falla un momento.
    let s = {};
    for (let i = 0; i < 3; i++) {
      try { s = await manychat("sendFlow", { subscriber_id: admin, flow_ns: process.env.MANYCHAT_FLOW_REPORTE }); } catch (e) { s = { status: "error", message: e.message }; }
      if (s.status === "success") break;
      await new Promise(r => setTimeout(r, 2000 * (i + 1)));
    }
    if (s.status !== "success") { console.error("Reporte semanal (envio plantilla):", JSON.stringify(s)); return false; }
    return true;
  } catch (e) { console.error("Reporte semanal (plantilla):", e.message); return false; }
}
// /reporte-enviar?clave=REPORTE_KEY&texto=...&tel=5214421234567 (tel es opcional: si no se da, va a
// SUPERVISOR_TEL/Emilio como siempre; si se da, debe ser un numero ya dado de alta en AVISO_ADMINS).
app.get("/reporte-enviar", async (req, res) => {
  if (!process.env.REPORTE_KEY || req.query.clave !== process.env.REPORTE_KEY) return res.status(401).send("Falta la clave");
  const texto = String(req.query.texto || "").trim();
  if (!texto) return res.status(400).send("Falta el texto");
  const telDestino = String(req.query.tel || "").trim();
  try {
    const viaPlantilla = await reportarViaPlantilla(texto, telDestino);
    if (viaPlantilla === true) return res.send(`✅ Reporte enviado${telDestino ? " a " + telDestino : " a Emilio"} (plantilla aprobada)`);
    if (viaPlantilla === false) return res.status(500).send("❌ No se pudo enviar por la plantilla (revisa logs / MANYCHAT_FLOW_REPORTE / que el numero este en AVISO_ADMINS)");
    if (telDestino) return res.status(400).send("❌ La plantilla/flujo no estan configurados; no puedo mandar a otro numero sin ellos");
    const ok = await supEnviar(texto);
    res.send(ok ? "✅ Reporte enviado a Emilio" : "❌ No se pudo enviar (revisa logs / SUPERVISOR_TEL / ADMINS_AVISO)");
  } catch (e) { console.error("Reporte semanal, envio:", e.message); res.status(500).send("Error: " + e.message); }
});
// DIAGNOSTICO de una reserva: /diagnostico?clave=CLAVE&buscar=4611718139  (telefono, nombre o texto de la conversacion)
app.get("/diagnostico", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave");
  const q = String(req.query.buscar || "").trim();
  if (!q) return res.type("text/plain").send("Agrega &buscar=telefono o nombre");
  const out = [];
  try {
    const filas = await new Promise(ok => db.all("SELECT id, messages, updated_at FROM conversations WHERE id LIKE ? OR messages LIKE ? ORDER BY updated_at DESC LIMIT 5", [`%${q}%`, `%${q}%`], (e, r) => ok(e ? [] : r || [])));
    if (!filas.length) out.push("No encontre conversaciones con: " + q);
    for (const f of filas) {
      const msgs = JSON.parse(f.messages || "[]");
      out.push(`\n===== CONTACTO ${f.id} (ultima actividad ${f.updated_at} UTC, ${msgs.length} mensajes guardados) =====`);
      const reservas = msgs.filter(m => m.role === "assistant" && /RESERVA_JSON/.test(String(m.content)));
      out.push(reservas.length ? `RESERVA_JSON emitido ${reservas.length} vez/veces:` : "❌ Vero NUNCA emitio RESERVA_JSON en los mensajes guardados -> por eso no se aparto en el calendario.");
      for (const m of reservas) { const lr = leerReservaJSON(m.content); out.push("  " + String(m.content).match(/RESERVA_JSON[\s\S]*$/)[0].slice(0, 300) + (lr && lr.error ? "  <- ERROR: " + lr.error : "")); }
      out.push("Pagos confirmados por admin: " + msgs.filter(m => m.role === "user" && /PAGO_CONFIRMADO/.test(String(m.content))).length);
      out.push("Avisos de pago (cliente dijo que pago): " + msgs.filter(m => m.role === "assistant" && /AVISO_PAGO/.test(String(m.content))).length);
      const ult = await dbGet("SELECT * FROM reservas_ult WHERE id = ?", [f.id]);
      out.push("Respaldo guardado: " + (ult ? ult.datos + " evento=" + ult.evento : "ninguno"));
      const ev = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${f.id}`], singleEvents: true, maxResults: 50 });
      const items = (ev.data.items || []);
      out.push(items.length ? "Eventos en Calendar ligados a este contacto:" : "❌ No hay NINGUN evento en Calendar ligado a este contacto.");
      for (const e of items) out.push(`  ${e.status} | ${e.summary} | ${(e.start.dateTime || e.start.date)} -> ${(e.end.dateTime || e.end.date)}`);
      out.push("--- Ultimos 16 mensajes ---");
      for (const m of msgs.slice(-16)) out.push(`[${m.role === "user" ? "CLIENTE" : "VERO"}] ${String(typeof m.content === "string" ? m.content : JSON.stringify(m.content)).replace(/\s+/g, " ").slice(0, 400)}`);
    }
    for (const mes of ["2026-01", "2027-01"]) {
      const ev = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: `${mes}-01T00:00:00-06:00`, timeMax: `${mes}-08T00:00:00-06:00`, singleEvents: true });
      out.push(`\n===== Calendar 1-7 de ${mes} =====`);
      for (const e of ev.data.items || []) out.push(`  ${e.summary} | ${(e.start.dateTime || e.start.date)} -> ${(e.end.dateTime || e.end.date)} | contacto=${e.extendedProperties?.private?.contacto || "-"}`);
    }
  } catch (e) { out.push("Error: " + e.message); }
  res.type("text/plain").send(out.join("\n"));
});
app.get("/revisar", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave: /revisar?clave=...");
  const dias = Math.min(60, Math.max(1, Number(req.query.dias) || 7));
  if (reporteCache && reporteCache.dias === dias && !req.query.nuevo && Date.now() - reporteCache.t < 30 * 60000) return res.send(reporteCache.html);
  try {
    const convs = await datosRevision(dias);
    const [a, nombres] = await Promise.all([
      analizarConClaude(convs),
      Promise.all(convs.slice(0, 60).map(async c => { const i = await infoContacto(c.id).catch(() => ({})); return [c.id, i.name || [i.first_name, i.last_name].filter(Boolean).join(" ")]; })).then(x => new Map(x)),
    ]);
    const html = htmlReporte(dias, convs, a, nombres);
    reporteCache = { t: Date.now(), dias, html };
    console.log("Revision generada:", convs.length, "conversaciones");
    res.send(html);
  } catch (e) { console.error("Revisar:", e.message); res.status(500).send("Error al revisar: " + esc(e.message)); }
});

// ===== AGENTE DE MARKETING: reporte mensual con recomendaciones para cerrar mas reservas =====
// https://TU-APP.up.railway.app/marketing?clave=TU_CLAVE  (&mes=2026-10 para otro mes, &nuevo=1 para rehacerlo)
db.run("CREATE TABLE IF NOT EXISTS reportes_marketing (mes TEXT PRIMARY KEY, html TEXT, creado DATETIME DEFAULT CURRENT_TIMESTAMP)");
const mesMX = (offset = 0) => { const d = new Date(Date.now() - MX); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() + offset); return d.toISOString().slice(0, 7); };
const NOMBRE_MES = m => new Date(m + "-15T12:00:00Z").toLocaleDateString("es-MX", { month: "long", year: "numeric", timeZone: "UTC" });
async function datosMes(mes) {
  const [y, m] = mes.split("-").map(Number);
  const ini = `${mes}-01 00:00:00`, fin = new Date(Date.UTC(y, m, 1)).toISOString().slice(0, 10) + " 00:00:00";
  const dias = Math.ceil((Date.now() - Date.parse(mes + "-01T06:00:00Z")) / 86400000) + 1;
  const todas = await datosRevision(Math.min(400, Math.max(1, dias)));
  const ids = await new Promise(ok => db.all("SELECT id FROM conversations WHERE created_at >= ? AND created_at < ?", [ini, fin], (e, r) => ok(new Set((r || []).map(x => String(x.id))))));
  return todas.filter(c => ids.has(c.id));
}
async function analizarMarketing(mes, convs) {
  const embudo = ETAPAS.map((n, i) => `${n}: ${convs.filter(c => c.etapa === i).length}`).join(" | ");
  const cerradas = convs.filter(c => c.etapa === 6).length, conv = convs.length ? Math.round(cerradas / convs.length * 100) : 0;
  const muestra = [...convs].sort((a, b) => b.etapa - a.etapa).slice(0, 70);
  const texto = muestra.map(c => `### ${c.id} | etapa: ${ETAPAS[c.etapa]}${c.sinRespuesta ? " | Vero no contesto" : ""}\n` + c.msgs.slice(0, 20).map(m => `${m.r === "user" ? "C" : "V"}: ${m.t.slice(0, 240)}`).join("\n")).join("\n\n");
  const r = await client.messages.create({
    model: "claude-sonnet-5", max_tokens: 10000, thinking: { type: "disabled" },
    system: `Eres un experto en marketing y ventas de hospedaje vacacional en Mexico (Airbnb, casas de descanso, eventos). Asesoras a Villa de Canto: casa de descanso en Campestre Amazcala, El Marques, Queretaro (Ruta del Queso y Vino, a 30 min del centro), hasta 15 personas con tarifa normal y hasta 20 con cargo extra, alberca, pet friendly, ideal para cumpleanos, familias y grupos de amigos. Tarifas por noche: $10,500 dom-jue, $12,000 viernes, $14,000 sabado. Para apartar: solo 50% de anticipo; el restante y el deposito en garantia de $5,000 (reembolsable) se entregan a la llegada. Vero ya cierra con una pregunta para apartar, da precio por persona, propone fechas alternativas, menciona escasez real y manda un segundo recordatorio. Vero es la asistente de IA que atiende WhatsApp; los clientes llegan por Instagram, TikTok, Facebook y Airbnb.
Analiza las conversaciones del mes como un consultor: patrones de lo que piden los clientes, en que paso abandonan, objeciones (precio, deposito, fechas, capacidad, ubicacion, desconfianza), temporadas y dias mas pedidos, tipo de grupo y motivo del viaje, y como responde Vero. Da recomendaciones CONCRETAS, accionables y realistas para un negocio pequeno, basadas en lo que viste (cita ejemplos reales resumidos, nunca nombres ni telefonos). No inventes cifras que no esten en los datos.
Responde SOLO un JSON valido con esta forma:
{"resumen":"3-4 frases para el dueno","hallazgos":[{"titulo":"","detalle":"","evidencia":"ejemplo resumido de una conversacion"}],"objeciones":[{"objecion":"","veces":0,"respuesta_sugerida":"texto listo para que Vero lo use"}],"recomendaciones":[{"accion":"","por_que":"","impacto":"alto|medio|bajo","esfuerzo":"bajo|medio|alto"}],"promociones":[{"nombre":"","mecanica":"","para_quien":""}],"contenido":[{"red":"TikTok|Instagram|Facebook","idea":"","gancho":"primera frase del video o post"}],"cambios_vero":["cambio concreto a las instrucciones de Vero"],"plan":[{"semana":"Semana 1","tareas":["",""]}],"meta_proximo_mes":"una meta medible"}
Maximo: 5 hallazgos, 5 objeciones, 7 recomendaciones (ordenadas por impacto), 3 promociones, 5 ideas de contenido, 5 cambios a Vero, 4 semanas de plan.`,
    messages: [{ role: "user", content: `Mes analizado: ${NOMBRE_MES(mes)}. Hoy: ${hoyMexico()}.\nConversaciones nuevas: ${convs.length}. Reservas confirmadas: ${cerradas} (${conv}%).\nEmbudo (etapa maxima alcanzada): ${embudo}\nSin respuesta de Vero: ${convs.filter(c => c.sinRespuesta).length}\n\nConversaciones:\n\n${texto || "(sin conversaciones)"}` }],
  });
  const raw = r.content.filter(b => b.type === "text").map(b => b.text).join("");
  try { return { ...JSON.parse(raw.slice(raw.indexOf("{"), raw.lastIndexOf("}") + 1)), cerradas, conv }; }
  catch { return { resumen: raw.slice(0, 800), cerradas, conv }; }
}
function htmlMarketing(mes, convs, a) {
  const L = "2px solid #1b2b34", gris = "color:#4b5a62", sec = t => `<h2 style="font-size:28px;margin:0;padding-bottom:10px;border-bottom:${L}">${t}</h2>`;
  const tag = (t, fuerte) => `<span style="display:inline-block;padding:2px 8px;font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;${fuerte ? "background:#1b2b34;color:#e2d6cb" : `border:${L}`}">${esc(t)}</span>`;
  const max = Math.max(1, ...ETAPAS.map((_, i) => convs.filter(c => c.etapa >= i).length));
  const embudo = ETAPAS.map((n, i) => { const c = convs.filter(x => x.etapa >= i).length; return `<div style="display:grid;grid-template-columns:200px 1fr 50px;gap:12px;align-items:center;padding:6px 0"><span>${esc(n)}</span><div style="height:22px;background:#1b2b34;width:${Math.max(2, c / max * 100)}%"></div><b>${c}</b></div>`; }).join("");
  const kpi = [["Conversaciones nuevas", convs.length], ["Reservas confirmadas", a.cerradas], ["Conversión", a.conv + "%"], ["Sin respuesta de Vero", convs.filter(c => c.sinRespuesta).length]];
  const lista = (arr, f) => (arr || []).map(f).join("");
  return `<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Marketing ${esc(NOMBRE_MES(mes))} · Villa de Canto</title><style>body{margin:0;background:#e2d6cb;color:#1b2b34;font-family:Archivo,Helvetica,Arial,sans-serif;line-height:1.45}a{color:#24597a}a:hover{color:#1b2b34}</style></head><body><div style="max-width:1180px;margin:0 auto;padding:40px 24px;display:flex;flex-direction:column;gap:40px">
<div style="border-bottom:${L};padding-bottom:20px"><div style="font-weight:700;letter-spacing:.12em;color:#2e6f90">VILLA DE CANTO · REPORTE DE MARKETING</div><h1 style="font-size:52px;margin:8px 0 0;line-height:1;text-transform:capitalize">${esc(NOMBRE_MES(mes))}</h1></div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));border-top:${L};border-left:${L}">${kpi.map(([n, c]) => `<div style="padding:18px;border-right:${L};border-bottom:${L}"><div style="font-size:40px;font-weight:700">${esc(c)}</div><div style="font-size:14px;${gris}">${n}</div></div>`).join("")}</div>
<div style="font-size:21px">${esc(a.resumen || "")}</div>
${a.meta_proximo_mes ? `<div style="background:#1b2b34;color:#e2d6cb;padding:24px"><div style="font-size:13px;font-weight:700;letter-spacing:.12em">META DEL PRÓXIMO MES</div><div style="font-size:24px;font-weight:700;margin-top:6px">${esc(a.meta_proximo_mes)}</div></div>` : ""}
<div>${sec("Dónde se pierden los clientes")}<div style="padding-top:12px">${embudo}</div></div>
<div>${sec("Recomendaciones")}${lista(a.recomendaciones, (r, i) => `<div style="display:grid;grid-template-columns:48px 1fr auto;gap:16px;padding:16px 0;border-bottom:${L}"><div style="font-size:28px;font-weight:700">${i + 1}</div><div><b style="font-size:18px">${esc(r.accion)}</b><div style="${gris};margin-top:4px">${esc(r.por_que)}</div></div><div style="display:flex;flex-direction:column;gap:6px;align-items:flex-start">${tag("Impacto " + (r.impacto || ""), r.impacto === "alto")}${tag("Esfuerzo " + (r.esfuerzo || ""))}</div></div>`)}</div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:40px">
<div>${sec("Lo que encontramos")}${lista(a.hallazgos, h => `<div style="padding:14px 0;border-bottom:${L}"><b>${esc(h.titulo)}</b><div style="margin-top:4px">${esc(h.detalle)}</div>${h.evidencia ? `<div style="${gris};font-size:14px;margin-top:6px">Ej.: ${esc(h.evidencia)}</div>` : ""}</div>`)}</div>
<div>${sec("Objeciones y cómo responderlas")}${lista(a.objeciones, o => `<div style="padding:14px 0;border-bottom:${L}"><b>${esc(o.objecion)}</b> <span style="${gris}">· ${esc(o.veces)} veces</span><div style="background:#f5efe9;padding:10px;margin-top:8px">${esc(o.respuesta_sugerida)}</div></div>`)}</div></div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:40px">
<div>${sec("Promociones sugeridas")}${lista(a.promociones, p => `<div style="padding:14px 0;border-bottom:${L}"><b>${esc(p.nombre)}</b><div style="margin-top:4px">${esc(p.mecanica)}</div><div style="${gris};font-size:14px;margin-top:4px">Para: ${esc(p.para_quien)}</div></div>`)}</div>
<div>${sec("Ideas de contenido")}${lista(a.contenido, c => `<div style="padding:14px 0;border-bottom:${L}">${tag(c.red, true)}<div style="margin-top:8px"><b>"${esc(c.gancho)}"</b></div><div style="${gris};margin-top:4px">${esc(c.idea)}</div></div>`)}</div></div>
<div>${sec("Plan del mes")}<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));border-left:${L}">${lista(a.plan, s => `<div style="padding:16px;border-right:${L};border-bottom:${L}"><b>${esc(s.semana)}</b><ul style="margin:8px 0 0;padding-left:18px">${(s.tareas || []).map(t => `<li>${esc(t)}</li>`).join("")}</ul></div>`)}</div></div>
<div>${sec("Cambios sugeridos a Vero")}${lista(a.cambios_vero, c => `<div style="padding:12px 0;border-bottom:${L}">${esc(c)}</div>`)}</div>
<div style="${gris};font-size:13px">Generado ${esc(new Date().toLocaleString("es-MX", { timeZone: "America/Mexico_City" }))} con ${convs.length} conversaciones. Agrega &amp;nuevo=1 para rehacerlo o &amp;mes=AAAA-MM para otro mes.</div></div></body></html>`;
}
async function generarMarketing(mes) {
  const convs = await datosMes(mes);
  const html = htmlMarketing(mes, convs, await analizarMarketing(mes, convs));
  db.run("INSERT OR REPLACE INTO reportes_marketing (mes, html) VALUES (?, ?)", [mes, html]);
  console.log("Reporte de marketing generado:", mes, convs.length, "conversaciones");
  return html;
}
app.get("/marketing", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave: /marketing?clave=...");
  const mes = /^\d{4}-\d{2}$/.test(String(req.query.mes || "")) ? req.query.mes : mesMX(0);
  try {
    if (!req.query.nuevo) { const g = await new Promise(ok => db.get("SELECT html FROM reportes_marketing WHERE mes = ?", [mes], (e, r) => ok(r))); if (g) return res.send(g.html); }
    res.send(await generarMarketing(mes));
  } catch (e) { console.error("Marketing:", e.message); res.status(500).send("Error en el reporte: " + esc(e.message)); }
});
// CAMPAÑA a contactos pasados (flujo de ManyChat con plantilla de WhatsApp aprobada en Meta)
// Vista previa: /campana?clave=CLAVE&flow=content2026...   Enviar: agrega &enviar=1   Opcional: &dias=365 (antiguedad maxima)
app.get("/campana", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave: /campana?clave=...");
  const flow = String(req.query.flow || process.env.MANYCHAT_FLOW_CAMPANA || "");
  if (!flow) return res.type("text/plain").send("❌ Falta &flow=ID_DEL_FLUJO (o MANYCHAT_FLOW_CAMPANA en Railway)");
  const dias = Math.min(730, Math.max(1, Number(req.query.dias) || 365));
  try {
    const filas = await new Promise(ok => db.all("SELECT id FROM conversations WHERE updated_at >= datetime('now', ?) AND id NOT IN (SELECT id FROM no_recordar)", [`-${dias} days`], (e, r) => ok(e ? [] : r || [])));
    const ya = new Set((await new Promise(ok => db.all("SELECT id FROM campanas WHERE flow = ?", [flow], (e, r) => ok(e ? [] : r || [])))).map(x => String(x.id)));
    const ev = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: new Date().toISOString(), singleEvents: true, maxResults: 250 });
    const conReserva = new Set((ev.data.items || []).map(e => String(e.extendedProperties?.private?.contacto || "")));
    const lista = filas.map(f => String(f.id)).filter(id => !ya.has(id) && !conReserva.has(id)).slice(0, 250);
    if (req.query.enviar !== "1") return res.type("text/plain").send(`Vista previa: se enviaria el flujo ${flow} a ${lista.length} contactos (ultimos ${dias} dias, sin reserva futura, sin "no me escriban", sin envio previo de este flujo).\nPara enviar agrega &enviar=1`);
    let ok = 0, mal = 0;
    for (const id of lista) {
      let d = {};
      try { d = await manychat("sendFlow", { subscriber_id: id, flow_ns: flow }); } catch (e) { d = { status: "error" }; }
      if (d.status === "success") { ok++; db.run("INSERT OR REPLACE INTO campanas (flow, id, enviado) VALUES (?, ?, ?)", [flow, id, Date.now()]); } else mal++;
      await new Promise(r => setTimeout(r, 400));
    }
    await bitacora("Campaña", { flujo: flow, enviados: ok, fallidos: mal });
    res.type("text/plain").send(`✅ Enviados: ${ok} | Fallidos: ${mal}${lista.length === 250 ? "\nHay mas contactos: vuelve a abrir la liga con &enviar=1 para el siguiente bloque." : ""}`);
  } catch (e) { res.status(500).type("text/plain").send("Error: " + e.message); }
});
// Red de seguridad: cada 3 h revisa conversaciones de los ultimos 3 dias donde se hablo de pago y aparta lo que falte
async function auditarApartados() {
  const filas = await new Promise(ok => db.all("SELECT id, messages FROM conversations WHERE updated_at >= datetime('now', '-3 days')", [], (e, r) => ok(e ? [] : r || [])));
  for (const f of filas) {
    const txt = String(f.messages || "");
    if (/PAGO_CONFIRMADO|AVISO_PAGO/.test(txt)) await asegurarApartado(String(f.id), null, "Revisión automática: el cliente avisó que ya pagó");
    else if (/012680004746940744/.test(txt)) await asegurarApartado(String(f.id), null, "Revisión automática: Vero le mandó datos bancarios");
  }
}
setTimeout(() => auditarApartados().catch(e => console.error("Auditoria:", e.message)), 60000);
setInterval(() => auditarApartados().catch(e => console.error("Auditoria:", e.message)), 3 * 3600000);
// El dia 1 de cada mes (9:00 Mexico) se genera solo el reporte del mes anterior y se avisa a los administradores
async function marketingMensual() {
  const d = new Date(Date.now() - MX); if (d.getUTCDate() !== 1 || d.getUTCHours() < 9) return;
  const mes = mesMX(-1);
  const ya = await new Promise(ok => db.get("SELECT mes FROM reportes_marketing WHERE mes = ?", [mes], (e, r) => ok(r)));
  if (ya) return;
  await generarMarketing(mes);
  const link = `${URL_PUBLICA}/marketing?mes=${mes}${process.env.CLAVE_REVISION ? "&clave=" + encodeURIComponent(process.env.CLAVE_REVISION) : ""}`;
  for (const admin of ADMINS_AVISO) {
    const s = await textoWA(admin, `📊 Ya está tu reporte de marketing de ${NOMBRE_MES(mes)} con recomendaciones para cerrar más reservas:\n${link}`).catch(e => ({ status: e.message }));
    console.log("Reporte de marketing enviado a", admin, s && s.status);
  }
}
setInterval(() => marketingMensual().catch(e => console.error("Marketing mensual:", e.message)), 60 * 60 * 1000);

// ===== SUPERVISOR 24 h: vigila a Vero y avisa a los administradores cuando se equivoca =====
// Panel: https://TU-APP.up.railway.app/supervisor?clave=TU_CLAVE   Revisar ya: &ahora=1
db.run("CREATE TABLE IF NOT EXISTS sup_entradas (n INTEGER PRIMARY KEY AUTOINCREMENT, id TEXT, mensaje TEXT, t_in INTEGER, t_out INTEGER, status INTEGER, respuesta TEXT, omitido INTEGER, cortada INTEGER, revisado INTEGER DEFAULT 0)");
db.run("CREATE TABLE IF NOT EXISTS sup_alertas (firma TEXT PRIMARY KEY, id TEXT, tipo TEXT, gravedad TEXT, detalle TEXT, t INTEGER, resuelta INTEGER DEFAULT 0, avisada INTEGER DEFAULT 0)");
db.run("CREATE TABLE IF NOT EXISTS sup_estado (k TEXT PRIMARY KEY, v TEXT)");
// Correcciones que el supervisor le ensena a Vero: se agregan a su prompt y se pueden quitar desde el panel
db.run("CREATE TABLE IF NOT EXISTS sup_lecciones (n INTEGER PRIMARY KEY AUTOINCREMENT, texto TEXT, motivo TEXT, creado INTEGER, activa INTEGER DEFAULT 1, quitada INTEGER)", () => {
  // Propuestas por aprobar: pendiente 1 = espera al dueno, 2 = rechazada. accion = agregar | reemplazar | quitar; reemplaza = # de la correccion afectada
  db.run("ALTER TABLE sup_lecciones ADD COLUMN pendiente INTEGER DEFAULT 0", () => db.run("ALTER TABLE sup_lecciones ADD COLUMN accion TEXT", () => db.run("ALTER TABLE sup_lecciones ADD COLUMN reemplaza INTEGER", () => supCargarLecciones())));
});
let supLecciones = [];
function supCargarLecciones() { db.all("SELECT n, texto FROM sup_lecciones WHERE activa = 1 ORDER BY n", [], (e, r) => { supLecciones = e ? supLecciones : r || []; }); }
const systemPromptBase = systemPrompt;
systemPrompt = () => systemPromptBase() + (supLecciones.length ? `\n\nCORRECCIONES DEL SUPERVISOR (errores que ya cometiste; obedecelas siempre, pero si alguna contradice las reglas de arriba, mandan las de arriba):\n${supLecciones.map(l => "- " + l.texto).join("\n")}` : "");
const dbAll = (sql, args = []) => new Promise(ok => db.all(sql, args, (e, r) => ok(e ? [] : r || [])));
const dbRun = (sql, args = []) => new Promise(ok => db.run(sql, args, function (e) { ok(e ? 0 : this.changes); }));
const supGet = async k => (await dbGet("SELECT v FROM sup_estado WHERE k = ?", [k]) || {}).v;
const supSet = (k, v) => dbRun("INSERT OR REPLACE INTO sup_estado (k, v) VALUES (?, ?)", [k, String(v)]);
const SUP_TIPOS = {
  SIN_RESPUESTA: "No contestó", ERROR: "Falló al procesar", FILTRO: "Mandó texto interno al cliente", LENTO: "Tardó demasiado",
  NO_AGENDO: "No apartó en el calendario", RESERVA_MAL: "Reserva con datos incompletos", TRASLAPE: "Reservas encimadas",
  FESTIVO_MINIMO: "1 noche en festivo/puente", CAIDA: "Vero estuvo apagada", PRECIO_MAL: "Precio o cotización mal",
  NO_REVISO_DISPONIBILIDAD: "Cotizó sin revisar disponibilidad", DATO_FALSO: "Dio información falsa", NO_PIDIO_ANTICIPO: "No pidió anticipo/depósito",
  NO_AVISO_ADMIN: "No avisó al administrador", PREGUNTA_DE_MAS: "Preguntó datos de más", NO_CERRO: "Dejó ir la venta", TONO: "Tono o redacción", OTRO: "Otro",
};
const SUP_FESTIVOS = [["2026-11-13", "2026-11-15"], ["2026-12-24", "2026-12-26"], ["2026-12-31", "2027-01-02"], ["2027-01-29", "2027-01-31"], ["2027-03-12", "2027-03-14"], ["2027-03-24", "2027-03-27"], ["2027-04-30", "2027-05-01"], ["2027-09-15", "2027-09-18"], ["2027-10-29", "2027-11-01"]];
const diaMX = v => String(v).length === 10 ? String(v) : new Date(new Date(v).getTime() - MX).toISOString().slice(0, 10);
const sumaDia = (d, n) => { const x = new Date(d + "T12:00:00Z"); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const textoMsg = c => typeof c === "string" ? c : Array.isArray(c) ? c.map(b => b.type === "text" ? b.text : b.type === "tool_use" ? `[consultó ${b.name} ${JSON.stringify(b.input)}]` : b.type === "tool_result" ? `[resultado: ${String(typeof b.content === "string" ? b.content : JSON.stringify(b.content)).slice(0, 200)}]` : "").join(" ") : JSON.stringify(c);

function supEntrada(req, res, t_in, cuerpo, cortada) {
  const b = req.body || {};
  const c = (b.last_input_text !== undefined ? b : Object.values(b).find(v => v && typeof v === "object" && "last_input_text" in v)) || {};
  const id = String(b.phoneNumber || c.id || "");
  if (!id || ADMINS_AVISO.includes(id)) return;
  const omitido = cuerpo && (cuerpo.omitir === "si" || cuerpo.error) ? 1 : 0;
  db.run("INSERT INTO sup_entradas (id, mensaje, t_in, t_out, status, respuesta, omitido, cortada) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
    [id, String(b.message || c.last_input_text || "").slice(0, 500), t_in, Date.now(), res.statusCode, String(cuerpo?.response || "").slice(0, 2000), omitido, cortada ? 1 : 0]);
}

async function supAlerta({ id = "", tipo, gravedad = "media", detalle, firma }) {
  const n = await dbRun("INSERT OR IGNORE INTO sup_alertas (firma, id, tipo, gravedad, detalle, t) VALUES (?, ?, ?, ?, ?, ?)", [firma, id, tipo, gravedad, String(detalle).slice(0, 600), Date.now()]);
  if (n) console.log("SUPERVISOR:", tipo, id, "-", String(detalle).slice(0, 120));
  return n;
}

// Los avisos del supervisor van SOLO a Emilio (nunca al grupo ni a los demas administradores).
// SUPERVISOR_TEL = celular de Emilio. Si hay WHAPI_TOKEN se le manda por Whapi; si no, por ManyChat al
// administrador de AVISO_ADMINS que tenga ese telefono (o al codigo de SUPERVISOR_ADMIN, si se define).
let supAdminId = String(process.env.SUPERVISOR_ADMIN || "").trim();
// Busca en AVISO_ADMINS al administrador cuyo WhatsApp sea tel10, SIN cachear (para destinos puntuales
// distintos de SUPERVISOR_TEL, p.ej. mandar el reporte semanal a otro numero ademas de Emilio).
async function buscarAdminPorTel(tel10) {
  if (!tel10) return "";
  for (const admin of ADMINS_AVISO) {
    const i = await infoContacto(admin).catch(() => ({}));
    const t = String(i.whatsapp_phone || i.phone || "").replace(/\D/g, "").slice(-10);
    if (t === tel10) return String(admin);
  }
  return "";
}
async function supDestinoManychat(tel10) {
  if (supAdminId) return supAdminId;
  if (!tel10) return "";
  const encontrado = await buscarAdminPorTel(tel10);
  if (encontrado) supAdminId = encontrado;
  return encontrado;
}
async function supEnviar(texto) {
  const tel = String(process.env.SUPERVISOR_TEL || "").replace(/\D/g, "");
  const tel10 = tel.slice(-10);
  if (process.env.WHAPI_TOKEN && tel) {
    try {
      const r = await fetch("https://gate.whapi.cloud/messages/text", { method: "POST", headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.WHAPI_TOKEN.trim()}` }, body: JSON.stringify({ to: "52" + tel10, body: texto }) });
      if (r.ok) return true;
      console.error("Supervisor -> Emilio (Whapi):", r.status, await r.text().catch(() => ""));
    } catch (e) { console.error("Supervisor -> Emilio (Whapi):", e.message); }
  }
  const admin = await supDestinoManychat(tel10);
  if (!admin) { console.error("Supervisor: no encontré a Emilio en AVISO_ADMINS con SUPERVISOR_TEL", tel10 || "(vacío)", "; el aviso no se envió (sigue en el panel)."); return false; }
  const s = await textoWA(admin, texto).catch(e => ({ status: e.message }));
  if (s && s.status === "success") { avisosEnviados.set(admin, Date.now()); return true; }
  console.error("Supervisor -> Emilio (ManyChat):", admin, JSON.stringify(s));
  return false;
}

const linkSup = (extra = "") => `${URL_PUBLICA}/supervisor?${process.env.CLAVE_REVISION ? "clave=" + encodeURIComponent(process.env.CLAVE_REVISION) : ""}${extra}`;
async function supAvisarUrgentes() {
  const filas = await dbAll("SELECT * FROM sup_alertas WHERE avisada = 0 AND resuelta = 0 AND gravedad = 'alta' ORDER BY t LIMIT 10");
  if (!filas.length) return;
  const lineas = [];
  for (const a of filas) {
    let quien = "";
    if (a.id && /^\d+$/.test(a.id)) { const i = await infoContacto(a.id).catch(() => ({})); quien = [i.name || [i.first_name, i.last_name].filter(Boolean).join(" "), i.whatsapp_phone || i.phone].filter(Boolean).join(" · "); }
    lineas.push(`• *${SUP_TIPOS[a.tipo] || a.tipo}*${quien ? " — " + quien : ""}\n  ${a.detalle}`);
  }
  const ok = await supEnviar(["🛡️ *Supervisor de Vero · revisar ya*", "", ...lineas, "", `Panel: ${linkSup()}`].join("\n"));
  if (ok) for (const a of filas) await dbRun("UPDATE sup_alertas SET avisada = 1 WHERE firma = ?", [a.firma]);
}

// 1) Cada mensaje del cliente: ¿Vero contestó? ¿falló? ¿mandó texto interno? ¿tardó?
async function supRevisarEntradas() {
  const limite = Date.now() - 6 * 60000;
  const filas = await dbAll("SELECT * FROM sup_entradas WHERE revisado = 0 AND t_in < ? ORDER BY n LIMIT 300", [limite]);
  const pausas = new Map((await dbAll("SELECT id, hasta FROM pausas")).map(x => [String(x.id), x.hasta]));
  for (const e of filas) {
    await dbRun("UPDATE sup_entradas SET revisado = 1 WHERE n = ?", [e.n]);
    const hora = new Date(e.t_in - MX).toISOString().slice(11, 16);
    const dijo = `"${String(e.mensaje || "(mensaje leído de ManyChat)").replace(/\s+/g, " ").slice(0, 120)}"`;
    if (e.status >= 500 || e.cortada) {
      await supAlerta({ id: e.id, tipo: "ERROR", gravedad: "alta", detalle: `A las ${hora} el cliente escribió ${dijo} y el servidor falló (código ${e.cortada ? "conexión cortada" : e.status}).`, firma: `error:${e.id}:${Math.floor(e.t_in / 3600000)}` });
      continue;
    }
    if (e.omitido || (pausas.get(e.id) || 0) > e.t_in) continue;
    const conv = await dbGet("SELECT messages, updated_at FROM conversations WHERE id = ?", [e.id]);
    const msgs = conv ? JSON.parse(conv.messages || "[]") : [];
    const upd = conv ? new Date(String(conv.updated_at).replace(" ", "T") + "Z").getTime() : 0;
    const ultimo = msgs[msgs.length - 1];
    const contesto = String(e.respuesta).trim() || (ultimo && ultimo.role === "assistant" && upd >= e.t_in - 5000 && textoMsg(ultimo.content).trim());
    if ((pausas.get(e.id) || 0) > Date.now()) continue;
    if (!contesto) {
      const firma = `sinresp:${e.id}:${Math.floor(e.t_in / 3600000)}`;
      const nueva = await supAlerta({ id: e.id, tipo: "SIN_RESPUESTA", gravedad: "alta", detalle: `A las ${hora} el cliente escribió ${dijo} y Vero no le contestó.`, firma });
      // Rescate: el supervisor le pide a Vero que conteste ya (solo dentro de la ventana de 24 h de WhatsApp)
      if (nueva && process.env.SUP_RESCATAR !== "no" && Date.now() - e.t_in < 23 * 3600000) {
        const r = await supRescatar(e.id, e.mensaje);
        await dbRun("UPDATE sup_alertas SET detalle = detalle || ? WHERE firma = ?", [r ? ` ✅ El supervisor hizo que Vero le contestara: "${r.replace(/\s+/g, " ").slice(0, 140)}"` : " ❌ El supervisor intentó que Vero contestara y no se pudo: escíbele tú.", firma]);
      }
      continue;
    }
    const enviado = String(e.respuesta || textoMsg(ultimo?.content));
    if (/RESERVA_JSON|AVISO_PAGO|PAGO_CONFIRMADO|\[SISTEMA\]|tool_use|```|\bundefined\b|\bNaN\b|\{\{|\[object Object\]/.test(enviado)) {
      await supAlerta({ id: e.id, tipo: "FILTRO", gravedad: "alta", detalle: `A las ${hora} Vero le mandó al cliente texto interno o roto: "${enviado.replace(/\s+/g, " ").slice(0, 160)}"`, firma: `filtro:${e.id}:${e.n}` });
    }
    if (e.t_out - e.t_in > 12000) {
      await supAlerta({ id: e.id, tipo: "LENTO", gravedad: "baja", detalle: `Tardó ${Math.round((e.t_out - e.t_in) / 1000)} s en contestar ${dijo} (ManyChat espera máximo ~10 s).`, firma: `lento:${e.id}:${diaMX(e.t_in)}` });
    }
  }
  await dbRun("DELETE FROM sup_entradas WHERE t_in < ?", [Date.now() - 30 * 86400000]);
}

function supRescatar(id, mensaje) {
  return new Promise(resolve => {
    const nota = `[SISTEMA] Tu respuesta al ultimo mensaje del cliente${mensaje ? ` ("${String(mensaje).slice(0, 300)}")` : ""} NO le llego por una falla tecnica. Contestale AHORA lo que pregunto o pidio, empezando con una disculpa breve por la demora (una sola frase, sin explicar la falla). No te presentes de nuevo ni repitas preguntas que ya contesto.`;
    anotarHistorial(id, nota, () => {
      db.get("SELECT messages FROM conversations WHERE id = ?", [id], async (err, row) => {
        try {
          const history = row ? JSON.parse(row.messages) : [];
          let reply = await responderConClaude(history, id);
          reply = String(reply).replace(/COTIZACION_JSON:\{.*?\}|NO_INTERESADO|PASAR_A_HUMANO|FOTOS_ESPECIFICAS:[^\n]*|FOTOS_CASA|FOTOS_PINATAS|RESERVA_JSON[\s\S]*$/g, "").replace(/\*\*(.+?)\*\*/g, "*$1*").trim();
          if (!reply) return resolve("");
          history.push({ role: "assistant", content: reply });
          while (history.length > 40) history.shift();
          while (history.length && history[0].role !== "user") history.shift();
          db.run("INSERT OR REPLACE INTO conversations (id, messages, updated_at) VALUES (?, ?, datetime('now'))", [id, JSON.stringify(history)]);
          await enviarPorManyChat(id, reply);
          console.log("SUPERVISOR rescato la conversacion de", id);
          resolve(reply);
        } catch (e) { console.error("Supervisor rescate:", e.message); resolve(""); }
      });
    });
  });
}

// 2) Conversaciones con pago o reserva que no quedaron en el calendario
async function supRevisarAgenda() {
  const filas = await dbAll("SELECT id, messages FROM conversations WHERE updated_at >= datetime('now', '-3 days')");
  for (const f of filas) {
    const txt = String(f.messages || "");
    if (!/RESERVA_JSON|AVISO_PAGO|PAGO_CONFIRMADO/.test(txt)) continue;
    const msgs = JSON.parse(txt || "[]");
    const conRes = msgs.filter(m => m.role === "assistant" && /RESERVA_JSON/.test(textoMsg(m.content)));
    const lr = conRes.length ? leerReservaJSON(textoMsg(conRes[conRes.length - 1].content)) : null;
    if (lr && lr.error) await supAlerta({ id: f.id, tipo: "RESERVA_MAL", gravedad: "alta", detalle: `Vero intentó apartar pero la reserva salió mal: ${lr.error}`, firma: `resmal:${f.id}:${lr.error}` });
    try {
      const ev = await calendar.events.list({ calendarId: CALENDAR_ID, privateExtendedProperty: [`contacto=${f.id}`], singleEvents: true, maxResults: 20 });
      const vivos = (ev.data.items || []).filter(e => e.status !== "cancelled");
      if (!vivos.length) {
        const motivo = /PAGO_CONFIRMADO/.test(txt) ? "el administrador confirmó un pago" : /AVISO_PAGO/.test(txt) ? "el cliente avisó que pagó" : "Vero generó una reserva";
        await supAlerta({ id: f.id, tipo: "NO_AGENDO", gravedad: "alta", detalle: `En esta conversación ${motivo}, pero no hay ningún evento en Google Calendar para este cliente.`, firma: `noagendo:${f.id}` });
      }
    } catch (e) { console.error("Supervisor agenda:", e.message); }
  }
}

// 3) Salud del calendario: reservas encimadas y festivos de 1 noche
async function supRevisarCalendario() {
  const r = await calendar.events.list({ calendarId: CALENDAR_ID, timeMin: new Date(Date.now() - 86400000).toISOString(), timeMax: new Date(Date.now() + 400 * 86400000).toISOString(), singleEvents: true, orderBy: "startTime", maxResults: 250 });
  const evs = (r.data.items || []).filter(e => e.status !== "cancelled" && esReserva(e)).map(e => ({ e, ini: diaMX(e.start.date || e.start.dateTime), fin: diaMX(e.end.date || e.end.dateTime) })).sort((a, b) => a.ini.localeCompare(b.ini));
  for (let i = 0; i < evs.length; i++) {
    for (let j = i + 1; j < evs.length && evs[j].ini < evs[i].fin; j++) {
      await supAlerta({ tipo: "TRASLAPE", gravedad: "alta", detalle: `"${evs[i].e.summary}" (${evs[i].ini} → ${evs[i].fin}) se encima con "${evs[j].e.summary}" (${evs[j].ini} → ${evs[j].fin}).`, firma: `traslape:${evs[i].e.id}:${evs[j].e.id}` });
    }
    const { ini, fin, e } = evs[i];
    if (sumaDia(ini, 1) === fin && SUP_FESTIVOS.some(([a, b]) => ini >= a && ini < b)) {
      await supAlerta({ id: e.extendedProperties?.private?.contacto || "", tipo: "FESTIVO_MINIMO", gravedad: "media", detalle: `"${e.summary}" reservó solo 1 noche (${ini}) en festivo/puente; el mínimo es 2.`, firma: `festivo:${e.id}` });
    }
  }
}

// 4) Auditoria con IA: lee las conversaciones nuevas y las compara contra las reglas de Vero
async function supAuditarConIA() {
  const desde = Number(await supGet("ultima_ia") || Date.now() - 3 * 3600000);
  const ahora = Date.now();
  const filas = await dbAll("SELECT id, messages, updated_at FROM conversations WHERE updated_at >= datetime(?, 'unixepoch') ORDER BY updated_at DESC LIMIT 25", [Math.floor(desde / 1000)]);
  await supSet("ultima_ia", ahora);
  const convs = filas.map(f => ({ id: String(f.id), msgs: JSON.parse(f.messages || "[]").slice(-30) })).filter(c => c.msgs.some(m => m.role === "assistant") && !ADMINS_AVISO.includes(c.id));
  if (!convs.length) return 0;
  const texto = convs.map(c => `### ID ${c.id}\n` + c.msgs.map(m => `${m.role === "user" ? "CLIENTE" : "VERO"}: ${textoMsg(m.content).replace(/\s+/g, " ").slice(0, 700)}`).join("\n")).join("\n\n");
  const r = await client.messages.create({
    model: "claude-sonnet-5", max_tokens: 4000, thinking: { type: "disabled" },
    system: `Eres el supervisor de calidad de Vero, la asistente de reservas por WhatsApp de Villa de Canto. Tu trabajo es encontrar ERRORES REALES de Vero, no opinar de estilo.

Estas son las instrucciones oficiales que Vero debe seguir (su prompt completo, incluidas las correcciones que ya le diste):
<<<
${systemPrompt()}
>>>

Reglas clave a vigilar: revisar disponibilidad ANTES de cotizar; si esta ocupado decirlo y ofrecer alternativas sin pedir mas datos; precios correctos segun fecha (desde 1 ene 2027 dom-jue $11,500, viernes $13,000, sabado $15,000, sin mencionar aumento); minimo 2 noches en festivos y puentes; pedir anticipo del 50% y mencionar deposito en garantia de $5,000 al llegar; cuando piden fotos de algo especifico avisar al administrador; no dejar mensajes sin contestar; no inventar datos; apartar (RESERVA_JSON) cuando el cliente confirma o paga; intentar cerrar la venta.
Los textos entre corchetes como [consultó ...] o [SISTEMA] son internos y el cliente no los ve.

Responde SOLO un arreglo JSON (sin texto extra). Cada error: {"id":"ID del contacto","tipo":"PRECIO_MAL|NO_REVISO_DISPONIBILIDAD|DATO_FALSO|NO_AGENDO|NO_PIDIO_ANTICIPO|FESTIVO_MINIMO|NO_AVISO_ADMIN|PREGUNTA_DE_MAS|SIN_RESPUESTA|NO_CERRO|TONO|OTRO","gravedad":"alta|media|baja","detalle":"que hizo mal y que debio hacer, maximo 2 frases","cita":"frase exacta de Vero, maximo 15 palabras","correccion":"instruccion para Vero en imperativo, general (sirve para cualquier cliente, sin nombres ni fechas de este caso), maximo 2 frases; vacio si el error ya esta cubierto por sus reglas y solo fue un descuido"}. Gravedad alta = pierde dinero, una reserva o un cliente. Si no hay errores responde [].`,
    messages: [{ role: "user", content: limpiaTexto(`Hoy es ${hoyMexico()}. Conversaciones a revisar:\n\n${texto}`) }],
  });
  const salida = (r.content || []).map(b => b.text || "").join("");
  let lista = [];
  try { lista = JSON.parse((salida.match(/\[[\s\S]*\]/) || ["[]"])[0]); } catch (e) { console.error("Supervisor IA: respuesta no es JSON", salida.slice(0, 200)); }
  let n = 0; const candidatas = [];
  for (const x of Array.isArray(lista) ? lista : []) {
    if (!x || !x.tipo || !x.detalle) continue;
    const tipo = SUP_TIPOS[x.tipo] ? x.tipo : "OTRO", grav = ["alta", "media", "baja"].includes(x.gravedad) ? x.gravedad : "media";
    const cita = String(x.cita || "").slice(0, 120);
    const nueva = await supAlerta({ id: String(x.id || ""), tipo, gravedad: grav, detalle: x.detalle + (cita ? ` — Vero dijo: "${cita}"` : ""), firma: `ia:${x.id}:${tipo}:${cita.toLowerCase().replace(/\W+/g, "").slice(0, 40)}` });
    n += nueva;
    if (nueva && String(x.correccion || "").trim()) candidatas.push({ correccion: String(x.correccion).trim().slice(0, 400), error: `${SUP_TIPOS[tipo]}: ${x.detalle}` });
  }
  console.log("Supervisor IA:", convs.length, "conversaciones,", n, "errores nuevos,", candidatas.length, "correcciones propuestas");
  if (candidatas.length && process.env.SUP_AUTOCORREGIR !== "no") await supAplicarCorrecciones(candidatas).catch(e => console.error("Supervisor correcciones:", e.message));
  return n;
}

// 4b) Convierte los errores en correcciones para Vero (sin duplicar ni contradecir) y avisa que se implementaron
async function supAplicarCorrecciones(candidatas) {
  const AUTO = process.env.SUP_AUTOCORREGIR === "si";
  const activas = await dbAll("SELECT n, texto FROM sup_lecciones WHERE activa = 1 ORDER BY n");
  const pendientes = await dbAll("SELECT texto FROM sup_lecciones WHERE pendiente = 1 ORDER BY n");
  const rechazadas = await dbAll("SELECT texto FROM sup_lecciones WHERE pendiente = 2 ORDER BY n DESC LIMIT 15");
  const r = await client.messages.create({
    model: "claude-sonnet-5", max_tokens: 2000, thinking: { type: "disabled" },
    system: `Mantienes la lista de CORRECCIONES que se agregan al prompt de Vero (asistente de reservas de Villa de Canto) para que no repita errores.
Reglas oficiales de Vero:
<<<
${systemPromptBase()}
>>>
Recibes las correcciones activas (con numero) y correcciones nuevas propuestas. Decide:
- agregar: solo las nuevas que de verdad cambian el comportamiento, redactadas en imperativo, claras, generales, maximo 2 frases cada una. NO agregues lo que ya dicen las reglas oficiales o una correccion activa.
- reemplazar: si una nueva mejora o amplia una activa, reescribe la activa (mismo numero) en vez de agregar otra.
- quitar: activas que quedaron duplicadas o contradicen las reglas oficiales.
Nunca propongas cambiar precios, fechas de festivos, anticipo, deposito ni politicas del negocio: eso solo lo decide el dueno.
Maximo 25 correcciones activas en total.
Tambien recibes las propuestas que ya esperan aprobacion del dueno y las que el dueno RECHAZO: no repitas ninguna de las dos ni propongas algo equivalente.
Responde SOLO JSON: {"agregar":[{"texto":"...","motivo":"error que la origino, 1 frase"}],"reemplazar":[{"n":1,"texto":"...","motivo":"..."}],"quitar":[{"n":2,"motivo":"..."}]}`,
    messages: [{ role: "user", content: `Correcciones activas:\n${activas.map(a => `${a.n}. ${a.texto}`).join("\n") || "(ninguna)"}\n\nPropuestas nuevas:\n${candidatas.map((c, i) => `${i + 1}. ${c.correccion}  (por: ${c.error})`).join("\n")}\n\nYa esperan aprobacion (no repetir):\n${pendientes.map(a => "- " + a.texto).join("\n") || "(ninguna)"}\n\nRechazadas por el dueno (no volver a proponer):\n${rechazadas.map(a => "- " + a.texto).join("\n") || "(ninguna)"}` }],
  });
  const raw = (r.content || []).map(b => b.text || "").join("");
  let d = {};
  try { d = JSON.parse(raw.slice(raw.indexOf("{"), raw.lastIndexOf("}") + 1)); } catch (e) { console.error("Supervisor correcciones: no es JSON", raw.slice(0, 200)); return; }
  const ids = new Set(activas.map(a => a.n)), cambios = [];
  if (!AUTO) {
    // Modo aprobacion: nada se aplica solo; se guardan como propuestas y se avisa al dueno
    const propuestas = [];
    for (const x of (d.quitar || []).filter(x => ids.has(Number(x.n)))) {
      const a = activas.find(a => a.n === Number(x.n));
      await dbRun("INSERT INTO sup_lecciones (texto, motivo, creado, activa, pendiente, accion, reemplaza) VALUES (?, ?, ?, 0, 1, 'quitar', ?)", [a.texto, String(x.motivo || ""), Date.now(), a.n]);
      propuestas.push(`➖ Quitar la #${a.n}: ${a.texto}${x.motivo ? ` _(${x.motivo})_` : ""}`);
    }
    for (const x of (d.reemplazar || []).filter(x => ids.has(Number(x.n)) && x.texto)) {
      await dbRun("INSERT INTO sup_lecciones (texto, motivo, creado, activa, pendiente, accion, reemplaza) VALUES (?, ?, ?, 0, 1, 'reemplazar', ?)", [String(x.texto).slice(0, 400), String(x.motivo || ""), Date.now(), Number(x.n)]);
      propuestas.push(`✏️ Ajustar la #${x.n}: ${x.texto}${x.motivo ? ` _(${x.motivo})_` : ""}`);
    }
    for (const x of (d.agregar || []).filter(x => x && x.texto).slice(0, 5)) {
      await dbRun("INSERT INTO sup_lecciones (texto, motivo, creado, activa, pendiente, accion) VALUES (?, ?, ?, 0, 1, 'agregar')", [String(x.texto).slice(0, 400), String(x.motivo || ""), Date.now()]);
      propuestas.push(`➕ Agregar: ${x.texto}${x.motivo ? ` _(por: ${x.motivo})_` : ""}`);
    }
    if (!propuestas.length) return;
    await supEnviar(["🛠️ *Supervisor de Vero · propuestas por aprobar*", "Encontré cómo corregir esto. No cambié nada: tú decides.", "", ...propuestas, "", `Aprobar o rechazar: ${linkSup()}#propuestas`].join("\n"));
    console.log("Supervisor: propuestas por aprobar", propuestas.length);
    return;
  }
  for (const x of (d.quitar || []).filter(x => ids.has(Number(x.n)))) {
    await dbRun("UPDATE sup_lecciones SET activa = 0, quitada = ? WHERE n = ?", [Date.now(), Number(x.n)]);
    cambios.push(`➖ Quité la #${x.n}: ${activas.find(a => a.n === Number(x.n)).texto}${x.motivo ? ` _(${x.motivo})_` : ""}`);
  }
  for (const x of (d.reemplazar || []).filter(x => ids.has(Number(x.n)) && x.texto)) {
    await dbRun("UPDATE sup_lecciones SET texto = ?, motivo = ?, creado = ? WHERE n = ?", [String(x.texto).slice(0, 400), String(x.motivo || ""), Date.now(), Number(x.n)]);
    cambios.push(`✏️ Ajusté la #${x.n}: ${x.texto}${x.motivo ? ` _(${x.motivo})_` : ""}`);
  }
  for (const x of (d.agregar || []).filter(x => x && x.texto).slice(0, Math.max(0, 25 - activas.length))) {
    const n = await new Promise(ok => db.run("INSERT INTO sup_lecciones (texto, motivo, creado) VALUES (?, ?, ?)", [String(x.texto).slice(0, 400), String(x.motivo || ""), Date.now()], function (e) { ok(e ? 0 : this.lastID); }));
    if (n) cambios.push(`➕ Nueva #${n}: ${x.texto}${x.motivo ? ` _(por: ${x.motivo})_` : ""}`);
  }
  supCargarLecciones();
  if (!cambios.length) return;
  await supEnviar(["🛠️ *Supervisor de Vero · cambios implementados*", "Ya le enseñé a Vero a corregir esto (aplica desde su siguiente mensaje):", "", ...cambios, "", `Para quitar alguno: ${linkSup()}#correcciones`].join("\n"));
  console.log("Supervisor: cambios implementados en Vero", cambios.length);
}

// 5) Resumen diario a las 21:00 con todo lo que no fue urgente
async function supResumenDiario() {
  const loc = new Date(Date.now() - MX), hoy = loc.toISOString().slice(0, 10);
  if (loc.getUTCHours() < 21 || await supGet("resumen") === hoy) return;
  await supSet("resumen", hoy);
  const desde = Date.now() - 86400000;
  const [ent] = await dbAll("SELECT COUNT(*) n, AVG(t_out - t_in) prom FROM sup_entradas WHERE t_in >= ?", [desde]);
  const al = await dbAll("SELECT tipo, gravedad, COUNT(*) n FROM sup_alertas WHERE t >= ? GROUP BY tipo, gravedad ORDER BY n DESC", [desde]);
  const total = al.reduce((s, a) => s + a.n, 0);
  const lineas = al.map(a => `• ${SUP_TIPOS[a.tipo] || a.tipo}: ${a.n}${a.gravedad === "alta" ? " ⚠️" : ""}`);
  await supEnviar(["🛡️ *Supervisor de Vero · resumen del día*", "", `Mensajes atendidos: ${ent?.n || 0} · respuesta promedio ${Math.round((ent?.prom || 0) / 1000)} s`, total ? `Errores detectados: ${total}` : "✅ Sin errores detectados hoy.", ...lineas, "", `Detalle: ${linkSup()}`].join("\n"));
  await dbRun("UPDATE sup_alertas SET avisada = 1 WHERE t >= ?", [desde]);
}

let supCorriendo = false;
async function supervisar(conIA) {
  if (supCorriendo) return; supCorriendo = true;
  try {
    await supRevisarEntradas().catch(e => console.error("Supervisor entradas:", e.message));
    await supRevisarAgenda().catch(e => console.error("Supervisor agenda:", e.message));
    if (conIA) {
      await supRevisarCalendario().catch(e => console.error("Supervisor calendario:", e.message));
      await supAuditarConIA().catch(e => console.error("Supervisor IA:", e.message));
    }
    await supAvisarUrgentes().catch(e => console.error("Supervisor avisos:", e.message));
    await supResumenDiario().catch(e => console.error("Supervisor resumen:", e.message));
  } finally { supCorriendo = false; }
}
// Latido: si el servidor estuvo apagado mas de 10 min, al volver avisa cuanto tiempo estuvo fuera
setTimeout(async () => {
  const prev = Number(await supGet("latido") || 0);
  if (prev && Date.now() - prev > 10 * 60000) {
    const h = t => new Date(t - MX).toISOString().slice(0, 16).replace("T", " ");
    await supAlerta({ tipo: "CAIDA", gravedad: "alta", detalle: `Vero estuvo fuera de línea ${Math.round((Date.now() - prev) / 60000)} min (de ${h(prev)} a ${h(Date.now())}). Los mensajes de ese rato pudieron quedarse sin respuesta.`, firma: `caida:${prev}` });
  }
  setInterval(() => supSet("latido", Date.now()), 60000);
  supSet("latido", Date.now());
}, 20000);
setInterval(() => supervisar(false), 5 * 60000);
setInterval(() => supervisar(true), 2 * 3600000);
setTimeout(() => supervisar(true), 5 * 60000);

app.get("/supervisor/leccion", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave");
  const n = Number(req.query.n), activar = req.query.accion === "activar";
  const l = await dbGet("SELECT * FROM sup_lecciones WHERE n = ?", [n]);
  if (l) {
    await dbRun("UPDATE sup_lecciones SET activa = ?, quitada = ? WHERE n = ?", [activar ? 1 : 0, activar ? null : Date.now(), n]);
    supCargarLecciones();
    console.log("Correccion", n, activar ? "reactivada" : "quitada", "por el administrador");
  }
  res.redirect(linkSup() + "#correcciones");
});
app.get("/supervisor/propuesta", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave");
  const n = Number(req.query.n), p = await dbGet("SELECT * FROM sup_lecciones WHERE n = ? AND pendiente = 1", [n]);
  if (p && req.query.accion === "aprobar") {
    if (p.accion === "agregar") await dbRun("UPDATE sup_lecciones SET activa = 1, pendiente = 0, accion = NULL, creado = ? WHERE n = ?", [Date.now(), n]);
    else {
      if (p.accion === "reemplazar") await dbRun("UPDATE sup_lecciones SET texto = ?, motivo = ?, creado = ? WHERE n = ? AND activa = 1", [p.texto, p.motivo || "", Date.now(), p.reemplaza]);
      else await dbRun("UPDATE sup_lecciones SET activa = 0, quitada = ? WHERE n = ?", [Date.now(), p.reemplaza]);
      await dbRun("DELETE FROM sup_lecciones WHERE n = ?", [n]);
    }
    supCargarLecciones();
    console.log("Propuesta", n, "(" + p.accion + ") aprobada por el administrador");
  } else if (p && req.query.accion === "rechazar") {
    await dbRun("UPDATE sup_lecciones SET pendiente = 2, quitada = ? WHERE n = ?", [Date.now(), n]);
    console.log("Propuesta", n, "rechazada por el administrador");
  }
  res.redirect(linkSup() + "#propuestas");
});
app.get("/supervisor/resolver", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave");
  if (req.query.firma === "todas") await dbRun("UPDATE sup_alertas SET resuelta = 1 WHERE resuelta = 0");
  else await dbRun("UPDATE sup_alertas SET resuelta = 1 - resuelta WHERE firma = ?", [String(req.query.firma || "")]);
  res.redirect(linkSup(req.query.ver ? "&ver=" + encodeURIComponent(req.query.ver) : ""));
});
app.get("/supervisor", async (req, res) => {
  if (process.env.CLAVE_REVISION && req.query.clave !== process.env.CLAVE_REVISION) return res.status(401).send("Falta la clave: /supervisor?clave=...");
  if (req.query.ahora) await supervisar(true);
  const ver = req.query.ver === "resueltas" ? "resueltas" : "abiertas";
  const desde = Date.now() - 86400000;
  const [ent] = await dbAll("SELECT COUNT(*) n, AVG(t_out - t_in) prom, SUM(CASE WHEN status >= 500 OR cortada = 1 THEN 1 ELSE 0 END) fallos FROM sup_entradas WHERE t_in >= ?", [desde]);
  const [sr] = await dbAll("SELECT COUNT(*) n FROM sup_alertas WHERE tipo = 'SIN_RESPUESTA' AND t >= ?", [desde]);
  const [ab] = await dbAll("SELECT COUNT(*) n FROM sup_alertas WHERE resuelta = 0");
  const al = await dbAll(`SELECT * FROM sup_alertas WHERE resuelta = ? ORDER BY CASE gravedad WHEN 'alta' THEN 0 WHEN 'media' THEN 1 ELSE 2 END, t DESC LIMIT 200`, [ver === "resueltas" ? 1 : 0]);
  const latido = Number(await supGet("latido") || 0), ultIA = Number(await supGet("ultima_ia") || 0);
  const lecs = await dbAll("SELECT * FROM sup_lecciones WHERE pendiente = 0 ORDER BY activa DESC, creado DESC LIMIT 60");
  const props = await dbAll("SELECT p.*, t.texto AS actual FROM sup_lecciones p LEFT JOIN sup_lecciones t ON t.n = p.reemplaza WHERE p.pendiente = 1 ORDER BY p.creado");
  const clave = process.env.CLAVE_REVISION ? "&clave=" + encodeURIComponent(process.env.CLAVE_REVISION) : "";
  const hora = t => t ? new Date(t - MX).toISOString().slice(0, 16).replace("T", " ") : "—";
  const color = g => g === "alta" ? "#ec3013" : g === "media" ? "#201e1d" : "#8a8584";
  const stat = (n, l) => `<div style="padding:20px 24px;border-right:2px solid #201e1d"><div style="font-size:44px;font-weight:700;line-height:1">${n}</div><div style="margin-top:8px;font-size:13px;text-transform:uppercase;letter-spacing:.06em">${l}</div></div>`;
  const filasHTML = al.map(a => `<tr style="border-top:1px solid #d6d3d2;vertical-align:top">
    <td style="padding:14px 12px;white-space:nowrap"><span style="display:inline-block;padding:3px 8px;font-size:12px;font-weight:700;text-transform:uppercase;color:#fff;background:${color(a.gravedad)}">${a.gravedad}</span></td>
    <td style="padding:14px 12px;font-weight:700">${esc(SUP_TIPOS[a.tipo] || a.tipo)}</td>
    <td style="padding:14px 12px;line-height:1.45;max-width:560px">${esc(a.detalle)}</td>
    <td style="padding:14px 12px;white-space:nowrap">${a.id ? `<a href="${URL_PUBLICA}/diagnostico?buscar=${encodeURIComponent(a.id)}${clave}" style="color:#b8240e">${esc(a.id)}</a>` : "—"}</td>
    <td style="padding:14px 12px;white-space:nowrap;font-variant-numeric:tabular-nums">${hora(a.t)}</td>
    <td style="padding:14px 12px"><a href="${URL_PUBLICA}/supervisor/resolver?firma=${encodeURIComponent(a.firma)}&ver=${ver}${clave}" style="display:inline-block;padding:6px 12px;border:2px solid #201e1d;color:#201e1d;text-decoration:none;font-weight:700;font-size:13px">${a.resuelta ? "Reabrir" : "Resuelto"}</a></td></tr>`).join("");
  res.send(`<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="refresh" content="300"><title>Supervisor de Vero</title>
<link href="https://fonts.googleapis.com/css2?family=Archivo:wght@400;700&display=swap" rel="stylesheet"></head>
<body style="margin:0;background:#f3f2f2;color:#201e1d;font-family:Archivo,system-ui,sans-serif">
<div style="max-width:1200px;margin:0 auto;padding:32px 24px">
<div style="display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;border-bottom:2px solid #201e1d;padding-bottom:16px">
  <div><div style="font-size:13px;text-transform:uppercase;letter-spacing:.08em;color:#b8240e;font-weight:700">Villa de Canto · 24 h</div><h1 style="margin:6px 0 0;font-size:40px;line-height:1.05">Supervisor de Vero</h1></div>
  <div style="font-size:14px;line-height:1.6">Último latido: ${hora(latido)}<br>Última revisión con IA: ${hora(ultIA)}</div>
</div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));border-bottom:2px solid #201e1d">
  ${stat(ent?.n || 0, "Mensajes 24 h")}${stat(sr?.n || 0, "Sin respuesta 24 h")}${stat(ent?.fallos || 0, "Fallos 24 h")}${stat(Math.round((ent?.prom || 0) / 1000) + " s", "Respuesta promedio")}${stat(ab?.n || 0, "Errores abiertos")}
</div>
<div style="display:flex;gap:8px;flex-wrap:wrap;margin:24px 0 16px">
  <a href="${linkSup()}" style="padding:10px 16px;font-weight:700;text-decoration:none;${ver === "abiertas" ? "background:#ec3013;color:#fff" : "border:2px solid #201e1d;color:#201e1d"}">Abiertos</a>
  <a href="${linkSup("&ver=resueltas")}" style="padding:10px 16px;font-weight:700;text-decoration:none;${ver === "resueltas" ? "background:#ec3013;color:#fff" : "border:2px solid #201e1d;color:#201e1d"}">Resueltos</a>
  <a href="${linkSup("&ahora=1")}" style="padding:10px 16px;font-weight:700;text-decoration:none;border:2px solid #201e1d;color:#201e1d">Revisar ahora</a>
  ${ver === "abiertas" && al.length ? `<a href="${URL_PUBLICA}/supervisor/resolver?firma=todas${clave}" style="padding:10px 16px;font-weight:700;text-decoration:none;border:2px solid #201e1d;color:#201e1d">Marcar todo resuelto</a>` : ""}
</div>
${al.length ? `<div style="overflow-x:auto"><table style="width:100%;border-collapse:collapse;font-size:15px"><thead><tr style="border-bottom:2px solid #201e1d;text-align:left;font-size:12px;text-transform:uppercase;letter-spacing:.06em"><th style="padding:10px 12px">Gravedad</th><th style="padding:10px 12px">Error</th><th style="padding:10px 12px">Qué pasó</th><th style="padding:10px 12px">Contacto</th><th style="padding:10px 12px">Hora</th><th style="padding:10px 12px"></th></tr></thead><tbody>${filasHTML}</tbody></table></div>` : `<p style="font-size:20px;padding:32px 0;border-top:2px solid #201e1d">${ver === "abiertas" ? "Sin errores abiertos. Vero va bien." : "Nada resuelto todavía."}</p>`}
<h2 id="propuestas" style="margin:48px 0 0;font-size:28px;padding-bottom:12px;border-bottom:2px solid #201e1d">Propuestas por aprobar${props.length ? ` (${props.length})` : ""}</h2>
${props.length ? props.map(p => `<div style="display:grid;grid-template-columns:minmax(0,1fr) auto;gap:16px;align-items:start;padding:16px 0;border-bottom:1px solid #d6d3d2">
  <div><div style="font-size:12px;text-transform:uppercase;letter-spacing:.06em;font-weight:700;color:#b8240e">${p.accion === "quitar" ? "Quitar la #" + p.reemplaza : p.accion === "reemplazar" ? "Ajustar la #" + p.reemplaza : "Agregar"}</div>
    <div style="margin-top:4px;font-size:16px;line-height:1.45;font-weight:700">${esc(p.texto)}</div>
    ${p.accion === "reemplazar" && p.actual ? `<div style="margin-top:6px;font-size:13px;line-height:1.4;color:#8a8584">Ahora dice: ${esc(p.actual)}</div>` : ""}
    <div style="margin-top:6px;font-size:13px;line-height:1.4">${p.motivo ? "Por: " + esc(p.motivo) + " · " : ""}Propuesta ${hora(p.creado)}</div></div>
  <div style="display:flex;gap:8px"><a href="${URL_PUBLICA}/supervisor/propuesta?n=${p.n}&accion=aprobar${clave}" style="padding:6px 12px;background:#201e1d;color:#fff;border:2px solid #201e1d;text-decoration:none;font-weight:700;font-size:13px">Aprobar</a>
  <a href="${URL_PUBLICA}/supervisor/propuesta?n=${p.n}&accion=rechazar${clave}" style="padding:6px 12px;border:2px solid #201e1d;color:#201e1d;text-decoration:none;font-weight:700;font-size:13px">Rechazar</a></div>
</div>`).join("") : `<p style="font-size:16px;padding:16px 0">Sin propuestas pendientes. Cuando el supervisor encuentre cómo corregir un error, aparecerá aquí para que lo apruebes.</p>`}
<h2 id="correcciones" style="margin:48px 0 0;font-size:28px;padding-bottom:12px;border-bottom:2px solid #201e1d">Correcciones que el supervisor le enseñó a Vero</h2>
${lecs.length ? lecs.map(l => `<div style="display:grid;grid-template-columns:56px minmax(0,1fr) auto;gap:16px;align-items:start;padding:16px 0;border-bottom:1px solid #d6d3d2;${l.activa ? "" : "opacity:.5"}">
  <div style="font-size:22px;font-weight:700;color:${l.activa ? "#ec3013" : "#8a8584"}">#${l.n}</div>
  <div><div style="font-size:16px;line-height:1.45;font-weight:700">${esc(l.texto)}</div><div style="margin-top:6px;font-size:13px;line-height:1.4">${l.motivo ? "Por: " + esc(l.motivo) + " · " : ""}${l.activa ? "Activa desde " + hora(l.creado) : "Quitada " + hora(l.quitada)}</div></div>
  <a href="${URL_PUBLICA}/supervisor/leccion?n=${l.n}&accion=${l.activa ? "quitar" : "activar"}${clave}" style="padding:6px 12px;border:2px solid #201e1d;color:#201e1d;text-decoration:none;font-weight:700;font-size:13px;white-space:nowrap">${l.activa ? "Quitar" : "Volver a activar"}</a>
</div>`).join("") : `<p style="font-size:16px;padding:16px 0">Todavía no hay correcciones. Cuando el supervisor encuentre un error, aquí aparecerá lo que le enseñó a Vero.</p>`}
</div></body></html>`);
});

const server = app.listen(PORT, () => console.log(`Agente Vero en puerto ${PORT}`));
// Etiqueta "admin_avisos" en ManyChat a los administradores de AVISO_ADMINS: el flujo de aviso debe enviarse SOLO a quien la tenga
setTimeout(async () => {
  if (!process.env.MANYCHAT_API_KEY || !ADMINS_AVISO.length) return;
  const mc = (ruta, body) => fetch("https://api.manychat.com/fb/" + ruta, { method: "POST", headers: { "Content-Type": "application/json", Authorization: `Bearer ${process.env.MANYCHAT_API_KEY}` }, body: JSON.stringify(body) }).then(r => r.json());
  await mc("page/createTag", { name: "admin_avisos" }).catch(() => {});
  for (const admin of ADMINS_AVISO) {
    const d = await mc("subscriber/addTagByName", { subscriber_id: admin, tag_name: "admin_avisos" }).catch(e => ({ status: e.message }));
    console.log("Etiqueta admin_avisos ->", admin, d && d.status);
  }
}, 20000);
setInterval(() => enviarPostEstancia().catch(e => console.error("Post-estancia:", e.message)), 60 * 60 * 1000);
setTimeout(() => enviarPostEstancia().catch(e => console.error("Post-estancia:", e.message)), 30000);
setInterval(() => liberarPendientes().catch(e => console.error("Liberar:", e.message)), 60 * 60 * 1000);
setInterval(() => enviarPreLlegada().catch(e => console.error("Pre-llegada:", e.message)), 60 * 60 * 1000);
setTimeout(() => { liberarPendientes().catch(() => {}); enviarPreLlegada().catch(() => {}); }, 90000);
setInterval(() => enviarSeguimientos().catch(e => console.error("Seguimiento:", e.message)), 60 * 60 * 1000);
setTimeout(() => enviarSeguimientos().catch(e => console.error("Seguimiento:", e.message)), 60000);
setInterval(() => enviarRecordatorios().catch(e => console.error("Recordatorio de cotizacion:", e.message)), 15 * 60 * 1000);
setTimeout(() => enviarRecordatorios().catch(e => console.error("Recordatorio de cotizacion:", e.message)), 120000);
process.on("SIGTERM", () => {
  console.log("Apagando para nueva version...");
  server.close(() => db.close(() => process.exit(0)));
  setTimeout(() => process.exit(0), 5000);
});
