"use strict";

/* ============================================================
   CONFIGURACIÓN DE R19 MANAGEMENT
   ============================================================ */

/* Client ID de la aplicación registrada en Microsoft Entra. */
const MICROSOFT_CLIENT_ID = "c1dbd587-2951-42fd-b876-313cdd903dec";

/*
  Email del administrador por defecto. Ya no hace falta tocarlo aquí:
  se cambia desde la app, en Ajustes, y se guarda en OneDrive.
*/
const ADMIN_EMAIL = "PEGA_AQUI_EMAIL_ADMINISTRADOR";

const COMMUNITY_NAME = "Roble 19";

/*
  Dos comunidades distintas en el mismo edificio. Los nombres que salen en los
  informes y el email de cada administrador se cambian en Ajustes.
*/
const COMMUNITIES = [
  { id: "edificio", label: "Edificio", icon: "building", tone: "yellow", defaultName: "Comunidad de Propietarios Roble 19", noun: "edificio" },
  { id: "garaje", label: "Garaje", icon: "car", tone: "blue", defaultName: "Garaje Roble 19", noun: "garaje" }
];

const TASK_KINDS = [
  { id: "reparacion", label: "Reparación", section: "Reparaciones realizadas" },
  { id: "mejora", label: "Mejora", section: "Mejoras realizadas" }
];

const DOCUMENT_TYPES = [
  { id: "acta", label: "Acta", icon: "file", tone: "yellow", received: "Recibida" },
  { id: "cuentas", label: "Cuentas", icon: "euro", tone: "blue", received: "Recibidas" }
];

const MICROSOFT_AUTHORITY = "https://login.microsoftonline.com/consumers";
const MICROSOFT_SCOPES = ["User.Read", "Files.ReadWrite.AppFolder", "Mail.Send"];
/*
  Permiso extra que solo se pide si un correo a ADMON no cabe en un envío normal
  (muchas fotos o un PDF grande). Nunca se pide para los informes ni las actas.
*/
const MICROSOFT_LARGE_MAIL_SCOPES = ["Mail.ReadWrite", "Mail.Send"];

const GRAPH_URL = "https://graph.microsoft.com/v1.0";
const APP_FOLDER = "/me/drive/special/approot";
const CLOUD_DATABASE_FILE = "r19-management.json";
const STORAGE_KEY = "r19-management-data-v3";
const USERNAME_KEY = "r19-microsoft-username";
const SNOOZE_KEY = "r19-report-snooze-until";
const PENDING_SEND_KEY = "r19-pending-large-send";

const MAX_FILES_PER_TASK = 5;
const ATTENTION_DAYS = 7;

/* Las fotos se reducen antes de subirlas para que las 5 quepan en un solo correo a ADMON. */
const IMAGE_MAX_DIMENSION = 1600;
const IMAGE_QUALITY = 0.8;
const IMAGE_MIN_BYTES_TO_COMPRESS = 350 * 1024;

/*
  Límite de adjuntos por correo: 3 MB (en MB "de móvil", 1 MB = 1.000.000 bytes).
  Outlook admite unos 4 MB por envío y los adjuntos crecen un 33 % al codificarse.
*/
const MB = 1000 * 1000;
const EMAIL_ATTACHMENTS_MAX_BYTES = 3 * MB;
const DOCUMENT_MAX_BYTES = 3 * MB;
/* Hueco que se reserva para el PDF del informe al calcular lo que cabe. */
const REPORT_PDF_RESERVE_BYTES = 0.1 * MB;
/* En un borrador de Outlook, los adjuntos de 3 MiB o más se suben por partes. */
const ATTACHMENT_SIMPLE_UPLOAD_MAX = 3 * 1024 * 1024;
const UPLOAD_CHUNK_BYTES = 10 * 320 * 1024;

/* Librería para crear el PDF del informe (solo se descarga al usarla). */
const JSPDF_URL = "https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js";
const JSPDF_INTEGRITY = "sha384-qovJwSBbRDPP5cEjCp8S0UP66wrvnjaa60XMOGzTNanrThcrGfXfnZkvgY8N1KT3";

/* La antigua categoría "Garaje" ya no existe: ahora es una comunidad. */
const CATEGORIES = [
  { id: "ascensor", label: "Ascensor", icon: "elevator", tone: "gray" },
  { id: "portal", label: "Portal", icon: "door", tone: "gray" },
  { id: "fontaneria", label: "Fontanería", icon: "drop", tone: "blue" },
  { id: "electricidad", label: "Electricidad", icon: "bulb", tone: "yellow" },
  { id: "limpieza", label: "Limpieza", icon: "broom", tone: "green" },
  { id: "otro", label: "Otro", icon: "tool", tone: "gray" }
];

const MONTHS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const MONTHS_SHORT = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sept", "oct", "nov", "dic"];

/* ============================================================
   ESTADO
   ============================================================ */

const state = {
  screen: "home",
  params: {},
  msal: null,
  msalReady: null,
  account: null,
  syncPromise: null,
  syncAgain: false,
  syncStatus: "local",
  lastSyncAt: null,
  toastTimer: null,
  settingsTimer: null,
  community: "todo",
  incidenciasTab: "pend",
  incidenciasFilter: "todas",
  docCommunity: "todo",
  docType: "todos",
  contactosTab: "vecinos",
  reportCommunity: "edificio",
  reportQuarter: null,
  reportQuarterPicker: false,
  reportExcluded: {},
  taskForm: { editingId: null, files: [], category: "otro", priority: "normal", community: "edificio", kind: "reparacion" },
  docForm: { editingId: null, community: "edificio", type: "acta", file: null, acceptLarge: false },
  contactForm: { editingId: null, group: "vecinos", lists: { edificio: true, garaje: false }, whatsapp: false },
  resolvingTaskId: null,
  focusBeforeModal: null
};

const thumbnailCache = new Map();

let database = loadDatabase();

/* ============================================================
   UTILIDADES
   ============================================================ */

function $(id) {
  return document.getElementById(id);
}

function nowISO() {
  return new Date().toISOString();
}

function createId() {
  if (window.crypto && typeof window.crypto.randomUUID === "function") {
    return window.crypto.randomUUID();
  }
  return "id-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 10);
}

function isConfigured(value) {
  return Boolean(value) && !value.includes("PEGA_AQUI");
}

function isValidEmail(value) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value || "").trim());
}

function escapeHTML(value) {
  const characters = { "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" };
  return String(value ?? "").replace(/[&<>"']/g, function (character) {
    return characters[character];
  });
}

function icon(name, extraClass = "") {
  return `<svg class="icon ${extraClass}" aria-hidden="true"><use href="#i-${name}"></use></svg>`;
}

function capitalize(text) {
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : "";
}

const dateTimeFormatter = new Intl.DateTimeFormat("es-ES", { dateStyle: "medium", timeStyle: "short" });

function timeValue(dateValue) {
  const time = Date.parse(dateValue);
  return Number.isFinite(time) ? time : 0;
}

function formatDate(dateValue) {
  const date = new Date(dateValue);
  return Number.isNaN(date.getTime()) ? "" : dateTimeFormatter.format(date);
}

/* "2 dic" (y el año si no es el actual) */
function formatDay(dateValue) {
  const date = new Date(dateValue);
  if (Number.isNaN(date.getTime())) return "";
  const base = `${date.getDate()} ${MONTHS_SHORT[date.getMonth()]}`;
  return date.getFullYear() === new Date().getFullYear() ? base : `${base} ${date.getFullYear()}`;
}

function formatDayTime(dateValue) {
  const date = new Date(dateValue);
  if (Number.isNaN(date.getTime())) return "";
  return `${formatDay(date)}, ${String(date.getHours()).padStart(2, "0")}:${String(date.getMinutes()).padStart(2, "0")}`;
}

/* "1 de enero" */
function formatDayLong(dateValue) {
  const date = new Date(dateValue);
  if (Number.isNaN(date.getTime())) return "";
  return `${date.getDate()} de ${MONTHS[date.getMonth()]}`;
}

/* Fechas sin hora (la fecha de recepción de un documento): "2026-12-17". */
function dayKey(date) {
  return [date.getFullYear(), String(date.getMonth() + 1).padStart(2, "0"), String(date.getDate()).padStart(2, "0")].join("-");
}

function isDayKey(value) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(value || ""));
}

/* Convierte "2026-12-17" (o una fecha completa) en una fecha local, a mediodía para evitar saltos de zona horaria. */
function dayDate(value) {
  if (isDayKey(value)) {
    const [year, month, day] = value.split("-").map(Number);
    return new Date(year, month - 1, day, 12, 0, 0, 0);
  }
  return new Date(value);
}

/* "1,2 MB", "0,4 MB" o "85 KB" (1 MB = 1.000.000 bytes, como en el móvil). */
function formatSize(bytes) {
  const value = Number(bytes) || 0;
  if (value < 50 * 1000) return `${Math.max(1, Math.round(value / 1000))} KB`;
  return `${(value / MB).toLocaleString("es-ES", { minimumFractionDigits: 1, maximumFractionDigits: 1 })} MB`;
}

function plural(count, one, many) {
  return `${count} ${count === 1 ? one : many}`;
}

function startOfDay(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function daysSince(dateValue) {
  const time = timeValue(dateValue);
  if (!time) return 0;
  return Math.round((startOfDay(new Date()) - startOfDay(new Date(time))) / 86400000);
}

function relativeDays(dateValue) {
  const days = daysSince(dateValue);
  if (days <= 0) return "hoy";
  if (days === 1) return "ayer";
  return `hace ${days} días`;
}

function isHttpsUrl(value) {
  try {
    return new URL(value).protocol === "https:";
  } catch (error) {
    return false;
  }
}

function isStandalone() {
  return window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
}

function errorMessage(error) {
  return (error && error.message) || String(error);
}

function showError(error, prefix = "Microsoft/OneDrive") {
  /* Al redirigir a Microsoft la página se va: no hace falta avisar. */
  if (error && error.redirecting) return;
  console.error(error);
  alert(prefix + ": " + errorMessage(error));
}

function showToast(message) {
  const toast = $("toast");
  toast.textContent = message;
  toast.classList.add("visible");
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(function () {
    toast.classList.remove("visible");
  }, 3200);
}

/* Desactiva un botón mientras dura una operación, evitando dobles envíos. */
async function withBusy(button, busyLabel, operation) {
  if (button && button.disabled) return undefined;

  const originalContent = button ? button.innerHTML : "";
  if (button) {
    button.disabled = true;
    button.setAttribute("aria-busy", "true");
    button.textContent = busyLabel;
  }

  try {
    return await operation(button);
  } finally {
    if (button && button.isConnected) {
      button.disabled = false;
      button.removeAttribute("aria-busy");
      button.innerHTML = originalContent;
    }
  }
}

function loadScript(src, integrity) {
  return new Promise(function (resolve, reject) {
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing && existing.dataset.loaded) {
      resolve();
      return;
    }
    const script = existing || document.createElement("script");
    script.src = src;
    if (integrity) {
      script.integrity = integrity;
      script.crossOrigin = "anonymous";
    }
    script.addEventListener("load", function () {
      script.dataset.loaded = "1";
      resolve();
    }, { once: true });
    script.addEventListener("error", function () {
      reject(new Error("No se pudo cargar una librería necesaria. Comprueba la conexión a internet."));
    }, { once: true });
    if (!existing) document.head.appendChild(script);
  });
}

function downloadBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
}

/* ============================================================
   DATOS LOCALES
   ============================================================ */

function defaultSettings() {
  const legacyAdmin = isConfigured(ADMIN_EMAIL) ? ADMIN_EMAIL : "";
  return {
    edificioName: COMMUNITIES[0].defaultName,
    edificioAdminEmail: legacyAdmin,
    garajeName: COMMUNITIES[1].defaultName,
    garajeAdminEmail: legacyAdmin,
    ccEmail: "",
    testMode: false,
    testEmail: "",
    signature: "",
    reportReminder: true,
    reportsSince: nowISO(),
    updatedAt: ""
  };
}

/* Versión 2: había un solo email de administrador. Pasa a las dos comunidades. */
function normalizeSettings(source) {
  const stored = source && typeof source === "object" ? source : {};
  const result = { ...defaultSettings(), ...stored };
  if (stored.adminEmail) {
    if (!("edificioAdminEmail" in stored)) result.edificioAdminEmail = stored.adminEmail;
    if (!("garajeAdminEmail" in stored)) result.garajeAdminEmail = stored.adminEmail;
  }
  delete result.adminEmail;
  return result;
}

function validCommunity(value) {
  return COMMUNITIES.some(function (community) { return community.id === value; });
}

/* Las incidencias de la antigua categoría "Garaje" pasan solas a la comunidad Garaje. */
function normalizeTask(task) {
  const legacyGarage = task.category === "garaje";
  return {
    ...task,
    community: validCommunity(task.community) ? task.community : (legacyGarage ? "garaje" : "edificio"),
    category: legacyGarage || !task.category ? "otro" : task.category,
    kind: task.kind === "mejora" ? "mejora" : "reparacion"
  };
}

/* Documentos de la versión 2 (categoría libre): se deduce la comunidad y el tipo; la recepción es el día de subida. */
function normalizeDocument(item) {
  const text = [item.category, item.title, item.fileName].join(" ");
  return {
    ...item,
    community: validCommunity(item.community) ? item.community : (/garaje/i.test(text) ? "garaje" : "edificio"),
    docType: item.docType === "acta" || item.docType === "cuentas"
      ? item.docType
      : (/cuenta|balance|presupuesto|factura|liquidaci|gasto/i.test(text) ? "cuentas" : "acta"),
    receivedAt: isDayKey(item.receivedAt) ? item.receivedAt : dayKey(new Date(item.createdAt || Date.now()))
  };
}

/* Cada vecino puede estar en la Lista Edificio, en la Lista Garaje o en las dos. */
function normalizeContact(contact) {
  const { receivesReport, ...rest } = contact;
  const group = contact.group === "vecinos" ? "vecinos" : "servicios";
  if (group !== "vecinos") {
    return { ...rest, group, lists: { edificio: false, garaje: false } };
  }
  let lists;
  if (contact.lists && typeof contact.lists === "object") {
    lists = { edificio: Boolean(contact.lists.edificio), garaje: Boolean(contact.lists.garaje) };
  } else {
    const wanted = receivesReport !== false;
    const onlyGarage = /^\s*(garaje|plaza)/i.test(contact.home || "");
    lists = { edificio: wanted && !onlyGarage, garaje: wanted && onlyGarage };
  }
  return { ...rest, group, lists };
}

/* Los informes enviados con la versión 2 eran de toda la comunidad: cuentan como del Edificio. */
function normalizeSentReport(report) {
  return { ...report, community: validCommunity(report.community) ? report.community : "edificio" };
}

function createEmptyDatabase() {
  return normalizeDatabase({});
}

function normalizeDatabase(data) {
  const source = data && typeof data === "object" ? data : {};
  const list = function (value) {
    return Array.isArray(value) ? value.filter(function (item) { return item && typeof item === "object"; }) : [];
  };
  const ids = function (value) { return Array.isArray(value) ? value : []; };
  return {
    tasks: list(source.tasks).map(normalizeTask),
    documents: list(source.documents).map(normalizeDocument),
    contacts: list(source.contacts).filter(function (item) { return item.id; }).map(normalizeContact),
    deletedTaskIds: ids(source.deletedTaskIds),
    deletedContactIds: ids(source.deletedContactIds),
    deletedDocumentIds: ids(source.deletedDocumentIds),
    sentReports: list(source.sentReports).map(normalizeSentReport),
    settings: normalizeSettings(source.settings),
    updatedAt: source.updatedAt || nowISO()
  };
}

function loadDatabase() {
  try {
    const storedData = localStorage.getItem(STORAGE_KEY);
    return storedData ? normalizeDatabase(JSON.parse(storedData)) : createEmptyDatabase();
  } catch (error) {
    console.error("No se pudieron cargar los datos:", error);
    return createEmptyDatabase();
  }
}

function persistLocal() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(database));
    return true;
  } catch (error) {
    console.error("No se pudieron guardar los datos en este dispositivo:", error);
    alert("No se pudieron guardar los datos en este dispositivo. Puede que el almacenamiento esté lleno.");
    return false;
  }
}

/* Guarda en el dispositivo y, si hay cuenta conectada, sincroniza con OneDrive. */
function saveDatabase() {
  database.updatedAt = nowISO();
  persistLocal();
  updateCounters();

  if (state.account) {
    scheduleSync().catch(function (error) {
      console.error("Error de sincronización:", error);
    });
  }
}

function touch(item) {
  item.updatedAt = nowISO();
}

function findTask(taskId) {
  return database.tasks.find(function (task) { return task.id === taskId; });
}

function findContact(contactId) {
  return database.contacts.find(function (contact) { return contact.id === contactId; });
}

function settings() {
  return database.settings;
}

function updateSettings(changes) {
  Object.assign(database.settings, changes, { updatedAt: nowISO() });
  saveDatabase();
}

function findDocument(documentId) {
  return database.documents.find(function (item) { return item.id === documentId; });
}

/* ---------- Comunidades ---------- */

function communityById(id) {
  return COMMUNITIES.find(function (community) { return community.id === id; }) || COMMUNITIES[0];
}

function otherCommunity(id) {
  return COMMUNITIES.find(function (community) { return community.id !== id; });
}

/* Nombre oficial para los informes (editable en Ajustes). */
function communityName(id) {
  return String(settings()[`${id}Name`] || "").trim() || communityById(id).defaultName;
}

function adminEmailFor(id) {
  return String(settings()[`${id}AdminEmail`] || "").trim();
}

function communityTag(id) {
  const community = communityById(id);
  return `<span class="tag comm-${community.id}">${escapeHTML(community.label)}</span>`;
}

function byCommunity(items, community) {
  return community && community !== "todo"
    ? items.filter(function (item) { return item.community === community; })
    : items;
}

function documentTypeOf(item) {
  return DOCUMENT_TYPES.find(function (type) { return type.id === item.docType; }) || DOCUMENT_TYPES[0];
}

function documentSize(item) {
  return Number(item.size || (item.file && item.file.size)) || 0;
}

function documentQuarter(item) {
  return quarterInfo(quarterOf(dayDate(item.receivedAt)));
}

/* ---------- Incidencias: ayudas ---------- */

function kindOf(task) {
  return TASK_KINDS.find(function (kind) { return kind.id === task.kind; }) || TASK_KINDS[0];
}

/* Icono de la incidencia en las listas: el de su comunidad (ya no se elige categoría). */
function taskIcon(task) {
  const community = communityById(task.community);
  return { icon: community.icon, tone: community.tone };
}

function categoryOf(task) {
  return CATEGORIES.find(function (category) { return category.id === task.category; }) || CATEGORIES[CATEGORIES.length - 1];
}

function isUrgent(task) {
  return task.priority === "urgente";
}

function pendingTasks() {
  return database.tasks.filter(function (task) { return !task.completed; });
}

function completedTasks() {
  return database.tasks.filter(function (task) { return Boolean(task.completed); });
}

function lastAdminContact(task) {
  const dates = [task.sentToAdminAt].concat(task.remindersSentAt || []).filter(Boolean);
  return dates.sort(function (a, b) { return timeValue(b) - timeValue(a); })[0] || null;
}

function needsAttention(task) {
  const last = lastAdminContact(task);
  return !task.completed && Boolean(last) && daysSince(last) >= ATTENTION_DAYS;
}

function statusTag(task) {
  if (task.completed) {
    return `<span class="tag tone-green">Solucionada${task.completedAt ? " el " + escapeHTML(formatDay(task.completedAt)) : ""}</span>`;
  }
  if (task.sentToAdminAt) {
    const when = relativeDays(lastAdminContact(task));
    const label = (task.remindersSentAt || []).length ? `Recordada ${when}` : `Enviada a ADMON ${when}`;
    return `<span class="tag tone-blue">${escapeHTML(label)}</span>`;
  }
  return `<span class="tag tone-gray">Sin enviar</span>`;
}

function imageAttachments(task) {
  return (task.attachments || []).filter(function (attachment) {
    return String(attachment.type || "").startsWith("image/");
  });
}

/* ---------- Trimestres ---------- */

function quarterOf(date) {
  return { year: date.getFullYear(), q: Math.floor(date.getMonth() / 3) + 1 };
}

function shiftQuarter(quarter, delta) {
  const index = quarter.year * 4 + (quarter.q - 1) + delta;
  return { year: Math.floor(index / 4), q: (index % 4) + 1 };
}

function quarterInfo(quarter) {
  const firstMonth = (quarter.q - 1) * 3;
  const lastMonth = firstMonth + 2;
  const start = new Date(quarter.year, firstMonth, 1, 0, 0, 0, 0);
  const end = new Date(quarter.year, lastMonth + 1, 0, 23, 59, 59, 999);
  return {
    key: `${quarter.year}-T${quarter.q}`,
    year: quarter.year,
    q: quarter.q,
    start,
    end,
    label: `${capitalize(MONTHS_SHORT[firstMonth])} – ${MONTHS_SHORT[lastMonth]} ${quarter.year}`,
    labelLower: `${MONTHS_SHORT[firstMonth]} – ${MONTHS_SHORT[lastMonth]} ${quarter.year}`,
    range: `1 ${MONTHS_SHORT[firstMonth]} – ${end.getDate()} ${MONTHS_SHORT[lastMonth]} ${quarter.year}`,
    long: `${quarter.q}º trimestre de ${quarter.year}`,
    months: `${MONTHS[firstMonth]} a ${MONTHS[lastMonth]}`,
    monthsTitle: `${capitalize(MONTHS[firstMonth])} – ${MONTHS[lastMonth]} ${quarter.year}`,
    fileTag: `T${quarter.q}-${quarter.year}`
  };
}

function completedQuarters(count) {
  const current = quarterOf(new Date());
  const list = [];
  for (let i = 1; i <= count; i += 1) list.push(quarterInfo(shiftQuarter(current, -i)));
  return list;
}

function nextQuarterStart() {
  return quarterInfo(shiftQuarter(quarterOf(new Date()), 1)).start;
}

function reportSnoozeUntil() {
  try {
    return timeValue(localStorage.getItem(SNOOZE_KEY));
  } catch (error) {
    return 0;
  }
}

function quarterSends(quarterKey, community) {
  return database.sentReports
    .filter(function (item) { return item.quarter === quarterKey && item.community === community; })
    .sort(function (a, b) { return timeValue(b.sentAt) - timeValue(a.sentAt); });
}

function realSendOf(quarterKey, community) {
  return quarterSends(quarterKey, community).find(function (item) { return !item.test; }) || null;
}

/*
  ¿Qué informes del último trimestre cerrado faltan por enviar?
  Un informe cuenta si la comunidad tiene vecinos en su lista o hubo actividad en el trimestre.
*/
function reportsOverview() {
  const last = completedQuarters(1)[0];
  const eligible = last.end.getTime() > timeValue(settings().reportsSince);
  const items = COMMUNITIES.map(function (community) {
    const report = computeReport(last, community.id);
    const sent = realSendOf(last.key, community.id);
    const relevant = recipientsFor(community.id).length > 0 || reportHasContent(report);
    return { community: community.id, report, sent, relevant, pending: eligible && relevant && !sent };
  });
  const pendingCount = items.filter(function (item) { return item.pending; }).length;
  const snoozed = reportSnoozeUntil() > Date.now();
  return {
    last,
    items,
    pendingCount,
    due: settings().reportReminder !== false && !snoozed && pendingCount > 0,
    nextStart: nextQuarterStart()
  };
}

/* ============================================================
   NAVEGACIÓN
   ============================================================ */

const SCREENS = {
  home: { tab: "home", render: renderHome },
  incidencias: { tab: "incidencias", render: renderIncidencias },
  detalle: { render: renderDetalle },
  nueva: { enter: enterTaskForm },
  documentos: { tab: "documentos", render: renderDocumentos },
  contactos: { tab: "contactos", render: renderContactos },
  contacto: { enter: enterContactForm },
  documento: { enter: enterDocumentForm },
  ajustes: { enter: enterSettings, render: renderSettingsStatus },
  informe: { render: renderInforme },
  destinatarios: { render: renderDestinatarios },
  preview: { render: renderPreview },
  recordatorios: { render: renderRecordatorios }
};

function navigate(screen, params = {}, options = {}) {
  if (!SCREENS[screen]) return;
  const depth = (history.state && history.state.depth) || 0;
  const entry = { screen, params, depth: options.replace ? depth : depth + 1 };
  if (options.replace) {
    history.replaceState(entry, "");
  } else {
    history.pushState(entry, "");
  }
  showScreen(screen, params, { focus: true });
}

function goBack() {
  if (history.state && history.state.depth > 0) {
    history.back();
  } else {
    navigate("home", {}, { replace: true });
  }
}

function showScreen(screen, params = {}, options = {}) {
  const definition = SCREENS[screen] || SCREENS.home;
  if (!SCREENS[screen]) screen = "home";

  closeResolveModal({ restoreFocus: false });
  state.screen = screen;
  state.params = params || {};

  document.querySelectorAll(".screen").forEach(function (section) {
    section.classList.toggle("hidden", section.id !== "screen-" + screen);
  });
  document.body.classList.toggle("no-nav", !definition.tab);
  document.querySelectorAll("[data-tab-go]").forEach(function (button) {
    if (button.dataset.tabGo === definition.tab) {
      button.setAttribute("aria-current", "page");
    } else {
      button.removeAttribute("aria-current");
    }
  });

  if (definition.enter) definition.enter(state.params);
  if (definition.render) definition.render(state.params);
  updateCounters();

  window.scrollTo(0, 0);
  if (options.focus) {
    const heading = document.querySelector(`#screen-${screen} h1`);
    if (heading && screen !== "home") heading.focus({ preventScroll: true });
  }
}

/* Vuelve a pintar la pantalla actual con los datos nuevos, sin perder lo que se está escribiendo. */
function refreshView() {
  updateCounters();
  const definition = SCREENS[state.screen];
  if (!definition || !definition.render) return;

  const kept = Array.from(document.querySelectorAll(`#screen-${state.screen} [data-keep][id]`)).map(function (input) {
    return { id: input.id, value: input.value, focused: document.activeElement === input };
  });

  definition.render(state.params);

  kept.forEach(function (item) {
    const input = $(item.id);
    if (!input) return;
    input.value = item.value;
    if (item.focused) input.focus({ preventScroll: true });
  });
}

function updateHeroDate() {
  const width = window.innerWidth;
  const options = width >= 430
    ? { weekday: "long", day: "numeric", month: "long", year: "numeric" }
    : width >= 370
      ? { weekday: "long", day: "numeric", month: "long" }
      : { weekday: "short", day: "numeric", month: "short" };
  const text = new Intl.DateTimeFormat("es-ES", options).format(new Date());
  $("heroDate").textContent = capitalize(text);
}

function updateCounters() {
  const pending = pendingTasks().length;
  const reports = reportsOverview();
  const total = pending + (reports.due ? reports.pendingCount : 0);
  const badge = $("notificationBadge");
  badge.textContent = total > 99 ? "99+" : String(total);
  badge.classList.toggle("hidden", total === 0);
  $("notificationButton").setAttribute(
    "aria-label",
    total ? `Notificaciones: ${total} ${total === 1 ? "aviso" : "avisos"}` : "Notificaciones"
  );
}

/* ============================================================
   INICIO
   ============================================================ */

function communityTabsHTML(action, current, labels) {
  const options = [{ id: "todo", label: labels.all }].concat(COMMUNITIES.map(function (community) {
    return { id: community.id, label: community.label };
  }));
  return `<div class="segmented${labels.small ? " small" : ""}" role="tablist" aria-label="Comunidad">${options.map(function (option) {
    return `<button type="button" role="tab" aria-selected="${option.id === current}" data-action="${action}" data-community="${option.id}">${escapeHTML(option.label)}</button>`;
  }).join("")}</div>`;
}

/* "1 acta", "2 documentos" o "sin documentos" (lo que se adjuntará al informe). */
function documentsPhrase(documents) {
  if (!documents.length) return "sin documentos";
  const allActas = documents.every(function (item) { return item.docType === "acta"; });
  return allActas ? plural(documents.length, "acta", "actas") : plural(documents.length, "documento", "documentos");
}

function renderHome() {
  const community = state.community;
  const tasks = byCommunity(database.tasks, community);
  const pending = tasks.filter(function (task) { return !task.completed; });
  const waiting = pending.filter(function (task) { return task.sentToAdminAt; });
  const now = new Date();
  const solvedThisMonth = tasks.filter(function (task) {
    if (!task.completed) return false;
    const date = new Date(task.completedAt);
    return date.getFullYear() === now.getFullYear() && date.getMonth() === now.getMonth();
  });
  const attention = pending.filter(needsAttention).sort(function (a, b) {
    return timeValue(lastAdminContact(a)) - timeValue(lastAdminContact(b));
  });
  const recent = pending.slice().sort(function (a, b) {
    return timeValue(b.createdAt) - timeValue(a.createdAt);
  }).slice(0, 3);
  const reports = reportsOverview();
  const parts = [];

  if (!state.account && isConfigured(MICROSOFT_CLIENT_ID)) {
    parts.push(`
      <section class="link-card warm" aria-label="Conectar OneDrive">
        <span class="cat-icon tone-yellow">${icon("cloud")}</span>
        <span class="row-text">
          <span class="row-title">Conecta tu cuenta Microsoft</span>
          <span class="row-sub">Para guardar fotos en OneDrive y enviar correos.</span>
        </span>
        <button class="button small primary" type="button" data-action="login">Conectar</button>
      </section>`);
  }

  parts.push(communityTabsHTML("set-community", community, { all: "Todo" }));

  parts.push(`
    <section class="kpis" aria-label="Resumen">
      <button class="kpi highlight" type="button" data-go="incidencias" data-inc-tab="pend" data-inc-filter="todas">
        <strong>${pending.length}</strong><span>${pending.length === 1 ? "Pendiente" : "Pendientes"}</span>
      </button>
      <button class="kpi" type="button" data-go="incidencias" data-inc-tab="pend" data-inc-filter="enviadas">
        <strong>${waiting.length}</strong><span>Esperando a ADMON</span>
      </button>
      <button class="kpi good" type="button" data-go="incidencias" data-inc-tab="rep">
        <strong>${solvedThisMonth.length}</strong><span>Resueltas en ${MONTHS[now.getMonth()]}</span>
      </button>
    </section>`);

  if (reports.due) {
    const shown = reports.items.filter(function (item) { return item.relevant; });
    const onlyOne = reports.pendingCount === 1 ? reports.items.find(function (item) { return item.pending; }) : null;
    const title = onlyOne
      ? `Toca enviar el informe del ${communityById(onlyOne.community).label}`
      : "Toca enviar los informes a los vecinos";
    parts.push(`
      <section class="warm-card" aria-labelledby="reportDueTitle">
        <div class="warm-label">${icon("report")}INFORMES TRIMESTRALES</div>
        <div>
          <h3 id="reportDueTitle">${escapeHTML(title)}</h3>
          <p>${escapeHTML(reports.last.monthsTitle)} ya está cerrado.</p>
        </div>
        <div class="report-rows">
          ${shown.map(function (item) {
            const label = communityById(item.community).label;
            const documents = reportAttachmentPlan(item.report).selected.map(function (entry) { return entry.doc; });
            const people = recipientsFor(item.community).length;
            const sub = `${capitalize(documentsPhrase(documents))}${documents.length ? " para adjuntar" : ""} · ${plural(people, "vecino", "vecinos")}`;
            return `<div class="report-row">
              <span class="row-text"><span class="row-title">${escapeHTML(label)}</span><span class="row-sub">${escapeHTML(sub)}</span></span>
              ${item.sent
                ? `<span class="tag tone-green">${icon("check")}Enviado</span>`
                : `<button class="button small primary" type="button" data-go="informe" data-community="${item.community}" data-quarter="${reports.last.key}">Preparar</button>`}
            </div>`;
          }).join("")}
        </div>
        <button class="text-button warm-link" type="button" data-action="snooze-report">Recordármelo mañana</button>
      </section>`);
  }

  if (attention.length) {
    const task = attention[0];
    const last = lastAdminContact(task);
    const more = attention.length > 1 ? ` Y ${attention.length - 1} más.` : "";
    parts.push(`
      <section class="warm-card" aria-labelledby="attentionTitle">
        <div class="warm-label">${icon("alert")}REQUIERE ATENCIÓN</div>
        <div>
          <h3 id="attentionTitle">${escapeHTML(task.title)} ${communityTag(task.community)}</h3>
          <p>Enviada a ADMON hace ${daysSince(last)} días y sigue sin solución.${more}</p>
        </div>
        <div class="warm-actions">
          <button class="button primary" type="button" data-action="remind-admin" data-id="${escapeHTML(task.id)}">${icon("send")}Enviar recordatorio</button>
          <button class="button" type="button" data-go="detalle" data-id="${escapeHTML(task.id)}">Ver</button>
        </div>
      </section>`);
  }

  const emptyText = community === "todo"
    ? "No hay incidencias pendientes. Cuando veas algo, pulsa el botón + para apuntarlo."
    : `No hay incidencias pendientes en el ${communityById(community).label}.`;
  parts.push(`
    <section class="stack" aria-labelledby="recentTitle">
      <div class="section-head">
        <h2 id="recentTitle">Últimas incidencias</h2>
        <button class="text-button" type="button" data-go="incidencias" data-inc-tab="pend" data-inc-filter="todas">Ver todas</button>
      </div>
      ${recent.length
        ? `<div class="list-group">${recent.map(function (task) {
            const visual = taskIcon(task);
            const tag = isUrgent(task)
              ? `<span class="tag tone-red">Urgente</span>`
              : task.sentToAdminAt ? `<span class="tag tone-blue">Enviada</span>` : `<span class="tag tone-gray">Sin enviar</span>`;
            return `<button class="list-row" type="button" data-go="detalle" data-id="${escapeHTML(task.id)}">
              <span class="cat-icon tone-${visual.tone}">${icon(visual.icon)}</span>
              <span class="row-text">
                <span class="row-title">${escapeHTML(task.title)}</span>
                <span class="row-sub with-tag">${communityTag(task.community)}<span>${relativeDays(task.createdAt)}</span></span>
              </span>
              ${tag}
            </button>`;
          }).join("")}</div>`
        : `<div class="empty">${emptyText}</div>`}
    </section>`);

  if (!reports.due) {
    const current = quarterInfo(quarterOf(now));
    const counts = COMMUNITIES.map(function (item) {
      const documents = database.documents.filter(function (documentItem) {
        return documentItem.community === item.id && documentQuarter(documentItem).key === current.key;
      });
      return `${item.label}: ${documentsPhrase(documents)}`;
    });
    const when = settings().reportReminder !== false ? `Próximo aviso el ${formatDay(reports.nextStart)}` : "Aviso desactivado";
    parts.push(`
      <button class="link-card" type="button" data-go="informe">
        <span class="cat-icon tone-yellow">${icon("report")}</span>
        <span class="row-text">
          <span class="row-title">Informes trimestrales</span>
          <span class="row-sub wrap">${escapeHTML([when].concat(counts).join(" · "))}</span>
        </span>
        ${icon("chevron", "chevron")}
      </button>`);
  }

  parts.push(`<div class="sync-line" id="homeSyncLine">${syncLineHTML()}</div>`);

  $("homeBody").innerHTML = parts.join("");
}

function syncLineHTML() {
  const labels = {
    local: ["", "Solo en este dispositivo"],
    connected: ["connected", "Conectado"],
    syncing: ["syncing", "Sincronizando…"],
    synced: ["connected", state.lastSyncAt ? `Sincronizado a las ${String(state.lastSyncAt.getHours()).padStart(2, "0")}:${String(state.lastSyncAt.getMinutes()).padStart(2, "0")}` : "Sincronizado"],
    offline: ["", "Sin conexión · los cambios se guardan en el dispositivo"],
    error: ["error", "Error al sincronizar"]
  };
  const [dot, text] = labels[state.syncStatus] || labels.local;
  return `${icon("cloud")}<span class="dot ${dot}"></span><span>OneDrive · ${escapeHTML(text)}</span>`;
}

/* ============================================================
   INCIDENCIAS (LISTA)
   ============================================================ */

const TASK_FILTERS = [
  { id: "todas", label: "Todas", test: function () { return true; } },
  { id: "sin", label: "Sin enviar", test: function (task) { return !task.sentToAdminAt; } },
  { id: "enviadas", label: "Enviadas", test: function (task) { return Boolean(task.sentToAdminAt); } },
  { id: "urgentes", label: "Urgentes", test: isUrgent }
];

function taskMatchesSearch(task, query) {
  if (!query) return true;
  const haystack = [task.title, task.location, task.notes, communityById(task.community).label, kindOf(task).label, task.resolutionComments]
    .join(" ")
    .toLocaleLowerCase("es");
  return haystack.includes(query);
}

function taskCardHTML(task) {
  const visual = taskIcon(task);
  /* La ubicación solo existe en incidencias antiguas. */
  const where = task.location ? `${icon("pin")}${escapeHTML(task.location)} · ` : icon("clock");
  const when = task.completed && task.completedAt ? `resuelta el ${formatDay(task.completedAt)}` : relativeDays(task.createdAt);
  const photos = imageAttachments(task).length;
  return `<button class="task-card${task.completed ? " done" : ""}" type="button" data-go="detalle" data-id="${escapeHTML(task.id)}">
    <span class="cat-icon tone-${task.completed ? "green" : visual.tone}">${icon(visual.icon)}</span>
    <span class="row-text">
      <span class="row-title">${escapeHTML(task.title)}</span>
      <span class="meta">${where}${escapeHTML(when)}</span>
      <span class="tags">
        ${communityTag(task.community)}
        ${task.kind === "mejora" ? `<span class="tag tone-gray">Mejora</span>` : ""}
        ${isUrgent(task) && !task.completed ? `<span class="tag tone-red">Urgente</span>` : ""}
        ${statusTag(task)}
        ${photos ? `<span class="tag plain">${icon("image")}${photos === 1 ? "1 foto" : photos + " fotos"}</span>` : ""}
      </span>
    </span>
    ${icon("chevron", "chevron")}
  </button>`;
}

function renderIncidencias() {
  const query = $("incidenciasSearch").value.trim().toLocaleLowerCase("es");
  const pending = byCommunity(pendingTasks(), state.community);
  const done = byCommunity(completedTasks(), state.community);
  const tab = state.incidenciasTab;
  const filter = TASK_FILTERS.find(function (item) { return item.id === state.incidenciasFilter; }) || TASK_FILTERS[0];

  let items = (tab === "pend" ? pending : done).filter(function (task) { return taskMatchesSearch(task, query); });
  if (tab === "pend") items = items.filter(filter.test);
  items.sort(function (a, b) {
    if (tab === "rep") return timeValue(b.completedAt || b.createdAt) - timeValue(a.completedAt || a.createdAt);
    if (isUrgent(a) !== isUrgent(b)) return isUrgent(a) ? -1 : 1;
    return timeValue(b.createdAt) - timeValue(a.createdAt);
  });

  const filters = tab === "pend"
    ? `<div class="chips scroll" role="group" aria-label="Filtrar pendientes">${TASK_FILTERS.map(function (item) {
        const count = pending.filter(item.test).length;
        return `<button class="chip" type="button" aria-pressed="${item.id === filter.id}" data-action="set-inc-filter" data-filter="${item.id}">${item.label} ${count}</button>`;
      }).join("")}</div>`
    : "";

  const emptyText = query
    ? "No hay incidencias que coincidan con la búsqueda."
    : tab === "pend"
      ? (filter.id === "todas" ? "No hay incidencias pendientes." : "No hay incidencias con este filtro.")
      : "Todavía no hay incidencias reparadas.";

  $("incidenciasBody").innerHTML = `
    <div class="stack">
      ${communityTabsHTML("set-community", state.community, { all: "Todo", small: true })}
      <div class="segmented" role="tablist" aria-label="Estado">
        <button type="button" role="tab" aria-selected="${tab === "pend"}" data-action="set-inc-tab" data-tab="pend">Pendientes · ${pending.length}</button>
        <button type="button" role="tab" aria-selected="${tab === "rep"}" data-action="set-inc-tab" data-tab="rep">Reparadas · ${done.length}</button>
      </div>
      ${filters}
      <div class="cards">${items.length ? items.map(taskCardHTML).join("") : `<div class="empty">${emptyText}</div>`}</div>
    </div>`;
}

/* ============================================================
   DETALLE DE INCIDENCIA
   ============================================================ */

function timelineHTML(task) {
  const events = [{ at: task.createdAt, dot: "green", title: "Creada", sub: formatDayTime(task.createdAt) }];

  if (task.sentToAdminAt) {
    const photos = (task.attachments || []).length;
    events.push({
      at: task.sentToAdminAt,
      dot: "blue",
      title: "Enviada a ADMON por email",
      sub: formatDayTime(task.sentToAdminAt) + (photos ? ` · con ${photos} ${photos === 1 ? "archivo" : "archivos"}` : "")
    });
  }
  (task.remindersSentAt || []).forEach(function (date) {
    events.push({ at: date, dot: "blue", title: "Recordatorio enviado a ADMON", sub: formatDayTime(date) });
  });
  (task.testSendsAt || []).forEach(function (date) {
    events.push({ at: date, dot: "yellow", title: "Correo de prueba enviado a tu email", sub: formatDayTime(date) });
  });
  (task.reopenedAt || []).forEach(function (date) {
    events.push({ at: date, dot: "red", title: "Reabierta", sub: formatDayTime(date) });
  });
  if (task.completed && task.completedAt) {
    events.push({ at: task.completedAt, dot: "green", title: "Solucionada", sub: formatDayTime(task.completedAt), text: task.resolutionComments });
  }

  events.sort(function (a, b) { return timeValue(a.at) - timeValue(b.at); });

  if (!task.completed) {
    if (needsAttention(task)) {
      events.push({ dot: "open", title: `Sin respuesta desde hace ${daysSince(lastAdminContact(task))} días`, sub: "Puedes enviar un recordatorio", warm: true });
    }
    events.push({ dot: "future", title: "Solucionada", future: true });
  }

  return `<ol class="timeline">${events.map(function (event) {
    const titleClass = event.warm ? "warm" : event.future ? "future" : "";
    return `<li>
      <span class="timeline-marker"><span class="timeline-dot ${event.dot}"></span><span class="timeline-line"></span></span>
      <span class="timeline-text">
        <strong class="${titleClass}">${escapeHTML(event.title)}</strong>
        ${event.sub ? `<small>${escapeHTML(event.sub)}</small>` : ""}
        ${event.text ? `<p>${escapeHTML(event.text)}</p>` : ""}
      </span>
    </li>`;
  }).join("")}</ol>`;
}

function galleryHTML(task) {
  const attachments = task.attachments || [];
  const images = attachments.map(function (attachment, index) { return { attachment, index }; })
    .filter(function (item) { return String(item.attachment.type || "").startsWith("image/"); });
  const files = attachments.map(function (attachment, index) { return { attachment, index }; })
    .filter(function (item) { return !String(item.attachment.type || "").startsWith("image/"); });
  const canLoad = Boolean(state.account);
  const addButton = `<label class="gallery-thumb gallery-add" aria-label="Añadir foto">
      <input type="file" accept="image/*,.pdf,.doc,.docx" class="visually-hidden" data-action-change="add-task-files" multiple>
      ${icon("camera")}
    </label>`;

  if (!images.length && !files.length) {
    return `<div class="gallery">
      <div class="gallery-main" aria-hidden="true">${icon("image", "icon-lg")}</div>
      <div class="gallery-row">${addButton}</div>
    </div>`;
  }

  const main = images[0];
  const mainHTML = main
    ? `<button class="gallery-main" type="button" data-action="open-attachment" data-index="${main.index}" aria-label="Abrir ${escapeHTML(main.attachment.name)}">
        ${canLoad ? `<img alt="${escapeHTML(main.attachment.name)}" data-thumbnail="${main.index}" decoding="async">` : icon("image", "icon-lg")}
      </button>`
    : "";

  const thumbs = images.slice(1).map(function (item) {
    return `<button class="gallery-thumb" type="button" data-action="open-attachment" data-index="${item.index}" aria-label="Abrir ${escapeHTML(item.attachment.name)}">
      ${canLoad ? `<img alt="" data-thumbnail="${item.index}" loading="lazy" decoding="async">` : icon("image")}
    </button>`;
  }).concat(files.map(function (item) {
    const extension = (item.attachment.name.split(".").pop() || "DOC").slice(0, 4).toUpperCase();
    return `<button class="gallery-thumb" type="button" data-action="open-attachment" data-index="${item.index}" aria-label="Abrir ${escapeHTML(item.attachment.name)}">${escapeHTML(extension)}</button>`;
  }));

  return `<div class="gallery">${mainHTML}<div class="gallery-row">${thumbs.join("")}${addButton}</div></div>`;
}

function renderDetalle(params) {
  const task = findTask(params.id);
  if (!task) {
    $("detalleBody").innerHTML = `<div class="empty">Esta incidencia ya no existe. Puede que se haya eliminado desde otro dispositivo.</div>`;
    $("detalleActions").innerHTML = "";
    return;
  }

  const notes = (task.followUps || []).slice().sort(function (a, b) { return timeValue(a.at) - timeValue(b.at); });

  $("detalleBody").innerHTML = `
    ${galleryHTML(task)}
    <div class="detail-head">
      <h2>${escapeHTML(task.title)}</h2>
      <div class="tags">
        ${statusTag(task)}
        ${isUrgent(task) && !task.completed ? `<span class="tag tone-red">Urgente</span>` : ""}
        ${communityTag(task.community)}
        <span class="tag tone-gray">${escapeHTML(kindOf(task).label)}</span>
        ${task.location ? `<span class="tag tone-gray">${icon("pin")}${escapeHTML(task.location)}</span>` : ""}
      </div>
      ${task.notes ? `<p class="detail-notes">${escapeHTML(task.notes)}</p>` : ""}
    </div>

    <section class="card" aria-labelledby="historyTitle">
      <h2 id="historyTitle" class="card-title" style="margin-bottom: 14px">Historial</h2>
      ${timelineHTML(task)}
    </section>

    <section class="card stack" aria-labelledby="notesTitle">
      <h2 id="notesTitle" class="card-title">Notas de seguimiento</h2>
      ${notes.map(function (note) {
        return `<div class="note">
          <small><span>${escapeHTML(formatDayTime(note.at))}</span>
            <button class="text-button danger" style="min-height: 24px; padding: 0" type="button" data-action="delete-note" data-note="${escapeHTML(note.id)}" aria-label="Borrar nota">${icon("x", "icon-sm")}</button>
          </small>
          <p>${escapeHTML(note.text)}</p>
        </div>`;
      }).join("")}
      <form class="note-form" data-form="note">
        <input id="followUpInput" type="text" maxlength="500" placeholder="Añadir una nota…" aria-label="Nueva nota de seguimiento" autocomplete="off" data-keep>
        <button type="submit" aria-label="Guardar nota">${icon("plus")}</button>
      </form>
      <p class="hint">Las notas son internas: no se envían a los vecinos.</p>
    </section>

    <button class="text-button danger" type="button" data-action="delete-task">${icon("trash")}Eliminar incidencia</button>`;

  $("detalleActions").innerHTML = task.completed
    ? `<button class="button outline" type="button" data-action="reopen">${icon("refresh")}Reabrir incidencia</button>`
    : `${task.sentToAdminAt
        ? `<button class="button outline" type="button" data-action="remind-admin" data-id="${escapeHTML(task.id)}">${icon("send")}Recordatorio</button>`
        : `<button class="button outline" type="button" data-action="send-admin" data-id="${escapeHTML(task.id)}">${icon("send")}Enviar a ADMON</button>`}
       <button class="button primary" type="button" data-action="solve">${icon("check")}Solucionada</button>`;

  $("detalleBody").querySelectorAll("img[data-thumbnail]").forEach(function (image) {
    const attachment = task.attachments[Number(image.dataset.thumbnail)];
    loadThumbnail(attachment, image).catch(function (error) {
      console.warn("No se pudo cargar la miniatura:", error);
    });
  });
}

function currentTask() {
  return state.screen === "detalle" ? findTask(state.params.id) : null;
}

function addFollowUp(text) {
  const task = currentTask();
  if (!task || !text.trim()) return;
  task.followUps = (task.followUps || []).concat({ id: createId(), at: nowISO(), text: text.trim() });
  touch(task);
  saveDatabase();
  $("followUpInput").value = "";
  refreshView();
}

function deleteFollowUp(noteId) {
  const task = currentTask();
  if (!task || !window.confirm("¿Borrar esta nota?")) return;
  task.followUps = (task.followUps || []).filter(function (note) { return note.id !== noteId; });
  touch(task);
  saveDatabase();
  refreshView();
}

async function shareTask() {
  const task = currentTask();
  if (!task) return;
  const lines = [
    `${communityName(task.community)} · ${task.title}`,
    task.location ? `Lugar: ${task.location}` : "",
    task.notes || "",
    task.completed ? `Solucionada el ${formatDay(task.completedAt)}` : `Pendiente desde el ${formatDay(task.createdAt)}`
  ].filter(Boolean);
  const text = lines.join("\n");

  if (navigator.share) {
    try {
      await navigator.share({ title: task.title, text });
      return;
    } catch (error) {
      if (error && error.name === "AbortError") return;
    }
  }
  window.open("https://wa.me/?text=" + encodeURIComponent(text), "_blank", "noopener,noreferrer");
}

async function addFilesToTask(input) {
  const task = currentTask();
  const selected = Array.from(input.files || []);
  input.value = "";
  if (!task || !selected.length) return;

  if (!state.account) {
    alert("Conecta primero OneDrive (en Ajustes) para guardar fotos.");
    return;
  }
  if ((task.attachments || []).length + selected.length > MAX_FILES_PER_TASK) {
    alert(`Cada incidencia admite como máximo ${MAX_FILES_PER_TASK} fotos o documentos.`);
    return;
  }

  showToast("Subiendo archivos…");
  const folder = `${task.completed ? "reparados" : "pendientes"}/${task.folderName || recordFolderName(task.createdAt, task.title)}`;
  const files = [];
  for (const file of selected) files.push(await compressImage(file));
  const existingNames = (task.attachments || []).map(function (attachment) { return attachment.name; });

  for (const file of withUniqueNames(files, existingNames)) {
    task.attachments = (task.attachments || []).concat(await uploadFileToAppFolder(file, folder));
    touch(task);
    persistLocal();
  }
  saveDatabase();
  refreshView();
  showToast(selected.length === 1 ? "Archivo añadido." : "Archivos añadidos.");
}

/* ---------- Estado de la incidencia ---------- */

async function setTaskCompleted(taskId, completed) {
  const task = findTask(taskId);
  if (!task) return;

  task.completed = completed;
  if (completed) {
    task.completedAt = nowISO();
  } else {
    task.completedAt = null;
    task.reopenedAt = (task.reopenedAt || []).concat(nowISO());
  }
  touch(task);
  persistLocal();

  try {
    await moveTaskAttachments(task, completed);
  } catch (error) {
    showError(error, "No se pudieron mover los archivos en OneDrive");
  }

  saveDatabase();
  refreshView();
}

function deleteTask(taskId) {
  const task = findTask(taskId);
  if (!task) return;
  const confirmation = window.confirm(`¿Seguro que quieres eliminar la incidencia “${task.title}”? Esta acción no se puede deshacer.`);
  if (!confirmation) return;

  database.deletedTaskIds = Array.from(new Set([...(database.deletedTaskIds || []), taskId]));
  database.tasks = database.tasks.filter(function (item) { return item.id !== taskId; });
  saveDatabase();
  showToast("Incidencia eliminada.");
  goBack();
}

/* ---------- Modal "Marcar como solucionada" ---------- */

function openResolveModal(taskId, trigger) {
  const task = findTask(taskId);
  if (!task) return;

  state.resolvingTaskId = taskId;
  state.focusBeforeModal = trigger || document.activeElement;
  $("resolveTaskName").textContent = task.title;
  $("resolutionComments").value = task.resolutionComments || "";
  $("resolveModal").classList.remove("hidden");
  document.body.classList.add("modal-open");
  requestAnimationFrame(function () { $("resolutionComments").focus(); });
}

function closeResolveModal(options = {}) {
  if ($("resolveModal").classList.contains("hidden")) return;

  state.resolvingTaskId = null;
  $("resolveModal").classList.add("hidden");
  document.body.classList.remove("modal-open");

  const previous = state.focusBeforeModal;
  state.focusBeforeModal = null;
  if (options.restoreFocus !== false && previous && previous.isConnected) previous.focus();
}

async function confirmResolvedTask() {
  const taskId = state.resolvingTaskId;
  if (!taskId) return;

  const comments = $("resolutionComments").value.trim();
  if (!comments) {
    alert("Añade un comentario indicando cómo se ha solucionado la incidencia.");
    $("resolutionComments").focus();
    return;
  }

  const task = findTask(taskId);
  if (!task) {
    closeResolveModal();
    return;
  }

  await withBusy($("confirmResolveButton"), "Guardando…", async function () {
    task.resolutionComments = comments;
    await setTaskCompleted(taskId, true);
  });
  closeResolveModal({ restoreFocus: false });
  showToast("Incidencia marcada como solucionada.");
}

function handleModalKeydown(event) {
  if ($("resolveModal").classList.contains("hidden")) return;

  if (event.key === "Escape") {
    event.preventDefault();
    closeResolveModal();
    return;
  }
  if (event.key !== "Tab") return;

  const focusable = Array.from($("resolveModal").querySelectorAll("button:not([disabled]), textarea"));
  const first = focusable[0];
  const last = focusable[focusable.length - 1];
  if (event.shiftKey && document.activeElement === first) {
    event.preventDefault();
    last.focus();
  } else if (!event.shiftKey && document.activeElement === last) {
    event.preventDefault();
    first.focus();
  }
}

/* ============================================================
   NUEVA / EDITAR INCIDENCIA
   ============================================================ */

function enterTaskForm(params) {
  const task = params.id ? findTask(params.id) : null;
  const form = $("taskForm");
  form.reset();
  state.taskForm.files.forEach(function (item) { if (item.url) URL.revokeObjectURL(item.url); });

  state.taskForm = {
    editingId: task ? task.id : null,
    files: [],
    category: task ? categoryOf(task).id : "otro",
    priority: task && isUrgent(task) ? "urgente" : "normal",
    community: task ? task.community : (state.community !== "todo" ? state.community : "edificio"),
    kind: task ? task.kind : "reparacion"
  };

  $("nuevaTitle").textContent = task ? "Editar incidencia" : "Nueva incidencia";
  $("taskTitle").value = task ? task.title : "";
  $("taskNotes").value = task ? task.notes || "" : "";
  $("taskSendSwitch").classList.toggle("hidden", Boolean(task && task.sentToAdminAt) || Boolean(task && task.completed));
  $("taskSendSwitch").setAttribute("aria-checked", "false");
  $("taskSaveButton").innerHTML = `${icon("check")}${task ? "Guardar cambios" : "Guardar incidencia"}`;

  renderTaskPriority();
  renderTaskChoices();
  renderTaskFiles();
}

/* Comunidad y tipo: deciden a qué administrador se envía y en qué apartado del informe sale. */
function renderTaskChoices() {
  const form = state.taskForm;
  document.querySelectorAll("#taskForm [data-task-community]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.taskCommunity === form.community));
  });
  document.querySelectorAll("#taskForm [data-task-kind]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.taskKind === form.kind));
  });
  const community = communityById(form.community);
  const admin = adminEmailFor(form.community);
  $("taskSendHint").textContent = settings().testMode
    ? "Modo pruebas: irá a tu email de pruebas."
    : admin ? `Se enviará por email al administrador del ${community.label} (${admin}).` : `Falta el email del administrador del ${community.label} en Ajustes.`;
  $("taskReportInfo").textContent = `Aparecerá en el informe del ${community.label}, en el apartado «${kindOf(form).section}» cuando la cierres. Mientras siga abierta, en «Pendientes».`;
}

function existingAttachmentCount() {
  const task = state.taskForm.editingId ? findTask(state.taskForm.editingId) : null;
  return task ? (task.attachments || []).length : 0;
}

function renderTaskPriority() {
  document.querySelectorAll("#taskForm [data-priority]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.priority === state.taskForm.priority));
  });
}

function renderTaskFiles() {
  const existing = existingAttachmentCount();
  const total = existing + state.taskForm.files.length;
  $("taskFilesHint").textContent = existing
    ? `Ya tiene ${existing} ${existing === 1 ? "archivo" : "archivos"}. Puedes añadir hasta ${MAX_FILES_PER_TASK - existing} más.`
    : `Hasta ${MAX_FILES_PER_TASK} fotos. Se ajustan para que todas quepan en un solo correo a ADMON.`;
  $("taskFilesPreview").innerHTML = state.taskForm.files.map(function (item, index) {
    const preview = item.url
      ? `<img src="${item.url}" alt="${escapeHTML(item.file.name)}">`
      : `<span class="file-icon">${icon("file", "icon-lg")}</span>`;
    return `<div class="file-thumb">${preview}<span class="file-name">${escapeHTML(item.file.name)}</span>
      <button class="remove" type="button" data-action="remove-file" data-index="${index}" aria-label="Quitar ${escapeHTML(item.file.name)}">${icon("x")}</button></div>`;
  }).join("");
  document.querySelectorAll("#taskCamera, #taskFiles").forEach(function (input) {
    input.disabled = total >= MAX_FILES_PER_TASK;
  });
}

function addSelectedFiles(input) {
  const selected = Array.from(input.files || []);
  input.value = "";
  const room = MAX_FILES_PER_TASK - existingAttachmentCount() - state.taskForm.files.length;
  if (selected.length > room) {
    alert(`Puedes añadir un máximo de ${MAX_FILES_PER_TASK} fotos o documentos por incidencia.`);
  }
  selected.slice(0, Math.max(room, 0)).forEach(function (file) {
    state.taskForm.files.push({ file, url: file.type.startsWith("image/") ? URL.createObjectURL(file) : null });
  });
  renderTaskFiles();
}

function removeSelectedFile(index) {
  const [item] = state.taskForm.files.splice(index, 1);
  if (item && item.url) URL.revokeObjectURL(item.url);
  renderTaskFiles();
}

async function saveTaskForm() {
  const form = state.taskForm;
  const title = $("taskTitle").value.trim();
  const notes = $("taskNotes").value.trim();

  if (!title) {
    alert("Escribe un título para la incidencia.");
    $("taskTitle").focus();
    return;
  }
  if (form.files.length && !state.account) {
    alert("Conecta primero OneDrive (en Ajustes) para guardar fotos y documentos.");
    return;
  }

  const sendNow = $("taskSendSwitch").getAttribute("aria-checked") === "true" && !$("taskSendSwitch").classList.contains("hidden");

  await withBusy($("taskSaveButton"), form.files.length ? "Preparando archivos…" : "Guardando…", async function (button) {
    let task = form.editingId ? findTask(form.editingId) : null;
    const createdAt = task ? task.createdAt : nowISO();
    const folderName = task ? (task.folderName || recordFolderName(createdAt, title)) : recordFolderName(createdAt, title);
    const folder = `${task && task.completed ? "reparados" : "pendientes"}/${folderName}`;

    const prepared = [];
    for (const item of form.files) prepared.push(await compressImage(item.file));
    const existingNames = task ? (task.attachments || []).map(function (attachment) { return attachment.name; }) : [];
    const uploaded = [];
    const uniqueFiles = withUniqueNames(prepared, existingNames);
    for (const [index, file] of uniqueFiles.entries()) {
      button.textContent = `Subiendo ${index + 1} de ${uniqueFiles.length}…`;
      uploaded.push(await uploadFileToAppFolder(file, folder));
    }

    if (task) {
      Object.assign(task, { title, notes, priority: form.priority, community: form.community, kind: form.kind });
      task.attachments = (task.attachments || []).concat(uploaded);
      touch(task);
    } else {
      task = {
        id: createId(),
        title,
        notes,
        category: form.category,
        priority: form.priority,
        community: form.community,
        kind: form.kind,
        completed: false,
        createdAt,
        updatedAt: createdAt,
        completedAt: null,
        sentToAdminAt: null,
        attachments: uploaded,
        followUps: [],
        folderName
      };
      database.tasks.push(task);
    }

    saveDatabase();
    form.files.forEach(function (item) { if (item.url) URL.revokeObjectURL(item.url); });
    form.files = [];

    const wasEditing = Boolean(form.editingId);
    if (wasEditing) {
      goBack();
      showToast("Cambios guardados.");
    } else {
      navigate("detalle", { id: task.id }, { replace: true });
      showToast("Incidencia guardada.");
    }

    if (sendNow) {
      sendTaskToAdministrator(task.id, null, { skipConfirm: true }).catch(function (error) {
        showError(error, "La incidencia se guardó, pero no se pudo enviar el email");
      });
    }
  });
}

/* ============================================================
   DOCUMENTOS
   ============================================================ */

/* Etiqueta de cada documento: en qué informe irá o en cuál se envió. */
function documentBadge(item) {
  const quarter = documentQuarter(item);
  const current = quarterInfo(quarterOf(new Date()));
  const label = communityById(item.community).label;
  const tooBig = documentSize(item) > DOCUMENT_MAX_BYTES;
  const sent = quarter.key === current.key ? null : realSendOf(quarter.key, item.community);

  if (sent) {
    return (sent.documentIds || []).includes(item.id)
      ? `<span class="tag tone-green">Enviado en el informe del ${escapeHTML(formatDay(sent.sentAt))}</span>`
      : `<span class="tag tone-gray">No se adjuntó al informe</span>`;
  }
  if (tooBig) return `<span class="tag tone-red">No cabe en el email: más de 3 MB</span>`;
  const sendable = quarter.key === current.key || completedQuarters(4).some(function (item2) { return item2.key === quarter.key; });
  return sendable
    ? `<span class="tag tone-yellow">Irá en el informe del ${escapeHTML(label)}</span>`
    : `<span class="tag tone-gray">Trimestre sin informe</span>`;
}

function documentRowHTML(item) {
  const type = documentTypeOf(item);
  const size = documentSize(item);
  const sub = [
    communityById(item.community).label,
    type.label,
    `${type.received.toLowerCase()} el ${formatDay(dayDate(item.receivedAt))}`,
    size ? formatSize(size) : ""
  ].filter(Boolean).join(" · ");
  return `<button class="doc-row" type="button" data-go="documento" data-id="${escapeHTML(item.id)}">
    <span class="cat-icon tone-${type.tone}">${icon(type.icon)}</span>
    <span class="row-text">
      <span class="row-title">${escapeHTML(item.title)}</span>
      <span class="row-sub wrap">${escapeHTML(sub)}</span>
      <span class="tags">${documentBadge(item)}</span>
    </span>
    ${icon("chevron", "chevron")}
  </button>`;
}

function renderDocumentos() {
  const typeFilters = [{ id: "todos", label: "Todos" }].concat(DOCUMENT_TYPES.map(function (type) {
    return { id: type.id, label: type.id === "acta" ? "Actas" : "Cuentas" };
  }));
  const items = byCommunity(database.documents, state.docCommunity)
    .filter(function (item) { return state.docType === "todos" || item.docType === state.docType; })
    .sort(function (a, b) {
      return timeValue(dayDate(b.receivedAt)) - timeValue(dayDate(a.receivedAt)) || timeValue(b.createdAt) - timeValue(a.createdAt);
    });

  const filters = `${communityTabsHTML("set-doc-community", state.docCommunity, { all: "Todas" })}
    <div class="chips" role="radiogroup" aria-label="Tipo de documento">${typeFilters.map(function (filter) {
      return `<button class="chip" type="button" role="radio" aria-checked="${filter.id === state.docType}" data-action="set-doc-type" data-type="${filter.id}">${filter.label}</button>`;
    }).join("")}</div>`;

  if (!database.documents.length) {
    $("documentosBody").innerHTML = `<div class="stack">${filters}<div class="empty">Todavía no hay actas ni cuentas. Pulsa «Subir» para guardar la primera en tu OneDrive. Cada documento se adjunta al informe del trimestre en que lo recibes.</div></div>`;
    return;
  }
  if (!items.length) {
    $("documentosBody").innerHTML = `<div class="stack">${filters}<div class="empty">No hay documentos con este filtro.</div></div>`;
    return;
  }

  /* Agrupados por el trimestre en que llegaron: es el informe en el que se adjuntan. */
  const current = quarterInfo(quarterOf(new Date()));
  const groups = [];
  items.forEach(function (item) {
    const quarter = documentQuarter(item);
    let group = groups.find(function (entry) { return entry.quarter.key === quarter.key; });
    if (!group) {
      group = { quarter, items: [] };
      groups.push(group);
    }
    group.items.push(item);
  });

  $("documentosBody").innerHTML = `<div class="stack">${filters}${groups.map(function (group) {
    let note = "";
    if (group.quarter.key === current.key) {
      note = `<span class="group-note warm">Van en los informes del ${escapeHTML(formatDay(nextQuarterStart()))}</span>`;
    } else {
      const communities = Array.from(new Set(group.items.map(function (item) { return item.community; })));
      const allSent = communities.every(function (id) { return realSendOf(group.quarter.key, id); });
      const sendable = completedQuarters(4).some(function (quarter) { return quarter.key === group.quarter.key; });
      if (allSent) note = `<span class="group-note good">Ya enviados</span>`;
      else if (sendable) note = `<span class="group-note warm">Pendientes de enviar</span>`;
    }
    return `<section class="doc-group" aria-label="${escapeHTML(group.quarter.label)}">
      <div class="section-head"><h2>${escapeHTML(group.quarter.label)}</h2>${note}</div>
      <div class="list-group">${group.items.map(documentRowHTML).join("")}</div>
    </section>`;
  }).join("")}</div>`;
}

/* ---------- Subir o editar un acta o unas cuentas ---------- */

function enterDocumentForm(params) {
  const item = params.id ? findDocument(params.id) : null;
  $("documentForm").reset();
  state.docForm = {
    editingId: item ? item.id : null,
    community: item ? item.community : (state.docCommunity !== "todo" ? state.docCommunity : "edificio"),
    type: item ? item.docType : (state.docType === "cuentas" ? "cuentas" : "acta"),
    file: null,
    acceptLarge: false
  };

  if (params.id && !item) {
    $("documentoTitle").textContent = "Documento";
    $("documentForm").classList.add("hidden");
    $("documentMissing").classList.remove("hidden");
    $("documentSaveButton").classList.add("hidden");
    return;
  }
  $("documentForm").classList.remove("hidden");
  $("documentMissing").classList.add("hidden");
  $("documentSaveButton").classList.remove("hidden");

  $("documentoTitle").textContent = item ? "Editar documento" : "Subir acta o cuentas";
  $("documentTitle").value = item ? item.title : "";
  $("documentReceived").value = item ? item.receivedAt : dayKey(new Date());
  $("documentReceived").max = dayKey(new Date());
  $("documentDeleteButton").classList.toggle("hidden", !item);
  $("documentOpenButton").classList.toggle("hidden", !(item && item.file));
  $("documentSaveButton").innerHTML = `${icon(item ? "check" : "download")}${item ? "Guardar cambios" : "Guardar documento"}`;
  renderDocumentForm();
}

function renderDocumentForm() {
  const form = state.docForm;
  const item = form.editingId ? findDocument(form.editingId) : null;
  const community = communityById(form.community);
  const type = DOCUMENT_TYPES.find(function (entry) { return entry.id === form.type; }) || DOCUMENT_TYPES[0];

  document.querySelectorAll("#documentForm [data-doc-community]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.docCommunity === form.community));
  });
  document.querySelectorAll("#documentForm [data-doc-type]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.docType === form.type));
  });
  $("documentTitle").placeholder = type.id === "acta"
    ? `Ej. Acta de la junta ${community.id === "garaje" ? "del garaje" : "ordinaria"}`
    : `Ej. Cuentas del ${community.id === "garaje" ? "garaje" : "año"} ${new Date().getFullYear()}`;

  /* Archivo elegido o, al editar, el que ya está guardado. */
  const file = form.file;
  const stored = item && item.file;
  const name = file ? file.name : stored ? stored.name : "";
  const size = file ? file.size : stored ? documentSize(item) : 0;
  const tooBig = size > DOCUMENT_MAX_BYTES;
  const extension = (name.split(".").pop() || "").slice(0, 4).toUpperCase();
  $("documentFileBody").innerHTML = name
    ? `<span class="file-badge${tooBig ? " danger" : ""}">${escapeHTML(extension || "DOC")}</span>
       <span class="row-text">
         <span class="row-title">${escapeHTML(name)}</span>
         <span class="row-sub${tooBig ? " danger-text" : ""}">${escapeHTML(formatSize(size))}${file ? "" : " · toca para cambiarlo"}</span>
       </span>`
    : `<span class="file-badge">${icon("download")}</span>
       <span class="row-text">
         <span class="row-title">Elegir archivo</span>
         <span class="row-sub">PDF, foto o documento · hasta 3 MB para que quepa en el correo</span>
       </span>`;
  $("documentFilePick").classList.toggle("danger", tooBig && Boolean(file) && !form.acceptLarge);

  const warn = Boolean(file) && tooBig && !form.acceptLarge;
  $("documentSizeWarning").classList.toggle("hidden", !warn);
  if (warn) $("documentSizeText").textContent = `Pesa ${formatSize(size)}: no cabrá en el email del informe`;

  $("documentQuarterInfo").textContent = documentQuarterText(form.community, type, $("documentReceived").value, tooBig);
}

/* Explica en qué informe se adjuntará según la fecha de recepción. */
function documentQuarterText(communityId, type, received, tooBig) {
  const community = communityById(communityId);
  const subject = `${type.label} del ${community.label}`;
  if (!isDayKey(received)) return `${subject}. Indica la fecha en que lo recibiste.`;
  if (received > dayKey(new Date())) return "La fecha de recepción no puede ser posterior a hoy.";

  const quarter = documentQuarter({ receivedAt: received });
  const current = quarterInfo(quarterOf(new Date()));
  const head = `${subject}. ${type.received} en ${quarter.labelLower}`;
  if (tooBig) {
    return `${head}. Se guardará en tu OneDrive y saldrá en la lista de documentos del informe, pero no se adjuntará porque pesa más de 3 MB.`;
  }
  if (quarter.key === current.key) {
    return `${head}: se adjuntará al informe del ${community.label} que enviarás a partir del ${formatDayLong(nextQuarterStart())}.`;
  }
  const sent = realSendOf(quarter.key, communityId);
  if (sent) {
    return `${head}: el informe del ${community.label} de ese trimestre ya se envió el ${formatDay(sent.sentAt)}, así que no se adjuntará.`;
  }
  return `${head}: se adjuntará al informe del ${community.label} de ese trimestre, que todavía no has enviado.`;
}

function pickDocumentFile(input) {
  const file = (input.files || [])[0];
  input.value = "";
  if (!file) return;
  state.docForm.file = file;
  state.docForm.acceptLarge = false;
  if (!$("documentTitle").value.trim()) {
    $("documentTitle").value = file.name.replace(/\.[^.]+$/, "").replace(/[-_]+/g, " ").trim().slice(0, 160);
  }
  renderDocumentForm();
}

async function saveDocumentForm() {
  const form = state.docForm;
  const item = form.editingId ? findDocument(form.editingId) : null;
  const title = $("documentTitle").value.trim();
  const receivedAt = $("documentReceived").value;
  const file = form.file;

  if (!title) {
    alert("Escribe el nombre del documento.");
    $("documentTitle").focus();
    return;
  }
  if (!isDayKey(receivedAt) || receivedAt > dayKey(new Date())) {
    alert("Indica la fecha en que recibiste el documento (hoy o antes).");
    $("documentReceived").focus();
    return;
  }
  if (!item && !file) {
    alert("Elige el archivo que quieres subir.");
    return;
  }
  if (file && file.size > DOCUMENT_MAX_BYTES && !form.acceptLarge) {
    $("documentSizeWarning").scrollIntoView({ block: "center", behavior: "smooth" });
    showToast("Elige otro archivo o pulsa «Subir igualmente».");
    return;
  }
  if (file && !state.account) {
    alert("Conecta primero OneDrive (en Ajustes) para guardar el documento.");
    return;
  }

  await withBusy($("documentSaveButton"), file ? "Subiendo documento…" : "Guardando…", async function () {
    const now = nowISO();
    let stored = null;
    let folderName = item ? item.folderName : "";
    if (file) {
      folderName = recordFolderName(dayDate(receivedAt), title);
      stored = await uploadFileToAppFolder(file, `documentacion/${communityById(form.community).label}/${folderName}`);
    }

    const values = { title, community: form.community, docType: form.type, receivedAt };
    let previousFile = null;
    if (item) {
      Object.assign(item, values);
      if (stored) {
        previousFile = item.file;
        Object.assign(item, { file: stored, fileName: stored.name, size: stored.size, folderName });
      }
      touch(item);
    } else {
      database.documents.push({ id: createId(), ...values, file: stored, fileName: stored.name, size: stored.size, createdAt: now, updatedAt: now, folderName });
    }

    saveDatabase();
    state.docForm.file = null;
    goBack();
    showToast(item ? "Documento guardado." : "Documento subido.");

    if (previousFile && previousFile.path) deleteStoredFile(previousFile);
  });
}

async function deleteStoredFile(fileInfo) {
  if (!state.account || !fileInfo || !fileInfo.path) return;
  try {
    await callMicrosoftGraph(appItem(fileInfo.path), { method: "DELETE" });
    await deleteFolderIfEmpty(fileInfo.path.split("/").slice(0, -1).join("/"));
  } catch (error) {
    if (error.status !== 404) console.warn("No se pudo borrar el archivo de OneDrive:", error);
  }
}

function deleteDocument() {
  const item = findDocument(state.docForm.editingId);
  if (!item) return;
  if (!window.confirm(`¿Eliminar el documento “${item.title}”? También se borrará el archivo de tu OneDrive.`)) return;

  database.deletedDocumentIds = Array.from(new Set([...(database.deletedDocumentIds || []), item.id]));
  database.documents = database.documents.filter(function (documentItem) { return documentItem.id !== item.id; });
  saveDatabase();
  goBack();
  showToast("Documento eliminado.");
  deleteStoredFile(item.file);
}

/* ============================================================
   CONTACTOS
   ============================================================ */

function neighbors() {
  return database.contacts
    .filter(function (contact) { return contact.group === "vecinos"; })
    .sort(function (a, b) {
      return String(a.home || a.name || "").localeCompare(String(b.home || b.name || ""), "es", { numeric: true, sensitivity: "base" });
    });
}

function services() {
  return database.contacts
    .filter(function (contact) { return contact.group !== "vecinos"; })
    .sort(function (a, b) {
      return String(a.name || "").localeCompare(String(b.name || ""), "es", { sensitivity: "base" });
    });
}

/* Vecinos con email marcados en la lista de una comunidad. */
function recipientsFor(community) {
  return neighbors().filter(function (contact) {
    return contact.lists && contact.lists[community] && isValidEmail(contact.email);
  });
}

/* "Vivienda 1º A", o "Garaje 14" si el propietario solo tiene garaje. */
function neighborTitle(contact) {
  const home = String(contact.home || "").trim();
  if (!home) return contact.name || "Vecino";
  return /^(garaje|plaza|vivienda|local)\b/i.test(home) ? capitalize(home) : `Vivienda ${home}`;
}

/* "1ºA", o "G14" para quien solo tiene garaje. */
function neighborAvatar(contact) {
  const home = String(contact.home || "").trim();
  const garage = home.match(/^(garaje|plaza)\s*(.*)$/i);
  if (garage) return ("G" + garage[2].replace(/\s+/g, "")).slice(0, 4);
  return (home || initials(contact.name)).replace(/\s+/g, "").slice(0, 4);
}

function initials(text) {
  const words = String(text || "").replace(/[^\p{L}\p{N}\s]/gu, " ").split(/\s+/).filter(Boolean);
  if (!words.length) return "?";
  if (/^\d+$/.test(words[0])) return words[0].slice(0, 3);
  return (words[0][0] + (words[1] ? words[1][0] : "")).toUpperCase();
}

function phoneHref(phone) {
  const digits = String(phone || "").replace(/[^\d+]/g, "");
  return digits ? `tel:${digits}` : "";
}

function whatsappHref(phone) {
  let digits = String(phone || "").replace(/\D/g, "");
  if (digits.length === 9 && /^[679]/.test(digits)) digits = "34" + digits;
  return digits ? `https://wa.me/${digits}` : "";
}

function serviceTone(contact) {
  const role = String(contact.role || "").toLocaleLowerCase("es");
  if (role.includes("emergencia")) return "red";
  if (role.includes("admin")) return "blue";
  return "yellow";
}

function contactMatches(contact, query) {
  if (!query) return true;
  return [contact.home, contact.name, contact.role, contact.email, contact.phone, contact.notes]
    .join(" ")
    .toLocaleLowerCase("es")
    .includes(query);
}

function renderContactos() {
  const tab = state.contactosTab;
  const query = $("contactosSearch").value.trim().toLocaleLowerCase("es");
  const neighborList = neighbors();
  const serviceList = services();

  $("contactosTabs").innerHTML = `
    <button type="button" role="tab" aria-selected="${tab === "vecinos"}" data-action="set-contact-tab" data-tab="vecinos">Vecinos · ${neighborList.length}</button>
    <button type="button" role="tab" aria-selected="${tab === "servicios"}" data-action="set-contact-tab" data-tab="servicios">Servicios · ${serviceList.length}</button>`;
  $("contactosSearch").placeholder = tab === "vecinos" ? "Buscar vivienda, nombre o email" : "Buscar por nombre o servicio";

  if (tab === "vecinos") {
    const items = neighborList.filter(function (contact) { return contactMatches(contact, query); });
    const header = `<div class="list-cards">${COMMUNITIES.map(function (community) {
        return `<button class="mini-card" type="button" data-go="destinatarios" data-community="${community.id}">
          <span class="overline">LISTA ${escapeHTML(community.label.toUpperCase())}</span>
          <strong>${recipientsFor(community.id).length}</strong>
          <small>de ${plural(neighborList.length, "vecino", "vecinos")} · elegir</small>
        </button>`;
      }).join("")}</div>`;

    const list = items.length
      ? `<div class="list-group">${items.map(function (contact) {
          const title = neighborTitle(contact);
          const sub = [contact.home && contact.name ? contact.name : "", contact.email || "Sin email"].filter(Boolean).join(" · ");
          const tel = phoneHref(contact.phone);
          const lists = isValidEmail(contact.email)
            ? COMMUNITIES.filter(function (community) { return contact.lists[community.id]; }).map(function (community) { return communityTag(community.id); }).join("")
            : "";
          return `<div class="contact-row">
            <button class="contact-open" type="button" data-go="contacto" data-id="${escapeHTML(contact.id)}">
              <span class="avatar tone-yellow">${escapeHTML(neighborAvatar(contact))}</span>
              <span class="row-text">
                <span class="row-title with-tags">${escapeHTML(title)} ${lists}</span>
                <span class="row-sub"${contact.email ? "" : ` style="color: var(--brand)"`}>${escapeHTML(sub)}</span>
              </span>
            </button>
            <a class="square-action${tel ? "" : " disabled"}" href="${tel || "#"}" aria-label="Llamar a ${escapeHTML(title)}">${icon("phone", "icon-yellow")}</a>
            <a class="square-action${contact.email ? "" : " disabled"}" href="${contact.email ? "mailto:" + escapeHTML(contact.email) : "#"}" aria-label="Escribir a ${escapeHTML(title)}">${icon("mail", "icon-blue")}</a>
          </div>`;
        }).join("")}</div>`
      : `<div class="empty">${query ? "No hay vecinos que coincidan con la búsqueda." : "Todavía no hay vecinos. Pulsa “Nuevo” para añadir cada vivienda con su email."}</div>`;

    $("contactosBody").innerHTML = `<div class="stack">${neighborList.length ? header : ""}${list}</div>`;
    return;
  }

  const items = serviceList.filter(function (contact) { return contactMatches(contact, query); });
  $("contactosBody").innerHTML = items.length
    ? `<div class="cards">${items.map(function (contact) {
        const tel = phoneHref(contact.phone);
        const whatsapp = contact.whatsapp ? whatsappHref(contact.phone) : "";
        return `<article class="service-card">
          <div class="service-head">
            <span class="avatar tone-${serviceTone(contact)}">${escapeHTML(initials(contact.name))}</span>
            <span class="row-text">
              <span class="row-title">${escapeHTML(contact.name || "Sin nombre")}</span>
              <span class="row-sub">${escapeHTML([contact.role, contact.phone].filter(Boolean).join(" · "))}</span>
            </span>
            <button class="icon-button" type="button" data-go="contacto" data-id="${escapeHTML(contact.id)}" aria-label="Editar ${escapeHTML(contact.name || "contacto")}">${icon("pencil")}</button>
          </div>
          ${tel || whatsapp || contact.email ? `<div class="service-actions">
            ${tel ? `<a href="${tel}">${icon("phone", "icon-yellow")}Llamar</a>` : ""}
            ${whatsapp ? `<a href="${whatsapp}" target="_blank" rel="noopener noreferrer">${icon("chat", "icon-green")}WhatsApp</a>` : ""}
            ${contact.email ? `<a href="mailto:${escapeHTML(contact.email)}">${icon("mail", "icon-blue")}Email</a>` : ""}
          </div>` : ""}
          ${contact.notes ? `<p class="service-notes">${escapeHTML(contact.notes)}</p>` : ""}
        </article>`;
      }).join("")}</div>`
    : `<div class="empty">${query ? "No hay servicios que coincidan con la búsqueda." : "Añade aquí la administración, fontaneros, ascensores, el seguro…"}</div>`;
}

/* ---------- Contacto: alta y edición ---------- */

function enterContactForm(params) {
  const contact = params.id ? findContact(params.id) : null;
  $("contactForm").reset();
  const preset = params.community && validCommunity(params.community) ? params.community : null;
  state.contactForm = {
    editingId: contact ? contact.id : null,
    group: contact ? contact.group : (params.group || state.contactosTab || "vecinos"),
    lists: contact && contact.lists
      ? { edificio: Boolean(contact.lists.edificio), garaje: Boolean(contact.lists.garaje) }
      : { edificio: preset ? preset === "edificio" : true, garaje: preset === "garaje" },
    whatsapp: contact ? Boolean(contact.whatsapp) : false
  };

  $("contactoTitle").textContent = contact ? "Editar contacto" : "Nuevo contacto";
  $("contactHome").value = contact ? contact.home || "" : "";
  $("contactName").value = contact ? contact.name || "" : "";
  $("contactRole").value = contact ? contact.role || "" : "";
  $("contactPhone").value = contact ? contact.phone || "" : "";
  $("contactEmail").value = contact ? contact.email || "" : "";
  $("contactNotes").value = contact ? contact.notes || "" : "";
  $("contactDeleteButton").classList.toggle("hidden", !contact);
  renderContactFormGroup();
}

function renderContactFormGroup() {
  const form = state.contactForm;
  document.querySelectorAll("#contactForm [data-group]").forEach(function (button) {
    button.setAttribute("aria-checked", String(button.dataset.group === form.group));
  });
  document.querySelectorAll("#contactForm [data-only]").forEach(function (element) {
    element.classList.toggle("hidden", element.dataset.only !== form.group);
  });
  $("contactNameLabel").textContent = form.group === "vecinos" ? "Nombre (opcional)" : "Nombre";
  COMMUNITIES.forEach(function (community) {
    const button = document.querySelector(`#contactForm [data-list="${community.id}"]`);
    button.setAttribute("aria-checked", String(Boolean(form.lists[community.id])));
    button.querySelector("small").textContent = communityName(community.id);
  });
  $("contactWhatsappSwitch").setAttribute("aria-checked", String(form.whatsapp));
}

function saveContactForm() {
  const form = state.contactForm;
  const values = {
    group: form.group,
    home: $("contactHome").value.trim(),
    name: $("contactName").value.trim(),
    role: $("contactRole").value.trim(),
    phone: $("contactPhone").value.trim(),
    email: $("contactEmail").value.trim(),
    notes: $("contactNotes").value.trim()
  };

  if (form.group === "vecinos" && !values.home) {
    alert("Indica la vivienda o el garaje (por ejemplo, 1º A o Garaje 14).");
    $("contactHome").focus();
    return;
  }
  if (form.group === "servicios" && !values.name) {
    alert("Escribe el nombre del contacto.");
    $("contactName").focus();
    return;
  }
  if (values.email && !isValidEmail(values.email)) {
    alert("El email no parece correcto.");
    $("contactEmail").focus();
    return;
  }

  if (form.group === "vecinos") {
    values.lists = { ...form.lists };
    values.role = "";
    values.whatsapp = false;
    if ((values.lists.edificio || values.lists.garaje) && !values.email) {
      alert("Para recibir el informe hace falta su email. Añádelo o quita las casillas de las listas.");
      $("contactEmail").focus();
      return;
    }
  } else {
    values.lists = { edificio: false, garaje: false };
    values.home = "";
    values.whatsapp = form.whatsapp;
  }

  const existing = form.editingId ? findContact(form.editingId) : null;
  if (existing) {
    Object.assign(existing, values);
    touch(existing);
  } else {
    const createdAt = nowISO();
    database.contacts.push({ id: createId(), ...values, createdAt, updatedAt: createdAt });
  }

  state.contactosTab = form.group;
  saveDatabase();
  goBack();
  showToast("Contacto guardado.");
}

function deleteContact() {
  const contact = findContact(state.contactForm.editingId);
  if (!contact) return;
  const name = contact.group === "vecinos" ? neighborTitle(contact) : contact.name;
  if (!window.confirm(`¿Eliminar el contacto “${name}”?`)) return;

  database.deletedContactIds = Array.from(new Set([...(database.deletedContactIds || []), contact.id]));
  database.contacts = database.contacts.filter(function (item) { return item.id !== contact.id; });
  saveDatabase();
  goBack();
  showToast("Contacto eliminado.");
}

/* ============================================================
   AJUSTES
   ============================================================ */

const SETTINGS_INPUTS = ["settingEdificioName", "settingEdificioAdminEmail", "settingGarajeName", "settingGarajeAdminEmail", "settingCcEmail", "settingTestEmail", "settingSignature"];

function enterSettings() {
  SETTINGS_INPUTS.forEach(function (id) {
    const input = $(id);
    input.value = settings()[input.dataset.setting] || "";
    setFieldError(input, "");
  });
  renderSettingsSwitches();
}

function renderSettingsSwitches() {
  const current = settings();
  $("settingTestMode").setAttribute("aria-checked", String(Boolean(current.testMode)));
  $("testModeFields").classList.toggle("hidden", !current.testMode);
  $("testModeCard").classList.toggle("warm", Boolean(current.testMode));
  $("settingsTestBanner").classList.toggle("hidden", !current.testMode);
  $("settingReportReminder").setAttribute("aria-checked", String(current.reportReminder !== false));
  COMMUNITIES.forEach(function (community) {
    const count = recipientsFor(community.id).length;
    $(`${community.id}ListInfo`).textContent = `Lista ${community.label}: ${plural(count, "vecino", "vecinos")} con email.`;
  });
}

function renderSettingsStatus() {
  const connected = Boolean(state.account);
  $("accountName").textContent = connected ? (state.account.username || "Cuenta Microsoft") : "Cuenta Microsoft";
  const texts = {
    local: "Sin conectar",
    connected: "Conectada",
    syncing: "Sincronizando…",
    synced: "Conectada · sincronizada",
    offline: "Sin conexión",
    error: "Error al sincronizar"
  };
  $("accountStatusText").textContent = connected ? (texts[state.syncStatus] || "Conectada") : "Sin conectar";
  $("accountDot").className = "dot" + (connected ? (state.syncStatus === "error" ? " error" : state.syncStatus === "syncing" ? " syncing" : " connected") : "");
  $("loginButton").textContent = connected ? "Salir" : "Conectar";
  $("syncButton").classList.toggle("hidden", !connected);
}

function setFieldError(input, message) {
  const existing = input.parentElement.querySelector(".field-error");
  if (existing) existing.remove();
  input.removeAttribute("aria-invalid");
  if (message) {
    input.setAttribute("aria-invalid", "true");
    const error = document.createElement("span");
    error.className = "field-error";
    error.textContent = message;
    input.insertAdjacentElement("afterend", error);
  }
}

/* Guarda un campo de Ajustes (se llama al escribir, con una pequeña espera, y al salir del campo). */
function saveSettingInput(input) {
  const key = input.dataset.setting;
  const value = input.value.trim();
  if (input.type === "email" && value && !isValidEmail(value)) {
    setFieldError(input, "Este email no parece correcto.");
    return;
  }
  setFieldError(input, "");
  if ((settings()[key] || "") === (key === "signature" ? input.value : value)) return;
  if (/Name$/.test(key) && !value) {
    /* Nombre vacío: se usará el nombre por defecto. */
    updateSettings({ [key]: "" });
    return;
  }
  updateSettings({ [key]: key === "signature" ? input.value : value });
}

function toggleTestMode() {
  const enable = !settings().testMode;
  updateSettings({ testMode: enable });
  renderSettingsSwitches();
  if (enable && !isValidEmail(settings().testEmail)) $("settingTestEmail").focus();
  showToast(enable ? "Modo pruebas activado." : "Modo pruebas desactivado: los correos irán a sus destinatarios reales.");
}

async function sendTestEmail(button) {
  if (!state.account) {
    alert("Conecta primero tu cuenta Microsoft.");
    return;
  }
  if (!isValidEmail(settings().testEmail)) {
    alert("Escribe primero tu email de pruebas.");
    $("settingTestEmail").focus();
    return;
  }
  await withBusy(button, "Enviando…", async function () {
    await sendEmail({
      to: COMMUNITIES.map(function (community) { return adminEmailFor(community.id); }).filter(isValidEmail),
      subject: "Correo de prueba de R19 Management",
      html: `<p>Hola:</p><p>Este es un correo de prueba enviado desde R19 Management. Si lo recibes, el envío de correos funciona.</p>${signatureHTML()}`
    });
    showToast("Correo de prueba enviado a tu email.");
  });
}

/* ============================================================
   INFORME TRIMESTRAL PARA VECINOS (uno por comunidad)
   ============================================================ */

function selectedQuarter() {
  const quarters = completedQuarters(4);
  return quarters.find(function (quarter) { return quarter.key === state.reportQuarter; }) || quarters[0];
}

function selectedCommunity() {
  return communityById(state.reportCommunity).id;
}

/*
  Resumen de un trimestre cerrado para una comunidad:
  reparaciones y mejoras cerradas en el trimestre, lo pendiente al cierre
  y las actas o cuentas recibidas en esas fechas.
*/
function computeReport(quarter, community) {
  const start = quarter.start.getTime();
  const end = quarter.end.getTime();
  const inRange = function (value) {
    const time = timeValue(value);
    return time >= start && time <= end;
  };
  const tasks = database.tasks.filter(function (task) { return task.community === community; });

  const done = tasks
    .filter(function (task) { return task.completed && inRange(task.completedAt); })
    .sort(function (a, b) { return timeValue(b.completedAt) - timeValue(a.completedAt); });

  const pending = tasks
    .filter(function (task) {
      const created = timeValue(task.createdAt);
      const completed = task.completed ? timeValue(task.completedAt) : 0;
      return created && created <= end && (!task.completed || completed > end);
    })
    .sort(function (a, b) {
      if (isUrgent(a) !== isUrgent(b)) return isUrgent(a) ? -1 : 1;
      return timeValue(a.createdAt) - timeValue(b.createdAt);
    });

  const documents = database.documents
    .filter(function (item) { return item.community === community && documentQuarter(item).key === quarter.key; })
    .sort(function (a, b) { return timeValue(dayDate(a.receivedAt)) - timeValue(dayDate(b.receivedAt)); });

  return {
    quarter,
    community,
    repairs: done.filter(function (task) { return task.kind !== "mejora"; }),
    improvements: done.filter(function (task) { return task.kind === "mejora"; }),
    pending,
    documents
  };
}

function reportHasContent(report) {
  return report.repairs.length + report.improvements.length + report.pending.length + report.documents.length > 0;
}

/*
  Qué documentos se adjuntan: se marcan solos los del trimestre y se controla
  que, con el PDF del informe, no pasen de 3 MB. Se pueden desmarcar a mano.
*/
function exclusionKey(report) {
  return `${report.community}|${report.quarter.key}`;
}

function reportAttachmentPlan(report) {
  const excluded = new Set(state.reportExcluded[exclusionKey(report)] || []);
  let used = REPORT_PDF_RESERVE_BYTES;
  const items = report.documents.map(function (doc) {
    const size = documentSize(doc);
    if (size > DOCUMENT_MAX_BYTES) return { doc, size, status: "too-big" };
    if (excluded.has(doc.id)) return { doc, size, status: "off" };
    if (used + size > EMAIL_ATTACHMENTS_MAX_BYTES) return { doc, size, status: "no-room" };
    used += size;
    return { doc, size, status: "on" };
  });
  return {
    items,
    used,
    selected: items.filter(function (item) { return item.status === "on"; })
  };
}

function toggleReportDocument(documentId) {
  const report = computeReport(selectedQuarter(), selectedCommunity());
  const key = exclusionKey(report);
  const excluded = new Set(state.reportExcluded[key] || []);
  if (excluded.has(documentId)) {
    excluded.delete(documentId);
  } else {
    excluded.add(documentId);
  }
  state.reportExcluded[key] = Array.from(excluded);
  refreshView();
}

/* ---------- Textos del informe ---------- */

function pendingStatusText(task, quarter) {
  const parts = [];
  if (isUrgent(task)) parts.push("Urgente");
  if (task.sentToAdminAt && timeValue(task.sentToAdminAt) <= quarter.end.getTime()) {
    parts.push(`comunicada a la administración el ${formatDay(task.sentToAdminAt)}`);
  } else {
    parts.push(`en revisión desde el ${formatDay(task.createdAt)}`);
  }
  return capitalize(parts.join(" · "));
}

function doneText(task) {
  return task.resolutionComments
    ? `${formatDay(task.completedAt)} · ${task.resolutionComments}`
    : `Realizada el ${formatDay(task.completedAt)}`;
}

function documentReportText(item, status) {
  const type = documentTypeOf(item);
  const base = `${type.received} el ${formatDay(dayDate(item.receivedAt))}`;
  if (status === "on") return `${base} · se adjunta a este correo`;
  if (status === "too-big") return `${base} · no se adjunta por su tamaño; si lo necesitas, pídemelo`;
  return `${base} · disponible si me lo pides`;
}

function signatureHTML() {
  const signature = String(settings().signature || "").trim();
  return `<p style="margin:16px 0 0">${signature ? escapeHTML(signature).replace(/\n/g, "<br>") : "Un saludo."}</p>`;
}

function reportFileName(report) {
  return `Informe-${communityById(report.community).label}-${report.quarter.fileTag}.pdf`;
}

function reportSubject(report) {
  return `${communityName(report.community)} · Informe trimestral · ${report.quarter.monthsTitle}`;
}

/* Secciones fijas, siempre en el mismo orden aunque alguna esté vacía. */
function reportSections(report, plan) {
  const statusOf = function (doc) {
    const entry = plan.items.find(function (item) { return item.doc.id === doc.id; });
    return entry ? entry.status : "off";
  };
  return [
    {
      title: "Reparaciones realizadas",
      color: "#047857",
      dot: "#10b981",
      rgb: [4, 120, 87],
      items: report.repairs.map(function (task) { return { title: task.title, text: doneText(task) }; }),
      empty: "No se ha cerrado ninguna reparación en este trimestre."
    },
    {
      title: "Mejoras realizadas",
      color: "#1d4ed8",
      dot: "#3b82f6",
      rgb: [29, 78, 216],
      items: report.improvements.map(function (task) { return { title: task.title, text: doneText(task) }; }),
      empty: "No se ha realizado ninguna mejora en este trimestre."
    },
    {
      title: "Pendientes",
      color: "#92400e",
      dot: "#f59e0b",
      rgb: [146, 64, 14],
      items: report.pending.map(function (task) { return { title: task.title, text: pendingStatusText(task, report.quarter) }; }),
      empty: "No queda ninguna incidencia pendiente."
    },
    {
      title: "Documentos del trimestre",
      color: "#1f2937",
      dot: "#6b7280",
      rgb: [31, 41, 55],
      items: report.documents.map(function (doc) { return { title: doc.title, text: documentReportText(doc, statusOf(doc)) }; }),
      empty: "No se han recibido actas ni cuentas en este trimestre."
    }
  ];
}

/* Correo HTML del informe (estilos en línea para que se vea bien en cualquier programa de correo). */
function buildReportEmail(report, plan) {
  const quarter = report.quarter;
  const community = communityById(report.community);
  const name = communityName(report.community);
  const kpi = function (value, label, background, color) {
    return `<td style="width:33%;padding:4px"><div style="background:${background};border-radius:12px;padding:12px">
      <div style="font-size:26px;font-weight:800;color:${color};line-height:1">${value}</div>
      <div style="font-size:12px;font-weight:700;color:${color};margin-top:4px">${label}</div></div></td>`;
  };
  const sections = reportSections(report, plan).map(function (section) {
    const rows = section.items.length
      ? section.items.map(function (item) {
          return `<tr><td style="padding:6px 0;vertical-align:top;width:16px"><span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${section.dot}"></span></td>
            <td style="padding:4px 0 8px"><div style="font-weight:700;font-size:15px;color:#111827">${escapeHTML(item.title)}</div>
            <div style="font-size:13px;color:#4b5563;line-height:1.45">${escapeHTML(item.text)}</div></td></tr>`;
        }).join("")
      : `<tr><td colspan="2" style="font-size:14px;color:#4b5563;padding:4px 0">${escapeHTML(section.empty)}</td></tr>`;
    return `<h3 style="margin:18px 0 6px;font-size:16px;color:${section.color}">${escapeHTML(section.title)}</h3>
      <table role="presentation" style="width:100%;border-collapse:collapse">${rows}</table>`;
  }).join("");

  const html = `<div style="font-family:Arial,Helvetica,sans-serif;background:#f3f4f6;padding:16px">
  <div style="max-width:600px;margin:0 auto;background:#ffffff;border:1px solid #e5e7eb;border-radius:16px;overflow:hidden">
    <div style="background:#ffd400;padding:16px 20px;color:#141414">
      <div style="font-size:11px;font-weight:800;letter-spacing:1.5px">INFORME TRIMESTRAL</div>
      <div style="font-size:14px;font-weight:700;margin-top:4px">${escapeHTML(name)}</div>
      <div style="font-size:20px;font-weight:800;margin-top:2px">${escapeHTML(quarter.monthsTitle)}</div>
    </div>
    <div style="padding:20px;color:#1f2937;font-size:15px;line-height:1.5">
      <p style="margin:0 0 8px">Hola, vecino:</p>
      <p style="margin:0 0 16px">Te envío el resumen de los trabajos de mantenimiento y mejora del ${escapeHTML(community.noun)} durante el último trimestre, de ${escapeHTML(quarter.months)}.</p>
      <table role="presentation" style="width:100%;border-collapse:collapse;margin:0 0 12px"><tr>
        ${kpi(report.repairs.length, "Reparaciones", "#ecfdf5", "#047857")}
        ${kpi(report.improvements.length, "Mejoras", "#eff6ff", "#1d4ed8")}
        ${kpi(report.pending.length, "Pendientes", "#fffbeb", "#92400e")}
      </tr></table>
      ${sections}
      <p style="margin:18px 0 0">Si ves cualquier otra incidencia, puedes responder a este correo.</p>
      ${signatureHTML()}
    </div>
  </div>
  <p style="max-width:600px;margin:12px auto 0;font-size:12px;color:#4b5563;line-height:1.45">Recibes este correo por estar en la lista de vecinos de ${escapeHTML(name)}. Si no quieres recibirlo, responde con la palabra «baja».</p>
</div>`;

  return { subject: reportSubject(report), html };
}

/* PDF con la misma estructura que el correo. */
async function buildReportPDF(report, plan) {
  await loadScript(JSPDF_URL, JSPDF_INTEGRITY);
  if (!window.jspdf || !window.jspdf.jsPDF) throw new Error("No se pudo preparar el PDF.");

  const quarter = report.quarter;
  const community = communityById(report.community);
  const name = communityName(report.community);
  const doc = new window.jspdf.jsPDF({ unit: "mm", format: "a4" });
  const left = 18;
  const width = 174;
  let y = 0;

  const ensureSpace = function (needed) {
    if (y + needed > 282) {
      doc.addPage();
      y = 20;
    }
  };
  const write = function (text, size, style, color, indent = 0, gap = 1.4) {
    doc.setFont("helvetica", style);
    doc.setFontSize(size);
    doc.setTextColor(color[0], color[1], color[2]);
    const lines = doc.splitTextToSize(String(text), width - indent);
    lines.forEach(function (line) {
      ensureSpace(size * 0.45);
      doc.text(line, left + indent, y);
      y += size * 0.42 + gap;
    });
  };

  doc.setFillColor(255, 212, 0);
  doc.rect(0, 0, 210, 40, "F");
  doc.setTextColor(20, 20, 20);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(9);
  doc.text("INFORME TRIMESTRAL", left, 13);
  doc.setFontSize(11);
  doc.text(name, left, 21);
  doc.setFontSize(20);
  doc.text(quarter.monthsTitle, left, 32);
  y = 52;

  write(`Resumen de los trabajos de mantenimiento y mejora del ${community.noun} entre el ${quarter.range}.`, 11, "normal", [55, 65, 81]);
  y += 4;

  const boxes = [
    [report.repairs.length, "Reparaciones", [236, 253, 245], [4, 120, 87]],
    [report.improvements.length, "Mejoras", [239, 246, 255], [29, 78, 216]],
    [report.pending.length, "Pendientes", [255, 251, 235], [146, 64, 14]]
  ];
  const boxWidth = (width - 8) / 3;
  boxes.forEach(function (box, index) {
    const x = left + index * (boxWidth + 4);
    doc.setFillColor(box[2][0], box[2][1], box[2][2]);
    doc.roundedRect(x, y, boxWidth, 20, 3, 3, "F");
    doc.setTextColor(box[3][0], box[3][1], box[3][2]);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(18);
    doc.text(String(box[0]), x + 5, y + 10);
    doc.setFontSize(9);
    doc.text(box[1], x + 5, y + 16);
  });
  y += 32;

  reportSections(report, plan).forEach(function (section) {
    ensureSpace(14);
    write(section.title, 13, "bold", section.rgb, 0, 3);
    if (!section.items.length) write(section.empty, 10.5, "normal", [75, 85, 99]);
    section.items.forEach(function (item) {
      ensureSpace(12);
      doc.setFillColor(section.rgb[0], section.rgb[1], section.rgb[2]);
      doc.circle(left + 1.4, y - 1.3, 1.1, "F");
      write(item.title, 11, "bold", [17, 24, 39], 5, 0.8);
      write(item.text, 10, "normal", [75, 85, 99], 5, 1);
      y += 2.5;
    });
    y += 4;
  });

  const pages = doc.getNumberOfPages();
  for (let page = 1; page <= pages; page += 1) {
    doc.setPage(page);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8.5);
    doc.setTextColor(120, 120, 120);
    doc.text(`${name} · ${quarter.long} · página ${page} de ${pages}`, left, 290);
  }

  return doc;
}

function currentReport() {
  const report = computeReport(selectedQuarter(), selectedCommunity());
  return { report, plan: reportAttachmentPlan(report) };
}

async function downloadReportPDF(button) {
  const { report, plan } = currentReport();
  await withBusy(button, "Preparando PDF…", async function () {
    const doc = await buildReportPDF(report, plan);
    doc.save(reportFileName(report));
  });
}

/* ---------- Pantalla del informe ---------- */

function reportStatusLabel(quarter, community) {
  const sends = quarterSends(quarter.key, community);
  const real = sends.find(function (item) { return !item.test; });
  if (real) return { text: `Enviado el ${formatDay(real.sentAt)}`, tone: "good" };
  if (sends.length) return { text: "Prueba enviada", tone: "warm" };
  return { text: "Pendiente de enviar", tone: "warm" };
}

function renderInforme() {
  const quarters = completedQuarters(4);
  const quarter = selectedQuarter();
  state.reportQuarter = quarter.key;
  const communityId = selectedCommunity();
  state.reportCommunity = communityId;
  const community = communityById(communityId);
  const { report, plan } = currentReport();
  const recipients = recipientsFor(communityId);
  const sends = quarterSends(quarter.key, communityId);
  const realSend = sends.find(function (item) { return !item.test; });
  const testSend = sends.find(function (item) { return item.test; });
  const listItems = function (tasks, valueFor) {
    const shown = tasks.slice(0, 6).map(function (task) {
      return `<div class="report-item"><span>${escapeHTML(task.title)}</span>${valueFor(task)}</div>`;
    }).join("");
    return shown + (tasks.length > 6 ? `<p class="hint">Y ${tasks.length - 6} más.</p>` : "");
  };
  const block = function (label, tone, tasks, valueFor, empty) {
    return `<div class="report-section">
      <span class="report-label ${tone}">${label}</span>
      ${tasks.length ? listItems(tasks, valueFor) : `<p class="hint">${empty}</p>`}
    </div>`;
  };
  const dateValue = function (task) { return `<span>${escapeHTML(formatDay(task.completedAt))}</span>`; };

  const usedPercent = Math.min(100, Math.round((plan.used / EMAIL_ATTACHMENTS_MAX_BYTES) * 100));
  const documentsHTML = report.documents.length
    ? `${plan.items.map(function (entry) {
        const doc = entry.doc;
        const disabled = entry.status === "too-big" || entry.status === "no-room";
        const note = entry.status === "too-big"
          ? `<span class="danger-text">No cabe en el email: más de 3 MB</span>`
          : entry.status === "no-room"
            ? `<span class="danger-text">No cabe junto a los demás adjuntos</span>`
            : "";
        return `<div class="check-row${disabled ? " disabled" : ""}">
          <button class="check" type="button" role="checkbox" aria-checked="${entry.status === "on"}" ${disabled ? "disabled" : ""} aria-label="Adjuntar ${escapeHTML(doc.title)}" data-action="toggle-report-doc" data-id="${escapeHTML(doc.id)}">${icon("check")}</button>
          <span class="row-text">
            <span class="row-title">${escapeHTML(doc.title)}</span>
            <span class="row-sub">${escapeHTML(`${formatSize(entry.size)} · ${documentTypeOf(doc).received.toLowerCase()} el ${formatDay(dayDate(doc.receivedAt))}`)}</span>
            ${note}
          </span>
        </div>`;
      }).join("")}
      <div class="budget">
        <div class="budget-text"><span>Adjuntos con el PDF del informe</span><strong>${escapeHTML(formatSize(plan.used).replace(" MB", ""))} de 3 MB</strong></div>
        <div class="budget-bar" role="progressbar" aria-label="Tamaño de los adjuntos" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${usedPercent}"><span style="width: ${usedPercent}%"></span></div>
      </div>`
    : `<p class="hint">No se han recibido actas ni cuentas del ${escapeHTML(community.label)} en este trimestre. El informe lo dirá así.</p>`;

  $("informeBody").innerHTML = `
    ${settings().testMode ? `<div class="banner" role="status">${icon("flask")}Modo pruebas: el informe solo llegará a tu email.</div>` : ""}

    <div class="segmented two-line" role="tablist" aria-label="Comunidad">${COMMUNITIES.map(function (item) {
      const status = reportStatusLabel(quarter, item.id);
      return `<button type="button" role="tab" aria-selected="${item.id === communityId}" data-action="set-report-community" data-community="${item.id}">
        <span>${escapeHTML(item.label)}</span><small class="${status.tone}">${escapeHTML(status.text)}</small>
      </button>`;
    }).join("")}</div>

    <section class="card stack" aria-labelledby="quarterTitle">
      <span class="overline">${escapeHTML(communityName(communityId).toUpperCase())}</span>
      <div class="quarter-row">
        <h2 id="quarterTitle" class="quarter-title">${escapeHTML(quarter.monthsTitle)}</h2>
        <button class="button small" type="button" data-action="toggle-quarter-picker" aria-expanded="${state.reportQuarterPicker}">Cambiar</button>
      </div>
      <p class="hint">Trimestre cerrado · del ${escapeHTML(quarter.range)}</p>
      ${state.reportQuarterPicker ? `<div class="chips" role="radiogroup" aria-label="Trimestre">
        ${quarters.map(function (item) {
          return `<button class="chip" type="button" role="radio" aria-checked="${item.key === quarter.key}" data-action="set-quarter" data-quarter="${item.key}">${escapeHTML(item.label)}</button>`;
        }).join("")}
      </div>
      <p class="hint">Solo trimestres completos. El actual estará disponible el ${escapeHTML(formatDay(nextQuarterStart()))}.</p>` : ""}
      ${realSend ? `<div class="sent-info">${icon("check")}Enviado el ${escapeHTML(formatDay(realSend.sentAt))} a ${plural(realSend.recipients, "vecino", "vecinos")}.</div>` : ""}
      ${!realSend && testSend ? `<div class="sent-info test">${icon("flask")}Prueba enviada el ${escapeHTML(formatDay(testSend.sentAt))} a tu email.</div>` : ""}
    </section>

    <section class="card stack" aria-labelledby="summaryTitle">
      <div class="section-head">
        <h2 id="summaryTitle" class="card-title">Resumen</h2>
        <button class="text-button" type="button" data-action="download-pdf" style="min-height: 32px; padding: 0">${icon("download")}PDF</button>
      </div>
      <div class="kpis compact">
        <div class="kpi k-green"><strong>${report.repairs.length}</strong><span>Reparaciones</span></div>
        <div class="kpi k-blue"><strong>${report.improvements.length}</strong><span>Mejoras</span></div>
        <div class="kpi k-yellow"><strong>${report.pending.length}</strong><span>Pendientes</span></div>
      </div>
      ${block("REPARACIONES REALIZADAS", "green", report.repairs, dateValue, "Ninguna en este trimestre.")}
      ${block("MEJORAS REALIZADAS", "blue", report.improvements, dateValue, "Ninguna en este trimestre.")}
      ${block("PENDIENTES AL CIERRE", "yellow", report.pending, function (task) {
        const sent = task.sentToAdminAt && timeValue(task.sentToAdminAt) <= quarter.end.getTime();
        return isUrgent(task)
          ? `<span class="tag tone-red">Urgente</span>`
          : sent ? `<span class="tag tone-blue">En ADMON</span>` : `<span class="tag tone-gray">En revisión</span>`;
      }, "No quedaba ninguna pendiente.")}
    </section>

    <section class="card stack" aria-labelledby="documentsTitle">
      <div>
        <h2 id="documentsTitle" class="card-title">Documentos del trimestre</h2>
        <p class="hint">Actas y cuentas del ${escapeHTML(community.label)} recibidas del ${escapeHTML(quarter.range)}. Se marcan solas.</p>
      </div>
      ${documentsHTML}
    </section>

    <button class="link-card" type="button" data-go="destinatarios" data-community="${communityId}">
      <span class="cat-icon tone-yellow">${icon("users")}</span>
      <span class="row-text">
        <span class="row-title">Lista ${escapeHTML(community.label)}</span>
        <span class="row-sub">${escapeHTML(plural(recipients.length, "vecino", "vecinos"))} con email · copia oculta</span>
      </span>
      ${icon("chevron", "chevron")}
    </button>
    ${recipients.length ? "" : `<p class="hint warm">Todavía no hay vecinos con email en la Lista ${escapeHTML(community.label)}. Márcalos en Contactos › Vecinos.</p>`}
    <p class="hint with-icon">${icon("lock")}Se envía con copia oculta (CCO): ningún vecino ve el email de los demás.</p>`;

  $("sendReportButton").innerHTML = `${icon("send")}Enviar al ${escapeHTML(community.label)}`;
}

/* ---------- Envío ---------- */

async function sendReport(button) {
  const { report, plan } = currentReport();
  const quarter = report.quarter;
  const community = communityById(report.community);
  const recipients = recipientsFor(report.community);
  const test = Boolean(settings().testMode);

  if (!state.account) {
    alert("Conecta primero tu cuenta Microsoft (en Ajustes) para enviar el informe.");
    return;
  }
  if (test && !isValidEmail(settings().testEmail)) {
    alert("El modo pruebas está activo pero falta tu email de pruebas. Añádelo en Ajustes.");
    navigate("ajustes");
    return;
  }
  if (!test && !recipients.length) {
    alert(`No hay vecinos con email en la Lista ${community.label}. Márcalos en Contactos › Vecinos.`);
    return;
  }

  const previous = realSendOf(quarter.key, report.community);
  if (!test && previous && !window.confirm(`Ya enviaste el informe del ${community.label} de ${quarter.label} el ${formatDay(previous.sentAt)}. ¿Quieres enviarlo otra vez?`)) {
    return;
  }

  const attachedText = plan.selected.length
    ? `el PDF del informe y ${plural(plan.selected.length, "documento", "documentos")}`
    : "el PDF del informe";
  const question = test
    ? `Modo pruebas: el informe del ${community.label} (${quarter.label}) se enviará solo a ${settings().testEmail}, con ${attachedText}. ¿Enviar?`
    : `¿Enviar el informe del ${community.label} (${quarter.label}) a ${plural(recipients.length, "vecino", "vecinos")} en copia oculta? Se adjuntan ${attachedText}.`;
  if (!window.confirm(question)) return;

  await withBusy(button, "Enviando…", async function (busyButton) {
    busyButton.textContent = "Preparando PDF…";
    const email = buildReportEmail(report, plan);
    const pdf = await buildReportPDF(report, plan);
    const files = [{ name: reportFileName(report), contentType: "application/pdf", blob: pdf.output("blob") }];

    for (const [index, entry] of plan.selected.entries()) {
      busyButton.textContent = `Preparando adjunto ${index + 1} de ${plan.selected.length}…`;
      const blob = await downloadStoredFile(entry.doc.file);
      files.push({ name: entry.doc.file.name || entry.doc.fileName, contentType: entry.doc.file.type || blob.type || "application/octet-stream", blob });
    }

    const total = files.reduce(function (sum, file) { return sum + file.blob.size; }, 0);
    if (total > EMAIL_ATTACHMENTS_MAX_BYTES) {
      throw new Error(`los adjuntos ocupan ${formatSize(total)} y el máximo por correo es de 3 MB. Desmarca algún documento.`);
    }

    busyButton.textContent = "Enviando…";
    const own = state.account && isValidEmail(state.account.username) ? [state.account.username] : [];
    await sendEmail({
      to: own,
      bcc: recipients.map(function (contact) { return contact.email; }),
      subject: email.subject,
      html: email.html,
      files,
      bccLabel: `${plural(recipients.length, "vecino", "vecinos")} de la Lista ${community.label} en copia oculta`
    });

    database.sentReports.push({
      id: createId(),
      quarter: quarter.key,
      community: report.community,
      sentAt: nowISO(),
      recipients: test ? 1 : recipients.length,
      documentIds: plan.selected.map(function (entry) { return entry.doc.id; }),
      test,
      updatedAt: nowISO()
    });
    saveDatabase();
    refreshView();
    showToast(test
      ? `Informe de prueba del ${community.label} enviado a tu email.`
      : `Informe del ${community.label} enviado a ${plural(recipients.length, "vecino", "vecinos")}.`);
  });
}

/* ---------- Destinatarios (Lista Edificio / Lista Garaje) ---------- */

function recipientsCommunity() {
  return validCommunity(state.params.community) ? state.params.community : selectedCommunity();
}

function renderDestinatarios() {
  const communityId = recipientsCommunity();
  const community = communityById(communityId);
  const query = $("destinatariosSearch").value.trim().toLocaleLowerCase("es");
  const all = neighbors();
  const items = all.filter(function (contact) { return contactMatches(contact, query); });
  const selectable = all.filter(function (contact) { return isValidEmail(contact.email); });
  const selected = recipientsFor(communityId).length;
  const allOn = selectable.length > 0 && selectable.every(function (contact) { return contact.lists[communityId]; });

  $("destinatariosTitle").textContent = `Lista ${community.label}`;
  $("destinatariosHint").innerHTML = `${icon("users")}<span>Reciben el informe de ${escapeHTML(communityName(communityId))}. Un vecino puede estar en las dos listas.</span>`;

  if (!all.length) {
    $("destinatariosBody").innerHTML = `<div class="empty">Todavía no hay vecinos. Pulsa “Añadir vecino” para crear cada vivienda o garaje con su email.</div>`;
    return;
  }

  $("destinatariosBody").innerHTML = `<div class="list-group">
    <button class="select-row" type="button" data-action="toggle-all-recipients" aria-pressed="${allOn}">
      <span class="check" aria-hidden="true" ${allOn ? 'style="border:0;background:var(--brand);color:var(--on-brand)"' : ""}>${icon("check")}</span>
      <span>Seleccionar todos</span>
      <span class="count">${selected} de ${all.length}</span>
    </button>
    ${items.map(function (contact) {
      const hasEmail = isValidEmail(contact.email);
      const checked = hasEmail && Boolean(contact.lists[communityId]);
      const title = neighborTitle(contact);
      const other = otherCommunity(communityId);
      const alsoOther = hasEmail && contact.lists[other.id] ? ` · también en ${other.label}` : "";
      return `<div class="contact-row">
        <button class="check" type="button" role="checkbox" aria-checked="${checked}" aria-label="Lista ${escapeHTML(community.label)}: ${escapeHTML(title)}" ${hasEmail ? "" : "disabled"} data-action="toggle-recipient" data-id="${escapeHTML(contact.id)}">${icon("check")}</button>
        <span class="row-text">
          <span class="row-title">${escapeHTML(title)}${contact.home && contact.name ? ` <span class="row-sub" style="display:inline">· ${escapeHTML(contact.name)}</span>` : ""}</span>
          <span class="row-sub"${hasEmail ? "" : ' style="color: var(--brand)"'}>${hasEmail ? escapeHTML(contact.email + alsoOther) : "Sin email: no recibirá el informe"}</span>
        </span>
        ${hasEmail ? "" : `<button class="button small" type="button" data-go="contacto" data-id="${escapeHTML(contact.id)}" style="border-color: var(--warm-border); color: var(--brand)">Añadir email</button>`}
      </div>`;
    }).join("")}
  </div>`;
}

function toggleRecipient(contactId) {
  const communityId = recipientsCommunity();
  const contact = findContact(contactId);
  if (!contact || !isValidEmail(contact.email)) return;
  contact.lists = { ...contact.lists, [communityId]: !contact.lists[communityId] };
  touch(contact);
  saveDatabase();
  refreshView();
}

function toggleAllRecipients() {
  const communityId = recipientsCommunity();
  const selectable = neighbors().filter(function (contact) { return isValidEmail(contact.email); });
  const allOn = selectable.every(function (contact) { return contact.lists[communityId]; });
  selectable.forEach(function (contact) {
    contact.lists = { ...contact.lists, [communityId]: !allOn };
    touch(contact);
  });
  saveDatabase();
  refreshView();
}

/* ---------- Vista previa ---------- */

function renderPreview() {
  const { report, plan } = currentReport();
  const community = communityById(report.community);
  const email = buildReportEmail(report, plan);
  const recipients = recipientsFor(report.community);
  const test = settings().testMode;
  const attachments = plan.selected.map(function (entry) {
    return `${icon("file")}<span class="row-text"><span class="row-title">${escapeHTML(entry.doc.file ? entry.doc.file.name : entry.doc.title)}</span><span class="row-sub">${escapeHTML(formatSize(entry.size))}</span></span>`;
  }).concat(`${icon("file")}<span class="row-text"><span class="row-title">${escapeHTML(reportFileName(report))}</span><span class="row-sub">El mismo informe, para imprimir</span></span>`);

  $("previewBody").innerHTML = `
    <div class="card stack">
      <span class="overline">ASUNTO</span>
      <strong style="font-size: 16px; line-height: 1.35">${escapeHTML(test ? "[PRUEBA] " + email.subject : email.subject)}</strong>
      <span class="hint">${test
        ? `Modo pruebas: solo se enviará a ${escapeHTML(settings().testEmail || "tu email de pruebas")}.`
        : `Para: Lista ${escapeHTML(community.label)} (${plural(recipients.length, "vecino", "vecinos")}, en copia oculta).`}</span>
    </div>
    <iframe id="previewFrame" class="preview-frame" title="Vista previa del correo" sandbox="allow-same-origin"></iframe>
    <div class="attachment-list">${attachments.map(function (item) { return `<div class="attachment-chip">${item}</div>`; }).join("")}</div>`;

  const frame = $("previewFrame");
  frame.addEventListener("load", function () {
    try {
      frame.style.height = frame.contentDocument.documentElement.scrollHeight + 8 + "px";
    } catch (error) {
      /* Si no se puede medir, se queda con la altura mínima. */
    }
  }, { once: true });
  frame.srcdoc = `<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><style>body{margin:0}</style></head><body>${email.html}</body></html>`;
}

/* ---------- Recordatorios ---------- */

function renderRecordatorios() {
  const next = nextQuarterStart();
  const overview = reportsOverview();
  const on = settings().reportReminder !== false;
  const upcoming = [0, 1, 2, 3].map(function (offset) {
    return formatDay(quarterInfo(shiftQuarter(quarterOf(next), offset)).start);
  });

  $("recordatoriosBody").innerHTML = `
    <section class="stack" aria-labelledby="inAppTitle">
      <h2 id="inAppTitle" class="overline">1 · EN LA APP, AL ABRIRLA</h2>
      <div class="warm-card">
        <div class="warm-label">${icon("report")}INFORMES TRIMESTRALES</div>
        <div>
          <h3>Toca enviar los informes a los vecinos</h3>
          <p>Así se verá en Inicio a partir del ${escapeHTML(formatDay(next))}, con el informe del Edificio y el del Garaje. Cada uno suma uno en la campana hasta que lo envíes.</p>
        </div>
      </div>
      <button class="switch-row card" type="button" role="switch" aria-checked="${on}" data-action="toggle-reminder">
        <span class="switch-text"><strong>Aviso en la app</strong><small>${on ? "Activado" : "Desactivado"}${overview.due ? ` · ahora mismo ${overview.pendingCount === 1 ? "falta uno por enviar" : "faltan dos por enviar"}` : ""}</small></span>
        <span class="switch" aria-hidden="true"></span>
      </button>
    </section>

    <section class="stack" aria-labelledby="calendarTitle">
      <h2 id="calendarTitle" class="overline">2 · EN EL CALENDARIO DEL MÓVIL, AUNQUE NO ABRAS LA APP</h2>
      <div class="calendar-card">
        <span class="calendar-date"><span>${escapeHTML(MONTHS_SHORT[next.getMonth()].toUpperCase())}</span><strong>${next.getDate()}</strong></span>
        <span class="row-text" style="gap: 6px">
          <span class="row-title" style="white-space: normal; line-height: 1.3">${escapeHTML(COMMUNITY_NAME)} · Enviar los informes trimestrales (edificio y garaje)</span>
          <span class="meta">${icon("clock")}10:00 · se repite cada 3 meses</span>
          <span class="meta">${icon("bell")}Alarma a la hora de la cita</span>
          <span class="hint">Próximas: ${escapeHTML(upcoming.join(", "))}</span>
        </span>
      </div>
      <button class="button primary block" type="button" data-action="download-ics">${icon("calendar")}Añadir al calendario</button>
      <p class="hint">Se descarga una cita que el móvil abre con su calendario (iPhone, Google Calendar u Outlook). Si no se abre sola, busca el archivo descargado y ábrelo.</p>
    </section>`;
}

function icsDate(date) {
  const pad = function (value) { return String(value).padStart(2, "0"); };
  return `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}T${pad(date.getHours())}${pad(date.getMinutes())}00`;
}

function icsEscape(text) {
  return String(text).replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n");
}

function buildReminderICS() {
  const start = nextQuarterStart();
  start.setHours(10, 0, 0, 0);
  const stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
  const appUrl = window.location.origin + window.location.pathname;
  const lines = [
    "BEGIN:VCALENDAR",
    "VERSION:2.0",
    "PRODID:-//R19 Management//Informe trimestral//ES",
    "CALSCALE:GREGORIAN",
    "METHOD:PUBLISH",
    "BEGIN:VEVENT",
    `UID:r19-informe-trimestral-${start.getFullYear()}@r19-management`,
    `DTSTAMP:${stamp}`,
    `DTSTART:${icsDate(start)}`,
    "DURATION:PT15M",
    "RRULE:FREQ=MONTHLY;INTERVAL=3;BYMONTHDAY=1",
    `SUMMARY:${icsEscape(`${COMMUNITY_NAME} · Enviar los informes trimestrales a los vecinos`)}`,
    `DESCRIPTION:${icsEscape(`Abre R19 Management y envía el informe del Edificio y el del Garaje del trimestre que acaba de cerrar.\n${appUrl}`)}`,
    `URL:${appUrl}`,
    "BEGIN:VALARM",
    "ACTION:DISPLAY",
    "TRIGGER:PT0M",
    `DESCRIPTION:${icsEscape("Enviar los informes trimestrales a los vecinos")}`,
    "END:VALARM",
    "END:VEVENT",
    "END:VCALENDAR"
  ];
  return lines.join("\r\n") + "\r\n";
}

function downloadReminderICS() {
  const blob = new Blob([buildReminderICS()], { type: "text/calendar;charset=utf-8" });
  downloadBlob(blob, "R19-informe-trimestral.ics");
  showToast("Cita descargada: ábrela para añadirla a tu calendario.");
}

function snoozeReport() {
  const tomorrow = startOfDay(new Date());
  tomorrow.setDate(tomorrow.getDate() + 1);
  try {
    localStorage.setItem(SNOOZE_KEY, tomorrow.toISOString());
  } catch (error) {
    /* Si no se puede guardar, el aviso volverá a salir la próxima vez. */
  }
  refreshView();
  showToast("Te lo recordaré mañana.");
}

function toggleReportReminder() {
  updateSettings({ reportReminder: settings().reportReminder === false });
  if (state.screen === "ajustes") renderSettingsSwitches();
  refreshView();
}

/* ============================================================
   ARCHIVOS EN ONEDRIVE
   ============================================================ */

function sanitizeFileName(name) {
  return String(name).replace(/[\\/:*?"<>|#%]/g, "_").replace(/\s+/g, " ").trim();
}

function folderDate(dateValue) {
  const date = new Date(dateValue || Date.now());
  return [
    String(date.getDate()).padStart(2, "0"),
    String(date.getMonth() + 1).padStart(2, "0"),
    date.getFullYear()
  ].join("-");
}

function recordFolderName(dateValue, title) {
  return sanitizeFileName(folderDate(dateValue) + " - " + title).slice(0, 120).trim();
}

function encodeGraphPath(path) {
  return path.split("/").map(encodeURIComponent).join("/");
}

function appItem(path) {
  return `${APP_FOLDER}:/${encodeGraphPath(path)}`;
}

/* Evita que dos archivos con el mismo nombre (p. ej. "image.jpg" en iPhone) se sobrescriban. */
function withUniqueNames(files, existingNames = []) {
  const used = new Set(existingNames.map(function (name) { return String(name).toLowerCase(); }));
  return files.map(function (file) {
    const safeName = sanitizeFileName(file.name) || "archivo";
    const dot = safeName.lastIndexOf(".");
    const base = dot > 0 ? safeName.slice(0, dot) : safeName;
    const extension = dot > 0 ? safeName.slice(dot) : "";

    let name = safeName;
    for (let counter = 2; used.has(name.toLowerCase()); counter += 1) {
      name = `${base} (${counter})${extension}`;
    }
    used.add(name.toLowerCase());

    return name === file.name ? file : new File([file], name, { type: file.type, lastModified: file.lastModified });
  });
}

/* Reduce las fotos a un máximo de 1600 px para que quepan varias en un correo. Si algo falla, se sube el original. */
async function compressImage(file, options = {}) {
  const maxDimension = options.maxDimension || IMAGE_MAX_DIMENSION;
  const quality = options.quality || IMAGE_QUALITY;
  const minBytes = options.minBytes ?? IMAGE_MIN_BYTES_TO_COMPRESS;
  const compressible = /^image\/(jpeg|png|webp|heic|heif)$/i.test(file.type);
  if (!compressible || file.size < minBytes || typeof createImageBitmap !== "function") {
    return file;
  }

  try {
    const bitmap = await createImageBitmap(file, { imageOrientation: "from-image" });
    const scale = Math.min(1, maxDimension / Math.max(bitmap.width, bitmap.height));
    const width = Math.round(bitmap.width * scale);
    const height = Math.round(bitmap.height * scale);

    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext("2d");
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, width, height);
    context.drawImage(bitmap, 0, 0, width, height);
    if (typeof bitmap.close === "function") bitmap.close();

    const blob = await new Promise(function (resolve) {
      canvas.toBlob(resolve, "image/jpeg", quality);
    });
    if (!blob || blob.size >= file.size) return file;

    const name = file.name.replace(/\.[^.]+$/, "") + ".jpg";
    return new File([blob], name, { type: "image/jpeg", lastModified: file.lastModified });
  } catch (error) {
    console.warn("No se pudo reducir la imagen; se sube el original:", error);
    return file;
  }
}

async function uploadFileToAppFolder(file, folderPath) {
  const safeName = sanitizeFileName(file.name) || "archivo";
  const contentType = file.type || "application/octet-stream";

  const result = await callMicrosoftGraph(
    `${appItem(`${folderPath}/${safeName}`)}:/content?@microsoft.graph.conflictBehavior=rename`,
    { method: "PUT", headers: { "Content-Type": contentType }, body: file }
  );

  const storedName = (result && result.name) || safeName;
  return {
    id: result && result.id,
    name: storedName,
    type: contentType,
    size: (result && result.size) || file.size,
    path: `${folderPath}/${storedName}`,
    webUrl: (result && result.webUrl) || ""
  };
}

async function downloadStoredFile(fileInfo) {
  return callMicrosoftGraph(`${appItem(fileInfo.path)}:/content`, { responseType: "blob" });
}

/* Borra una carpeta solo si está vacía (dos incidencias con el mismo título y día comparten carpeta). */
async function deleteFolderIfEmpty(folderPath) {
  if (!folderPath) return;
  try {
    const children = await callMicrosoftGraph(`${appItem(folderPath)}:/children?$top=1&$select=id`);
    if (children && Array.isArray(children.value) && children.value.length === 0) {
      await callMicrosoftGraph(appItem(folderPath), { method: "DELETE" });
    }
  } catch (error) {
    if (error.status !== 404) console.warn("No se pudo limpiar la carpeta antigua:", error);
  }
}

async function moveTaskAttachments(task, completed) {
  if (!state.account || !(task.attachments || []).length) return;

  const targetRoot = completed ? "reparados" : "pendientes";
  const dateValue = completed ? (task.completedAt || nowISO()) : task.createdAt;
  const newFolderName = recordFolderName(dateValue, task.title);
  const targetFolder = `${targetRoot}/${newFolderName}`;
  const oldFolders = new Set();

  for (const attachment of task.attachments) {
    if (!attachment.path) continue;

    const oldPath = attachment.path;
    const oldFolder = oldPath.split("/").slice(0, -1).join("/");
    if (oldFolder === targetFolder) continue;
    oldFolders.add(oldFolder);

    const blob = await downloadStoredFile(attachment);
    const replacement = await uploadFileToAppFolder(
      new File([blob], attachment.name, { type: attachment.type || blob.type }),
      targetFolder
    );
    await callMicrosoftGraph(appItem(oldPath), { method: "DELETE" });

    thumbnailCache.delete(oldPath);
    Object.assign(attachment, replacement);
    persistLocal();
  }

  task.folderName = newFolderName;
  for (const folder of oldFolders) await deleteFolderIfEmpty(folder);
}

/* Miniaturas: se piden a OneDrive en tamaño reducido y se guardan en memoria durante la sesión. */
async function loadThumbnail(fileInfo, image) {
  if (!state.account || !fileInfo || !fileInfo.path) return;

  const key = fileInfo.path;
  let url = thumbnailCache.get(key);

  if (!url) {
    try {
      const response = await callMicrosoftGraph(`${appItem(fileInfo.path)}:/thumbnails?select=medium`);
      const thumbnail = response && response.value && response.value[0];
      url = thumbnail && thumbnail.medium && thumbnail.medium.url;
    } catch (error) {
      console.warn("Miniatura no disponible, se descarga la imagen:", error);
    }

    if (!url) url = URL.createObjectURL(await downloadStoredFile(fileInfo));
    thumbnailCache.set(key, url);
  }

  image.addEventListener("error", function () { thumbnailCache.delete(key); }, { once: true });
  image.src = url;
}

function clearThumbnailCache() {
  thumbnailCache.forEach(function (url) {
    if (url.startsWith("blob:")) URL.revokeObjectURL(url);
  });
  thumbnailCache.clear();
}

async function openStoredFile(fileInfo) {
  if (!state.account) {
    alert("Conecta primero OneDrive (en Ajustes).");
    return;
  }

  if (isHttpsUrl(fileInfo.webUrl)) {
    window.open(fileInfo.webUrl, "_blank", "noopener,noreferrer");
    return;
  }

  /* Se abre la ventana antes de esperar a OneDrive para que el navegador no la bloquee. */
  const newWindow = window.open("", "_blank");
  try {
    const item = await callMicrosoftGraph(appItem(fileInfo.path));
    if (!item || !isHttpsUrl(item.webUrl)) throw new Error("OneDrive no ha devuelto un enlace al archivo.");
    fileInfo.webUrl = item.webUrl;

    if (newWindow) {
      newWindow.opener = null;
      newWindow.location.href = item.webUrl;
    } else {
      window.open(item.webUrl, "_blank", "noopener,noreferrer");
    }
  } catch (error) {
    if (newWindow) newWindow.close();
    throw error;
  }
}

/* ============================================================
   MICROSOFT / ONEDRIVE
   ============================================================ */

function initializeMicrosoft() {
  if (!state.msalReady) {
    state.msalReady = setupMicrosoft().catch(function (error) {
      state.msalReady = null;
      throw error;
    });
  }
  return state.msalReady;
}

async function setupMicrosoft() {
  if (!isConfigured(MICROSOFT_CLIENT_ID)) return false;

  if (typeof window.msal === "undefined" || !window.msal.PublicClientApplication) {
    throw new Error("No se pudo cargar la librería de Microsoft. Comprueba la conexión a internet.");
  }

  const application = new window.msal.PublicClientApplication({
    auth: {
      clientId: MICROSOFT_CLIENT_ID,
      authority: MICROSOFT_AUTHORITY,
      redirectUri: window.location.origin + window.location.pathname
    },
    cache: { cacheLocation: "localStorage" }
  });

  await application.initialize();
  const redirectResponse = await application.handleRedirectPromise();

  state.msal = application;
  setAccount(
    (redirectResponse && redirectResponse.account) ||
    application.getActiveAccount() ||
    application.getAllAccounts()[0] ||
    null
  );
  return true;
}

function setAccount(account) {
  state.account = account || null;

  if (state.account) {
    state.msal.setActiveAccount(state.account);
    localStorage.setItem(USERNAME_KEY, state.account.username || "");
    setSyncStatus(navigator.onLine ? "connected" : "offline");
  } else {
    localStorage.removeItem(USERNAME_KEY);
    clearThumbnailCache();
    setSyncStatus("local");
  }
  refreshView();
}

function setSyncStatus(kind) {
  state.syncStatus = kind;
  if (kind === "synced") state.lastSyncAt = new Date();
  const line = $("homeSyncLine");
  if (line) line.innerHTML = syncLineHTML();
  if (state.screen === "ajustes") renderSettingsStatus();
}

async function login() {
  if (!isConfigured(MICROSOFT_CLIENT_ID)) {
    alert("Todavía falta configurar el Microsoft Client ID.");
    return;
  }

  await initializeMicrosoft();
  const request = { scopes: MICROSOFT_SCOPES, prompt: "select_account" };

  if (isStandalone()) {
    await state.msal.loginRedirect(request);
    return;
  }

  const response = await state.msal.loginPopup(request);
  setAccount(response.account);
  await scheduleSync();
}

async function logout() {
  const account = state.account;
  if (!window.confirm("¿Salir de tu cuenta Microsoft? Los datos seguirán guardados en este dispositivo y en tu OneDrive.")) return;

  if (isStandalone()) {
    await state.msal.logoutRedirect({ account });
    return;
  }

  await state.msal.logoutPopup({ account });
  setAccount(null);
}

function isPopupProblem(error) {
  const code = String((error && (error.errorCode || error.message)) || "");
  return /popup|empty_window|window_closed|block/i.test(code);
}

/*
  Pide el token de Microsoft. Con silentOnly no abre ninguna ventana (se usa al
  volver de una redirección). Antes de redirigir se llama a beforeRedirect para
  poder retomar lo que se estaba haciendo.
*/
async function getAccessToken(scopes = MICROSOFT_SCOPES, options = {}) {
  await initializeMicrosoft();
  if (!state.msal || !state.account) {
    throw new Error("No hay ninguna cuenta de Microsoft conectada.");
  }

  const request = { scopes, account: state.account };

  try {
    return (await state.msal.acquireTokenSilent(request)).accessToken;
  } catch (error) {
    if (options.silentOnly) throw error;
    if (!navigator.onLine) throw new Error("No hay conexión a internet.");

    const redirect = async function () {
      if (options.beforeRedirect) options.beforeRedirect();
      await state.msal.acquireTokenRedirect(request);
      const pending = new Error("Abriendo Microsoft para conceder el permiso…");
      pending.redirecting = true;
      throw pending;
    };

    if (isStandalone()) return redirect();
    try {
      return (await state.msal.acquireTokenPopup(request)).accessToken;
    } catch (popupError) {
      /* Si el navegador bloquea la ventana, se hace por redirección y luego se retoma. */
      if (isPopupProblem(popupError) && options.beforeRedirect) return redirect();
      throw popupError;
    }
  }
}

async function callMicrosoftGraph(path, options = {}) {
  const { responseType = "auto", headers = {}, scopes, tokenOptions, ...fetchOptions } = options;
  const accessToken = await getAccessToken(scopes || MICROSOFT_SCOPES, tokenOptions || {});

  const response = await fetch(GRAPH_URL + path, {
    ...fetchOptions,
    headers: { Authorization: "Bearer " + accessToken, ...headers }
  });

  if (!response.ok) {
    const detail = await response.text().catch(function () { return ""; });
    let message = detail;
    try {
      message = JSON.parse(detail).error.message || detail;
    } catch (parseError) {
      /* La respuesta no era JSON: se muestra el texto tal cual. */
    }
    const error = new Error(`Microsoft Graph ${response.status}${message ? ": " + message : ""}`);
    error.status = response.status;
    throw error;
  }

  if (response.status === 202 || response.status === 204) return null;
  if (responseType === "blob") return response.blob();
  if (responseType === "text") return response.text();

  const contentType = response.headers.get("content-type") || "";
  return contentType.includes("application/json") ? response.json() : response.text();
}

/* ---------- Sincronización ---------- */

function itemTimestamp(item) {
  return Math.max(
    timeValue(item.updatedAt),
    timeValue(item.completedAt),
    timeValue(item.sentToAdminAt),
    timeValue(item.createdAt)
  );
}

/* Combina por id quedándose con la versión modificada más recientemente (empate: la local). */
function mergeById(localItems, cloudItems) {
  const merged = new Map();

  (cloudItems || []).forEach(function (item) {
    if (item && item.id) merged.set(item.id, item);
  });

  (localItems || []).forEach(function (item) {
    if (!item || !item.id) return;
    const cloudItem = merged.get(item.id);
    if (!cloudItem || itemTimestamp(item) >= itemTimestamp(cloudItem)) merged.set(item.id, item);
  });

  return Array.from(merged.values());
}

function mergeSettings(localSettings, cloudSettings) {
  const local = localSettings || {};
  const cloud = cloudSettings || {};
  const newer = timeValue(cloud.updatedAt) > timeValue(local.updatedAt) ? cloud : local;
  const since = [local.reportsSince, cloud.reportsSince].filter(Boolean).sort(function (a, b) {
    return timeValue(a) - timeValue(b);
  })[0];
  return { ...defaultSettings(), ...newer, reportsSince: since || nowISO() };
}

function mergeDatabases(localDatabase, cloudDatabase) {
  const union = function (key) {
    return Array.from(new Set([...(localDatabase[key] || []), ...(cloudDatabase[key] || [])]));
  };
  const deletedTaskIds = union("deletedTaskIds");
  const deletedContactIds = union("deletedContactIds");
  const deletedDocumentIds = union("deletedDocumentIds");
  const without = function (list, deleted) {
    const set = new Set(deleted);
    return list.filter(function (item) { return !set.has(item.id); });
  };

  return normalizeDatabase({
    tasks: without(mergeById(localDatabase.tasks, cloudDatabase.tasks), deletedTaskIds),
    documents: without(mergeById(localDatabase.documents, cloudDatabase.documents), deletedDocumentIds),
    contacts: without(mergeById(localDatabase.contacts, cloudDatabase.contacts), deletedContactIds),
    deletedTaskIds,
    deletedContactIds,
    deletedDocumentIds,
    sentReports: mergeById(localDatabase.sentReports, cloudDatabase.sentReports),
    settings: mergeSettings(localDatabase.settings, cloudDatabase.settings),
    updatedAt: nowISO()
  });
}

function databaseForCloud() {
  const clean = JSON.parse(JSON.stringify(database));
  clean.tasks.forEach(function (task) {
    (task.attachments || []).forEach(function (attachment) { delete attachment.data; });
  });
  clean.documents.forEach(function (documentItem) {
    if (documentItem.file) delete documentItem.file.data;
  });
  return clean;
}

/*
  Las sincronizaciones se encadenan: si se pide una mientras otra está en marcha,
  se repite al terminar en lugar de lanzar dos a la vez.
*/
function scheduleSync() {
  if (!state.account) return Promise.resolve(false);

  if (state.syncPromise) {
    state.syncAgain = true;
    return state.syncPromise;
  }

  state.syncPromise = (async function () {
    let synced = false;
    try {
      do {
        state.syncAgain = false;
        synced = await synchronizeOneDrive();
      } while (state.syncAgain);
      return synced;
    } catch (error) {
      setSyncStatus("error");
      throw error;
    } finally {
      state.syncPromise = null;
    }
  })();

  return state.syncPromise;
}

async function synchronizeOneDrive() {
  if (!state.account) return false;
  if (!navigator.onLine) {
    setSyncStatus("offline");
    return false;
  }

  setSyncStatus("syncing");
  const cloudPath = `${appItem(CLOUD_DATABASE_FILE)}:/content`;

  try {
    const cloudText = await callMicrosoftGraph(cloudPath, { responseType: "text" });
    database = mergeDatabases(database, normalizeDatabase(JSON.parse(cloudText)));
  } catch (error) {
    if (error.status !== 404) throw error;
  }

  persistLocal();
  refreshView();

  const databaseFile = new Blob([JSON.stringify(databaseForCloud(), null, 2)], { type: "application/json" });
  await callMicrosoftGraph(cloudPath, {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: databaseFile
  });

  setSyncStatus("synced");
  return true;
}

/* ============================================================
   CORREO
   ============================================================ */

function blobToBase64(blob) {
  return new Promise(function (resolve, reject) {
    const reader = new FileReader();
    reader.onload = function () { resolve(String(reader.result).split(",")[1] || ""); };
    reader.onerror = function () { reject(reader.error); };
    reader.readAsDataURL(blob);
  });
}

function emailAddresses(list) {
  return (list || [])
    .filter(isValidEmail)
    .map(function (address) { return { emailAddress: { address: String(address).trim() } }; });
}

/* Prepara el mensaje. En modo pruebas todo va solo al email de pruebas, con [PRUEBA] en el asunto. */
function composeMessage({ to = [], cc = [], bcc = [], subject, html, bccLabel = "" }) {
  const current = settings();

  if (current.testMode) {
    if (!isValidEmail(current.testEmail)) {
      throw new Error("El modo pruebas está activo pero falta tu email de pruebas en Ajustes.");
    }
    const realTargets = [
      to.filter(isValidEmail).join(", "),
      cc.filter(isValidEmail).length ? `copia a ${cc.filter(isValidEmail).join(", ")}` : "",
      bcc.length ? (bccLabel || `${bcc.length} en copia oculta`) : ""
    ].filter(Boolean).join(" · ") || "sin destinatarios configurados";
    const note = `<div style="font-family:Arial,sans-serif;background:#fff7cc;border:1px solid #f0d000;border-radius:10px;padding:10px 12px;margin:0 0 14px;font-size:13px;color:#5c4b0a">
      <strong>Correo de prueba de R19 Management.</strong> En modo real se enviaría a: ${escapeHTML(realTargets)}.</div>`;
    return {
      subject: "[PRUEBA] " + subject,
      body: { contentType: "HTML", content: note + html },
      toRecipients: emailAddresses([current.testEmail])
    };
  }

  const message = {
    subject,
    body: { contentType: "HTML", content: html },
    toRecipients: emailAddresses(to),
    ccRecipients: emailAddresses(cc),
    bccRecipients: emailAddresses(bcc)
  };
  if (!message.toRecipients.length && !message.bccRecipients.length) {
    throw new Error("El correo no tiene destinatarios.");
  }
  return message;
}

async function fileAttachment(file) {
  return {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: file.name,
    contentType: file.contentType || file.blob.type || "application/octet-stream",
    contentBytes: await blobToBase64(file.blob)
  };
}

function totalSize(files) {
  return files.reduce(function (sum, file) { return sum + file.blob.size; }, 0);
}

/*
  Envío normal (permiso Mail.Send): todo en una sola petición, con un máximo
  de 3 MB de adjuntos. files = [{ name, contentType, blob }].
*/
async function sendEmail(options) {
  const message = composeMessage(options);
  const files = options.files || [];
  if (totalSize(files) > EMAIL_ATTACHMENTS_MAX_BYTES) {
    throw new Error(`los adjuntos ocupan ${formatSize(totalSize(files))} y el máximo por correo es de 3 MB.`);
  }
  message.attachments = [];
  for (const file of files) message.attachments.push(await fileAttachment(file));

  await callMicrosoftGraph("/me/sendMail", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ message, saveToSentItems: true })
  });
}

/*
  Envío grande (solo para incidencias a ADMON y con el permiso Mail.ReadWrite):
  se crea un borrador, se le añaden los adjuntos uno a uno y se envía.
  Los de 3 MiB o más se suben por partes.
*/
async function sendLargeEmail(options, tokenOptions = {}) {
  const message = composeMessage(options);
  const graph = function (path, requestOptions = {}) {
    return callMicrosoftGraph(path, { ...requestOptions, scopes: MICROSOFT_LARGE_MAIL_SCOPES, tokenOptions });
  };

  const draft = await graph("/me/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(message)
  });
  const base = `/me/messages/${encodeURIComponent(draft.id)}`;

  try {
    for (const file of options.files || []) {
      if (file.blob.size < ATTACHMENT_SIMPLE_UPLOAD_MAX) {
        await graph(`${base}/attachments`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(await fileAttachment(file))
        });
      } else {
        await uploadLargeAttachment(graph, base, file);
      }
    }
    await graph(`${base}/send`, { method: "POST" });
  } catch (error) {
    graph(base, { method: "DELETE" }).catch(function () { /* el borrador se queda en Borradores */ });
    throw error;
  }
}

async function uploadLargeAttachment(graph, base, file) {
  const session = await graph(`${base}/attachments/createUploadSession`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ AttachmentItem: { attachmentType: "file", name: file.name, size: file.blob.size, contentType: file.contentType || file.blob.type } })
  });
  const size = file.blob.size;
  for (let start = 0; start < size; start += UPLOAD_CHUNK_BYTES) {
    const end = Math.min(start + UPLOAD_CHUNK_BYTES, size);
    const response = await fetch(session.uploadUrl, {
      method: "PUT",
      headers: { "Content-Type": "application/octet-stream", "Content-Range": `bytes ${start}-${end - 1}/${size}` },
      body: file.blob.slice(start, end)
    });
    if (!response.ok) {
      const error = new Error(`No se pudo subir el adjunto ${file.name} (${response.status}).`);
      error.status = response.status;
      throw error;
    }
  }
}

function buildAdminEmailBody(task, omittedAttachments, reminder) {
  const name = communityName(task.community);
  const notes = task.notes ? `<p>${escapeHTML(task.notes).replace(/\n/g, "<br>")}</p>` : "";
  const details = [
    `Comunidad: ${name}`,
    `Tipo: ${kindOf(task).label}`,
    task.location ? `Ubicación: ${task.location}` : "",
    isUrgent(task) ? "Prioridad: URGENTE" : ""
  ].filter(Boolean).map(escapeHTML).join("<br>");
  const omitted = omittedAttachments.length
    ? `<p>Por su tamaño, no se adjuntan estos archivos (están guardados en OneDrive):<br>${
        omittedAttachments.map(function (attachment) { return "· " + escapeHTML(attachment.name); }).join("<br>")
      }</p>`
    : "";
  const intro = reminder
    ? `<p>Os recordamos la siguiente incidencia de ${escapeHTML(name)}, comunicada el ${escapeHTML(formatDay(task.sentToAdminAt))} y que sigue pendiente:</p>`
    : `<p>Se comunica la siguiente incidencia de ${escapeHTML(name)}:</p>`;

  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#1f2937">
    <p>Buenos días,</p>
    ${intro}
    <p><strong>${escapeHTML(task.title)}</strong></p>
    <p>${details}</p>
    ${notes}
    <p>Creada el ${escapeHTML(formatDate(task.createdAt))}.</p>
    ${!reminder && (task.attachments || []).length > omittedAttachments.length ? "<p>Se adjuntan las fotografías o documentos disponibles.</p>" : ""}
    ${omitted}
    ${reminder ? "<p>¿Nos podéis indicar cómo va? Gracias.</p>" : ""}
    ${signatureHTML()}
  </div>`;
}

/*
  Descarga los archivos de la incidencia. Si entre todos pasan de 3 MB, vuelve a
  reducir las fotos (solo para el correo; en OneDrive se quedan como están).
*/
async function prepareTaskFiles(task, onProgress) {
  const files = [];
  for (const [index, attachment] of (task.attachments || []).entries()) {
    if (onProgress) onProgress(`Preparando archivo ${index + 1} de ${task.attachments.length}…`);
    const blob = await downloadStoredFile(attachment);
    files.push({ name: attachment.name, contentType: attachment.type || blob.type || "application/octet-stream", blob, attachment });
  }
  if (totalSize(files) <= EMAIL_ATTACHMENTS_MAX_BYTES) return files;

  for (const file of files) {
    if (!/^image\//.test(file.contentType) || file.blob.size < 250 * 1000) continue;
    const smaller = await compressImage(new File([file.blob], file.name, { type: file.contentType }), { quality: 0.72, minBytes: 0 });
    if (smaller.size < file.blob.size) {
      file.blob = smaller;
      file.name = smaller.name;
      file.contentType = smaller.type;
    }
  }
  return files;
}

/* Lo que cabe en un envío normal (en orden) y lo que no. */
function splitByBudget(files) {
  const included = [];
  const omitted = [];
  let remaining = EMAIL_ATTACHMENTS_MAX_BYTES;
  files.forEach(function (file) {
    if (file.blob.size <= remaining) {
      included.push(file);
      remaining -= file.blob.size;
    } else {
      omitted.push(file);
    }
  });
  return { included, omitted };
}

function rememberPendingSend(taskId) {
  try {
    localStorage.setItem(PENDING_SEND_KEY, JSON.stringify({ taskId, at: nowISO() }));
  } catch (error) {
    /* Sin almacenamiento no se puede retomar: habrá que pulsar Enviar otra vez. */
  }
}

function takePendingSend() {
  try {
    const value = JSON.parse(localStorage.getItem(PENDING_SEND_KEY) || "null");
    localStorage.removeItem(PENDING_SEND_KEY);
    return value && Date.now() - timeValue(value.at) < 15 * 60 * 1000 ? value : null;
  } catch (error) {
    return null;
  }
}

async function sendTaskToAdministrator(taskId, button, options = {}) {
  const reminder = Boolean(options.reminder);
  const current = settings();
  const task = findTask(taskId);
  if (!task) return;
  const community = communityById(task.community);
  const admin = adminEmailFor(task.community);

  if (!current.testMode && !isValidEmail(admin)) {
    alert(`Falta el email del administrador del ${community.label}. Añádelo en Ajustes.`);
    navigate("ajustes");
    return;
  }
  if (current.testMode && !isValidEmail(current.testEmail)) {
    alert("El modo pruebas está activo pero falta tu email de pruebas. Añádelo en Ajustes.");
    navigate("ajustes");
    return;
  }
  if (!state.account) {
    alert("Conecta primero tu cuenta Microsoft (en Ajustes).");
    return;
  }

  if (!options.skipConfirm) {
    const target = current.testMode ? `tu email de pruebas (${current.testEmail})` : `${admin} (administración del ${community.label})`;
    const count = (task.attachments || []).length;
    const question = reminder
      ? `¿Enviar un recordatorio de “${task.title}” a ${target}?`
      : `¿Enviar esta incidencia${count ? ` y ${count === 1 ? "su archivo" : `sus ${count} archivos`}` : ""} a ${target}?`;
    if (!window.confirm(question)) return;
  }

  await withBusy(button, "Enviando…", async function (busyButton) {
    const progress = function (text) { if (busyButton) busyButton.textContent = text; };
    /* Los recordatorios van sin adjuntos. */
    const files = reminder ? [] : await prepareTaskFiles(task, progress);
    const fits = totalSize(files) <= EMAIL_ATTACHMENTS_MAX_BYTES;
    let mode = "normal";
    let omitted = [];
    let toSend = files;

    if (!fits) {
      if (options.allowLarge) {
        mode = "large";
      } else {
        const permission = window.confirm(
          `Los archivos ocupan ${formatSize(totalSize(files))} y en un correo normal caben 3 MB.\n\n` +
          "Para enviarlos todos en un solo correo, Microsoft te pedirá una única vez un permiso más (crear borradores de correo). ¿Continuar?"
        );
        if (permission) {
          mode = "large";
        } else {
          const split = splitByBudget(files);
          const names = split.omitted.map(function (file) { return file.name; }).join(", ");
          if (!window.confirm(`¿Enviar sin estos archivos? ${names}\n\nSe indicará en el correo que están guardados en OneDrive.`)) return;
          toSend = split.included;
          omitted = split.omitted;
        }
      }
    }

    const email = {
      to: [admin],
      cc: isValidEmail(current.ccEmail) ? [current.ccEmail] : [],
      subject: `${reminder ? "Recordatorio: " : ""}${community.label} R19 - ${task.title}`,
      html: buildAdminEmailBody(task, omitted, reminder),
      files: toSend
    };

    progress("Enviando…");
    if (mode === "large") {
      await sendLargeEmail(email, options.allowLarge
        ? { silentOnly: true }
        : { beforeRedirect: function () { rememberPendingSend(task.id); } });
    } else {
      await sendEmail(email);
    }

    if (current.testMode) {
      task.testSendsAt = (task.testSendsAt || []).concat(nowISO());
    } else if (reminder) {
      task.remindersSentAt = (task.remindersSentAt || []).concat(nowISO());
    } else {
      task.sentToAdminAt = nowISO();
    }
    touch(task);
    saveDatabase();
    refreshView();
    showToast(current.testMode
      ? "Correo de prueba enviado a tu email."
      : reminder ? "Recordatorio enviado a ADMON." : "Email enviado correctamente a ADMON.");
  });
}

/* Al volver de Microsoft tras conceder el permiso, se ofrece terminar el envío. */
async function resumePendingLargeSend() {
  const pending = takePendingSend();
  if (!pending || !state.account) return;
  const task = findTask(pending.taskId);
  if (!task) return;
  try {
    await getAccessToken(MICROSOFT_LARGE_MAIL_SCOPES, { silentOnly: true });
  } catch (error) {
    alert(`No se concedió el permiso. Puedes enviar “${task.title}” sin los archivos que no caben desde la incidencia.`);
    return;
  }
  if (!window.confirm(`Permiso concedido. ¿Enviar ahora “${task.title}” a ADMON con todos sus archivos?`)) return;
  await sendTaskToAdministrator(task.id, null, { skipConfirm: true, allowLarge: true });
}

/* ============================================================
   EVENTOS
   ============================================================ */

function handleAction(action, element) {
  const id = element.dataset.id;
  const task = currentTask();

  switch (action) {
    case "login":
      withBusy(element, "Conectando…", login).catch(function (error) {
        showError(error, "No se pudo conectar con Microsoft");
      });
      break;
    case "snooze-report":
      snoozeReport();
      break;
    case "remind-admin":
      sendTaskToAdministrator(id, element, { reminder: true }).catch(function (error) {
        showError(error, "No se pudo enviar el recordatorio");
      });
      break;
    case "send-admin":
      sendTaskToAdministrator(id, element).catch(function (error) {
        showError(error, "No se pudo enviar el email");
      });
      break;
    case "solve":
      if (task) openResolveModal(task.id, element);
      break;
    case "reopen":
      if (task && window.confirm(`¿Reabrir la incidencia “${task.title}”?`)) {
        withBusy(element, "Reabriendo…", function () { return setTaskCompleted(task.id, false); })
          .then(function () { showToast("Incidencia reabierta."); })
          .catch(showError);
      }
      break;
    case "delete-task":
      if (task) deleteTask(task.id);
      break;
    case "share-task":
      shareTask().catch(showError);
      break;
    case "edit-task":
      if (task) navigate("nueva", { id: task.id });
      break;
    case "open-attachment": {
      const attachment = task && (task.attachments || [])[Number(element.dataset.index)];
      if (attachment) openStoredFile(attachment).catch(showError);
      break;
    }
    case "delete-note":
      deleteFollowUp(element.dataset.note);
      break;
    case "set-inc-tab":
      state.incidenciasTab = element.dataset.tab;
      refreshView();
      break;
    case "set-inc-filter":
      state.incidenciasFilter = element.dataset.filter;
      refreshView();
      break;
    case "new-contact":
      navigate("contacto", { group: state.contactosTab });
      break;
    case "set-contact-tab":
      state.contactosTab = element.dataset.tab;
      refreshView();
      break;
    case "toggle-recipient":
      toggleRecipient(id);
      break;
    case "toggle-all-recipients":
      toggleAllRecipients();
      break;
    case "new-neighbor":
      navigate("contacto", { group: "vecinos", community: recipientsCommunity() });
      break;
    case "set-quarter":
      state.reportQuarter = element.dataset.quarter;
      refreshView();
      break;
    case "toggle-reminder":
      toggleReportReminder();
      break;
    case "download-pdf":
      downloadReportPDF(element).catch(function (error) {
        showError(error, "No se pudo crear el PDF");
      });
      break;
    case "download-ics":
      downloadReminderICS();
      break;
    case "remove-file":
      removeSelectedFile(Number(element.dataset.index));
      break;
    case "set-community":
      state.community = element.dataset.community;
      refreshView();
      break;
    case "set-doc-community":
      state.docCommunity = element.dataset.community;
      refreshView();
      break;
    case "set-doc-type":
      state.docType = element.dataset.type;
      refreshView();
      break;
    case "set-report-community":
      state.reportCommunity = element.dataset.community;
      refreshView();
      break;
    case "toggle-quarter-picker":
      state.reportQuarterPicker = !state.reportQuarterPicker;
      refreshView();
      break;
    case "toggle-report-doc":
      toggleReportDocument(id);
      break;
    case "accept-large-document":
      state.docForm.acceptLarge = true;
      renderDocumentForm();
      showToast("Se guardará en OneDrive, pero no se adjuntará al informe.");
      break;
    case "choose-other-document":
      $("documentFile").click();
      break;
    case "open-current-document": {
      const documentItem = findDocument(state.docForm.editingId);
      if (documentItem && documentItem.file) openStoredFile(documentItem.file).catch(showError);
      break;
    }
    case "delete-document":
      deleteDocument();
      break;
    default:
      break;
  }
}

function bindEvents() {
  document.addEventListener("click", function (event) {
    const back = event.target.closest("[data-back]");
    if (back) {
      event.preventDefault();
      goBack();
      return;
    }

    const tab = event.target.closest("[data-tab-go]");
    if (tab) {
      const target = tab.dataset.tabGo;
      if (state.screen === target) {
        window.scrollTo({ top: 0, behavior: "smooth" });
      } else {
        navigate(target);
      }
      return;
    }

    const go = event.target.closest("[data-go]");
    if (go) {
      event.preventDefault();
      if (go.dataset.incTab) state.incidenciasTab = go.dataset.incTab;
      if (go.dataset.incFilter) state.incidenciasFilter = go.dataset.incFilter;
      if (go.dataset.quarter) state.reportQuarter = go.dataset.quarter;
      if (go.dataset.go === "informe" && go.dataset.community) state.reportCommunity = go.dataset.community;
      const params = {};
      if (go.dataset.id) params.id = go.dataset.id;
      if (go.dataset.community && go.dataset.go !== "informe") params.community = go.dataset.community;
      navigate(go.dataset.go, params);
      return;
    }

    const action = event.target.closest("[data-action]");
    if (action && !action.disabled) {
      handleAction(action.dataset.action, action);
    }
  });

  document.addEventListener("change", function (event) {
    const target = event.target;
    if (target.matches("[data-action-change='add-task-files']")) {
      addFilesToTask(target).catch(function (error) { showError(error, "No se pudieron añadir los archivos"); });
    } else if (target.id === "taskCamera" || target.id === "taskFiles") {
      addSelectedFiles(target);
    } else if (target.id === "documentFile") {
      pickDocumentFile(target);
    } else if (target.id === "documentReceived") {
      renderDocumentForm();
    } else if (target.matches("[data-setting]")) {
      clearTimeout(state.settingsTimer);
      saveSettingInput(target);
    }
  });

  document.addEventListener("input", function (event) {
    const target = event.target;
    if (["incidenciasSearch", "contactosSearch", "destinatariosSearch"].includes(target.id)) {
      refreshView();
    } else if (target.id === "documentReceived") {
      renderDocumentForm();
    } else if (target.matches("[data-setting]")) {
      clearTimeout(state.settingsTimer);
      state.settingsTimer = setTimeout(function () {
        if (target.type !== "email" || !target.value.trim() || isValidEmail(target.value)) saveSettingInput(target);
      }, 700);
    }
  });

  document.addEventListener("submit", function (event) {
    const form = event.target;
    event.preventDefault();
    if (form.id === "taskForm") {
      saveTaskForm().catch(function (error) { showError(error, "No se pudo guardar la incidencia"); });
    } else if (form.id === "contactForm") {
      saveContactForm();
    } else if (form.id === "documentForm") {
      saveDocumentForm().catch(function (error) { showError(error, "No se pudo guardar el documento"); });
    } else if (form.dataset.form === "note") {
      addFollowUp($("followUpInput").value);
    }
  });

  /* Formulario de incidencia */
  $("taskSendSwitch").addEventListener("click", function (event) {
    const button = event.currentTarget;
    button.setAttribute("aria-checked", String(button.getAttribute("aria-checked") !== "true"));
  });
  document.querySelectorAll("#taskForm [data-priority]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.taskForm.priority = button.dataset.priority;
      renderTaskPriority();
    });
  });
  document.querySelectorAll("#taskForm [data-task-community]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.taskForm.community = button.dataset.taskCommunity;
      renderTaskChoices();
    });
  });
  document.querySelectorAll("#taskForm [data-task-kind]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.taskForm.kind = button.dataset.taskKind;
      renderTaskChoices();
    });
  });

  /* Formulario de contacto */
  document.querySelectorAll("#contactForm [data-group]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.contactForm.group = button.dataset.group;
      renderContactFormGroup();
    });
  });
  document.querySelectorAll("#contactForm [data-list]").forEach(function (button) {
    button.addEventListener("click", function () {
      const list = button.dataset.list;
      state.contactForm.lists[list] = !state.contactForm.lists[list];
      renderContactFormGroup();
    });
  });
  $("contactWhatsappSwitch").addEventListener("click", function () {
    state.contactForm.whatsapp = !state.contactForm.whatsapp;
    renderContactFormGroup();
  });
  $("contactDeleteButton").addEventListener("click", deleteContact);

  /* Documentos */
  document.querySelectorAll("#documentForm [data-doc-community]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.docForm.community = button.dataset.docCommunity;
      renderDocumentForm();
    });
  });
  document.querySelectorAll("#documentForm [data-doc-type]").forEach(function (button) {
    button.addEventListener("click", function () {
      state.docForm.type = button.dataset.docType;
      renderDocumentForm();
    });
  });

  /* Ajustes */
  $("settingTestMode").addEventListener("click", toggleTestMode);
  $("settingReportReminder").addEventListener("click", toggleReportReminder);
  $("sendTestEmailButton").addEventListener("click", function (event) {
    sendTestEmail(event.currentTarget).catch(function (error) { showError(error, "No se pudo enviar el correo de prueba"); });
  });
  $("loginButton").addEventListener("click", function (event) {
    const action = state.account ? logout : login;
    withBusy(event.currentTarget, state.account ? "Saliendo…" : "Conectando…", action)
      .catch(function (error) { showError(error, "No se pudo conectar con Microsoft"); })
      .finally(renderSettingsStatus);
  });
  $("syncButton").addEventListener("click", function (event) {
    withBusy(event.currentTarget, "Sincronizando…", scheduleSync)
      .then(function (synced) {
        if (synced) {
          showToast("Datos sincronizados con OneDrive.");
        } else if (!navigator.onLine) {
          alert("No hay conexión a internet. Los cambios se sincronizarán cuando vuelva la conexión.");
        }
      })
      .catch(function (error) { showError(error, "No se pudo sincronizar"); });
  });

  /* Informe */
  $("sendReportButton").addEventListener("click", function (event) {
    sendReport(event.currentTarget).catch(function (error) { showError(error, "No se pudo enviar el informe"); });
  });

  /* Modal */
  $("cancelResolveButton").addEventListener("click", function () { closeResolveModal(); });
  $("confirmResolveButton").addEventListener("click", function () {
    confirmResolvedTask().catch(showError);
  });
  $("resolveModal").addEventListener("click", function (event) {
    if (event.target === event.currentTarget) closeResolveModal();
  });
  document.addEventListener("keydown", handleModalKeydown);

  window.addEventListener("popstate", function (event) {
    const entry = event.state && SCREENS[event.state.screen] ? event.state : { screen: "home", params: {} };
    showScreen(entry.screen, entry.params);
  });

  window.addEventListener("online", function () {
    if (state.account) scheduleSync().catch(function (error) { console.error(error); });
  });
  window.addEventListener("offline", function () {
    if (state.account) setSyncStatus("offline");
  });

  /* Recarga datos si se editaron en otra pestaña. */
  window.addEventListener("storage", function (event) {
    if (event.key === STORAGE_KEY) {
      database = loadDatabase();
      refreshView();
    }
  });

  window.addEventListener("resize", updateHeroDate, { passive: true });
}

function registerServiceWorker() {
  const isLocalhost = ["localhost", "127.0.0.1"].includes(window.location.hostname);
  if (!("serviceWorker" in navigator) || (window.location.protocol !== "https:" && !isLocalhost)) return;

  window.addEventListener("load", function () {
    navigator.serviceWorker.register("./sw.js").catch(function (error) {
      console.warn("No se pudo registrar el service worker:", error);
    });
  });
}

/* ============================================================
   ARRANQUE
   ============================================================ */

function start() {
  persistLocal();
  bindEvents();
  updateHeroDate();
  setInterval(function () {
    updateHeroDate();
    updateCounters();
  }, 60 * 1000);

  const saved = history.state;
  const initial = saved && SCREENS[saved.screen] ? saved : { screen: "home", params: {}, depth: 0 };
  history.replaceState(initial, "");
  showScreen(initial.screen, initial.params || {});

  registerServiceWorker();

  initializeMicrosoft()
    .then(function () {
      if (!state.account) return null;
      resumePendingLargeSend().catch(function (error) { showError(error, "No se pudo enviar el email"); });
      return scheduleSync();
    })
    .catch(function (error) {
      console.error("No se pudo inicializar Microsoft:", error);
      if (state.account) setSyncStatus("error");
    });
}

start();
